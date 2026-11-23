from __future__ import annotations

import copy
import hashlib
import json
import zipfile
from dataclasses import replace
from pathlib import Path

import pytest
from pptx import Presentation
from lxml import etree

from vsm_postprocessing.importer import ImportOptions
from vsm_postprocessing.profile_powerpoint_report_engine import (
    build_profile_powerpoint_report,
    _hybrid_subsystem_active,
    _profile_powerpoint_config,
    _profile_statistics_as_powerpoint_statistics,
    inspect_reference_powerpoint_layout,
)
from vsm_postprocessing.ui_config import generate_reporting_profile_engineering_report

from conftest import (
    ROBOSPRAYER_LATEST_ELECTRIC_CSV,
    ROBOSPRAYER_LATEST_ELECTRIC_DESCRIPTION,
    ROBOSPRAYER_LATEST_HYBRID_CSV,
    ROBOSPRAYER_LATEST_HYBRID_DESCRIPTION,
    ROBOSPRAYER_REFERENCE_CSV,
    ROBOSPRAYER_REFERENCE_DESCRIPTION,
    require_private_reference_file,
)


PROJECT_ROOT = Path(__file__).resolve().parents[1]
ELECTRIC_REFERENCE_DECK = PROJECT_ROOT / "reference_files" / "RoboSprayer_Electric_Report_Astauto_Colours.pptx"
HYBRID_REFERENCE_DECK = PROJECT_ROOT / "reference_files" / "Caiman_SP_Hybrid_Report_Astauto_Colours.pptx"
ELECTRIC_V7_REFERENCE_DECK = (
    PROJECT_ROOT / "reference_files" / "RoboSprayer_Electric_Report_Astauto_v7.pptx"
)
ELECTRIC_PROFILE = PROJECT_ROOT / "config" / "report_profiles" / "robosprayer_electric.yaml"
HYBRID_PROFILE = PROJECT_ROOT / "config" / "report_profiles" / "robosprayer_hybrid.yaml"


def _robosprayer_csv() -> Path:
    return require_private_reference_file(ROBOSPRAYER_REFERENCE_CSV, ROBOSPRAYER_REFERENCE_DESCRIPTION)


def _latest_electric_csv() -> Path:
    return require_private_reference_file(ROBOSPRAYER_LATEST_ELECTRIC_CSV, ROBOSPRAYER_LATEST_ELECTRIC_DESCRIPTION)


def _latest_hybrid_csv() -> Path:
    return require_private_reference_file(ROBOSPRAYER_LATEST_HYBRID_CSV, ROBOSPRAYER_LATEST_HYBRID_DESCRIPTION)


@pytest.fixture(scope="module")
def electric_report(tmp_path_factory: pytest.TempPathFactory):
    return generate_reporting_profile_engineering_report(
        _robosprayer_csv(),
        ELECTRIC_PROFILE,
        tmp_path_factory.mktemp("profile_ppt_electric"),
        ImportOptions(strict=True),
    )


@pytest.fixture(scope="module")
def hybrid_report(tmp_path_factory: pytest.TempPathFactory):
    return generate_reporting_profile_engineering_report(
        _robosprayer_csv(),
        HYBRID_PROFILE,
        tmp_path_factory.mktemp("profile_ppt_hybrid"),
        ImportOptions(strict=True),
    )


@pytest.mark.parametrize('fixture_name', ['electric_report', 'hybrid_report'])
def test_generated_custom_slides_share_normal_theme_and_reusable_layout(request, fixture_name):
    result = request.getfixturevalue(fixture_name)
    prs = Presentation(result.presentation_path)
    assert len(prs.slides) == 12
    assert prs.slide_layouts[-1].name == 'Astauto VSM - Additional content'
    normal = prs.slides[8]
    caption = normal.shapes[3]
    for slide in (prs.slides[9], prs.slides[10]):
        assert str(slide.element.cSld.bg.xml) == str(normal.element.cSld.bg.xml)
        matching = [shape for shape in slide.shapes if shape.has_text_frame
                    and shape.top == caption.top and shape.left == caption.left]
        assert len(matching) == 1
        actual = matching[0]
        assert (actual.width, actual.height) == (caption.width, caption.height)
        assert etree.tostring(actual.text_frame.paragraphs[0].runs[0]._r.rPr, method="c14n") == etree.tostring(caption.text_frame.paragraphs[0].runs[0]._r.rPr, method="c14n")


def test_reference_powerpoint_layout_inspection_matches_final_profile_decks() -> None:
    assert ELECTRIC_REFERENCE_DECK.exists()
    assert HYBRID_REFERENCE_DECK.exists()
    electric = inspect_reference_powerpoint_layout(ELECTRIC_REFERENCE_DECK)
    hybrid = inspect_reference_powerpoint_layout(HYBRID_REFERENCE_DECK)

    assert electric.slide_count == hybrid.slide_count == 10
    assert electric.slide_width_in == hybrid.slide_width_in == pytest.approx(13.333)
    assert electric.slide_height_in == hybrid.slide_height_in == pytest.approx(7.5)
    assert _reference_titles(electric.source_path) == [
        "RoboSprayer Electric",
        "System & Simulation Overview",
        "Executive Results",
        "Vehicle Operation",
        "Battery & Electrical Energy System",
        "Battery Power & Energy Recovery",
        "Energy Consumption & Estimated Range",
        "Agrochemical & Battery Behaviour",
        "Traction, EDU & Auxiliary Energy Demand",
        "Simulation Summary",
    ]
    assert _reference_titles(hybrid.source_path) == [
        "Caiman SP Hybrid",
        "System and Simulation Overview",
        "Executive Results",
        "Vehicle Operation",
        "Battery and Electrical Energy System",
        "Battery Power and Energy Recovery",
        "Range Extender and Generator",
        "Agrochemical and Battery Behaviour",
        "Traction, EDU and Auxiliary Energy Demand",
        "Simulation Summary",
    ]
    assert electric.slides[3].shapes[23].x_in == pytest.approx(3.157)
    assert hybrid.slides[3].shapes[25].x_in == pytest.approx(3.419)


def test_profile_powerpoint_generates_reopenable_electric_and_hybrid_decks(electric_report, hybrid_report) -> None:
    assert electric_report.presentation_path.name == _robosprayer_csv().with_suffix(".pptx").name
    assert hybrid_report.presentation_path.name == _robosprayer_csv().with_suffix(".pptx").name

    for result in (electric_report, hybrid_report):
        assert result.report_path.exists()
        assert result.presentation_path.exists()
        assert result.slide_count == 12
        with zipfile.ZipFile(result.presentation_path) as package:
            assert package.testzip() is None
            media = [name for name in package.namelist() if name.startswith("ppt/media/")]
        assert len(media) >= 12
        prs = Presentation(result.presentation_path)
        assert len(prs.slides) == 12


def test_profile_powerpoint_adds_astauto_logo_to_every_slide(electric_report, hybrid_report) -> None:
    for result in (electric_report, hybrid_report):
        prs = Presentation(result.presentation_path)
        for slide in prs.slides:
            logos = [
                shape
                for shape in slide.shapes
                if (
                shape.shape_type == 13
                and shape.top < 300000
                and shape.left > prs.slide_width - 1800000
                )
            ]
            assert len(logos) == 1


def test_profile_powerpoint_slide_titles_are_profile_conditional(electric_report, hybrid_report) -> None:
    assert _slide_titles(electric_report.presentation_path) == [
        "RoboSprayer Electric",
        "System & Simulation Overview",
        "Executive Results",
        "Vehicle Operation",
        "Battery & Electrical Energy System",
        "Battery Power & Energy Recovery",
        "Energy Consumption & Estimated Range",
        "Agrochemical & Battery Behaviour",
        "Traction, EDU & Auxiliary Energy Demand",
        "Road Profile",
        "Wheel Steering Angles",
        "Simulation Summary",
    ]
    assert _slide_titles(hybrid_report.presentation_path) == [
        "RoboSprayer Hybrid",
        "System & Simulation Overview",
        "Executive Results",
        "Vehicle Operation",
        "Battery and Electrical Energy System",
        "Battery Power and Energy Recovery",
        "Range Extender and Generator",
        "Auxiliary and Tyre Energy Demand",
        "Traction, EDU and Auxiliary Energy Demand",
        "Road Profile",
        "Wheel Steering Angles",
        "Simulation Summary",
    ]


def test_profile_powerpoint_uses_profile_kpis_and_omits_legacy_leakage(electric_report) -> None:
    text = _visible_text(electric_report.presentation_path)
    values = {
        item.definition.statistic_id: item.value
        for item in electric_report.excel_result.statistics_result.statistics
    }
    values.update(
        {
            item.definition.kpi_id: item.value
            for item in electric_report.excel_result.statistics_result.kpis
        }
    )

    assert f"{values['battery_soc_last']:.2f} %" in text
    assert f"{values['battery_power_rms']:.2f} kW" in text
    assert f"{values['distance_km_last']:.2f} km" in text
    assert f"{values['chassis_speed_max']:.2f} kph" in text
    assert "Agrochemical & Battery Behaviour" in text
    assert "Auxiliary and Tyre Energy Demand" not in text
    assert "Generator" not in text
    assert "Fuel" not in text
    assert "Cai" + "man" not in text
    assert "17,418" not in text
    assert "114.00" not in text
    assert "290.28" not in text
    assert "39.84" not in text
    assert "23.94" not in text
    assert "C:\\Users\\" not in text
    assert "Desktop\\Agro Project" not in text


def test_profile_powerpoint_hybrid_inactive_subsystem_handling(hybrid_report) -> None:
    text = _visible_text(hybrid_report.presentation_path)

    assert _hybrid_subsystem_active(hybrid_report.excel_result) is False
    assert "Range Extender and Generator" in text
    assert "RANGE EXTENDER INACTIVE IN THIS SIMULATION" in text
    assert "ICE/generator channels resolved; no operating activity detected in this simulation." in text
    assert "Resolved ICE/generator channels are inactive/all-zero for this run." in text


def test_profile_powerpoint_future_active_hybrid_uses_active_slide_copy(hybrid_report) -> None:
    excel_result = copy.copy(hybrid_report.excel_result)
    statistics_result = copy.copy(hybrid_report.excel_result.statistics_result)
    statistics_result.statistics = [
        replace(item, value=1200.0)
        if item.definition.statistic_id == "engine_speed_max"
        else item
        for item in statistics_result.statistics
    ]
    excel_result.statistics_result = statistics_result

    assert _hybrid_subsystem_active(excel_result) is True
    config = _profile_powerpoint_config(excel_result, output_filename="active_hybrid.pptx")
    slide_7 = config["slides"][6]
    assert slide_7["title"] == "Range Extender and Generator"
    assert slide_7["subtitle"] == "Engine demand, fuel consumption and generator behavior"
    assert slide_7["body"] == [
        "The range extender becomes active at approximately the resolved activation point, with generator power reaching 0 kW."
    ]


def test_profile_powerpoint_plot_ids_and_manifest_are_deterministic(electric_report, hybrid_report) -> None:
    electric_manifest = json.loads(electric_report.manifest_path.read_text(encoding="utf-8"))
    hybrid_manifest = json.loads(hybrid_report.manifest_path.read_text(encoding="utf-8"))

    assert electric_manifest["slides"][3]["plots"] == ["speed_vs_distance"]
    assert electric_manifest["slides"][6]["plots"] == [
        "battery_energy_distance_based",
        "auxiliaries_energy_consumption",
    ]
    assert hybrid_manifest["slides"][6]["plots"] == [
        "generator_power",
        "engine_power_and_fuel_vs_time",
    ]
    assert electric_manifest["slides"][7]["plots"] == [
        "agrochemical_discharge_vs_distance",
        "agrochemical_discharge_and_charge_vs_time",
    ]
    assert electric_manifest["slides"][9]["plots"] == ["road_profile"]
    assert hybrid_manifest["slides"][9]["plots"] == ["road_profile"]
    assert electric_manifest["slides"][10]["plots"] == ["wheel_steering_angles"]
    assert hybrid_manifest["slides"][10]["plots"] == ["wheel_steering_angles"]
    assert electric_manifest["slides"][6]["title"] == "Energy Consumption & Estimated Range"
    assert hybrid_manifest["slides"][6]["title"] == "Range Extender and Generator"
    assert electric_manifest["slides"][7]["title"] == "Agrochemical & Battery Behaviour"
    assert electric_manifest["slides"][11]["title"] == "Simulation Summary"


def test_profile_powerpoint_preserves_electric_reference_geometry_and_style(electric_report) -> None:
    generated = Presentation(electric_report.presentation_path)
    reference = Presentation(ELECTRIC_REFERENCE_DECK)

    assert generated.slide_width == reference.slide_width
    assert generated.slide_height == reference.slide_height
    assert len(generated.slides) == 12
    assert len(reference.slides) == 10

    generated_cover = list(generated.slides[0].shapes)
    reference_cover = list(reference.slides[0].shapes)
    assert generated_cover[3].left == reference_cover[3].left
    assert generated_cover[3].top == reference_cover[3].top
    assert generated_cover[3].width == reference_cover[3].width
    assert _first_run_font(generated_cover[3]).name == "Cambria"
    assert str(_first_run_font(generated_cover[3]).color.rgb) == "FFFFFF"

    generated_slide4 = list(generated.slides[3].shapes)
    reference_slide4 = list(reference.slides[3].shapes)
    assert _shape_geometry(reference_slide4[23]) in _picture_geometries(generated_slide4)


def test_profile_powerpoint_preserves_final_reference_text_runs(electric_report, hybrid_report) -> None:
    electric = Presentation(electric_report.presentation_path)
    electric_reference = Presentation(ELECTRIC_REFERENCE_DECK)
    hybrid = Presentation(hybrid_report.presentation_path)
    hybrid_reference = Presentation(HYBRID_REFERENCE_DECK)

    electric_cover = list(electric.slides[0].shapes)
    assert [electric_cover[index].text for index in (6, 8, 10, 12, 14)] == [
        "Mass 3,500 kg (TBC)",
        "Electric powertrain",
        "Target 12 kph (TBC)",
        "Battery Not specified",
        "Motor Not specified",
    ]
    assert "Source RoboSprayer raw VSM CSV" not in _visible_text(electric_report.presentation_path)
    assert _run_texts(electric_cover[18]) == ["12.00", " km"]
    assert _run_styles(electric_cover[18]) == _run_styles(list(electric_reference.slides[0].shapes)[18])

    slide_2_body = list(electric.slides[1].shapes)[18]
    assert len(slide_2_body.text_frame.paragraphs) == 4
    for paragraph in slide_2_body.text_frame.paragraphs:
        assert _run_texts_from_paragraph(paragraph)[0] == "\u25b8  "

    slide_10_text = "\n".join(
        shape.text for shape in electric.slides[9].shapes if getattr(shape, "text", "").strip()
    )
    assert "Road Profile" in slide_10_text
    assert "10  /  12" in slide_10_text

    slide_11_text = "\n".join(
        shape.text for shape in electric.slides[10].shapes if getattr(shape, "text", "").strip()
    )
    assert "Wheel Steering Angles" in slide_11_text
    assert "MAX STEER FL" in slide_11_text
    assert "All steering-angle channels remain at 0.00\u00b0 for this drive cycle." in slide_11_text
    assert "11  /  12" in slide_11_text

    slide_10_banner = list(electric.slides[11].shapes)[4]
    assert _run_texts(slide_10_banner) == [
        "12.00 km",
        "  covered   \u00b7   SOC  ",
        "12.69 %",
        "   \u00b7   consumption  ",
        "2,804.6 Wh/km",
    ]
    assert len({style[3] for style in _run_styles(slide_10_banner)}) >= 3
    assert "post-processing tool" in list(electric.slides[11].shapes)[31].text.lower()
    assert list(electric.slides[11].shapes)[31].text.endswith("v1.5.1")
    assert "post-processing tool" in list(hybrid.slides[11].shapes)[31].text.lower()
    assert list(hybrid.slides[11].shapes)[31].text.endswith("v1.5.1")
    hybrid_slide_10_text = "\n".join(
        shape.text for shape in hybrid.slides[9].shapes if getattr(shape, "text", "").strip()
    )
    assert "ROAD HEIGHT NOT AVAILABLE" in hybrid_slide_10_text
    assert "The active Hybrid source profile does not expose a Road Height channel." in hybrid_slide_10_text

    hybrid_notice = _find_text_shape(hybrid.slides[6], "RANGE EXTENDER INACTIVE")
    reference_notice = list(hybrid_reference.slides[6].shapes)[36]
    assert hybrid_notice.text.replace("\x0b", "\n").strip() == (
        "RANGE EXTENDER INACTIVE IN THIS SIMULATION\n"
        "ICE/generator channels resolved; no operating activity detected in this simulation."
    )
    assert all(style[0] == "Calibri" for style in _run_styles(hybrid_notice))


def test_profile_powerpoint_matches_v7_road_and_steering_slide_geometry(electric_report) -> None:
    assert ELECTRIC_V7_REFERENCE_DECK.exists()
    generated = Presentation(electric_report.presentation_path)
    reference = Presentation(ELECTRIC_V7_REFERENCE_DECK)

    assert len(reference.slides) == 12
    for slide_index, title, subtitle, page_text in (
        (
            9,
            "Road Profile",
            "Road height and road gradient over the drive cycle",
            "10  /  12",
        ),
        (
            10,
            "Wheel Steering Angles",
            "Front and rear wheel steering behaviour over the drive cycle",
            "11  /  12",
        ),
    ):
        generated_slide = generated.slides[slide_index]
        reference_slide = reference.slides[slide_index]

        for text in (title, subtitle, "DISTANCE", page_text):
            _assert_geometry_close(
                _find_text_shape(generated_slide, text),
                _find_text_shape(reference_slide, text),
            )

        _assert_geometry_close(
            _largest_plot_picture(generated_slide),
            _largest_plot_picture(reference_slide),
        )
        title_font = _first_run_font(_find_text_shape(generated_slide, title))
        assert title_font.name == "Cambria" and title_font.size.pt == 25
        assert title_font.bold is True

    _assert_geometry_close(
        _find_text_shape(generated.slides[10], "All steering-angle channels remain"),
        _find_text_shape(reference.slides[10], "All steering-angle channels remain"),
    )

    generated_hashes = set(_media_hashes(electric_report.presentation_path))
    reference_hashes = _picture_hashes_by_slide(ELECTRIC_V7_REFERENCE_DECK)
    assert reference_hashes[10][0] in generated_hashes
    assert reference_hashes[11][0] in generated_hashes


def test_profile_powerpoint_hybrid_uses_shared_electric_plot_slots(hybrid_report) -> None:
    generated = Presentation(hybrid_report.presentation_path)
    reference = Presentation(ELECTRIC_REFERENCE_DECK)

    assert generated.slide_width == reference.slide_width
    assert generated.slide_height == reference.slide_height
    assert len(generated.slides) == 12
    assert len(reference.slides) == 10

    generated_slide7 = list(generated.slides[6].shapes)
    reference_slide7 = list(reference.slides[6].shapes)
    for index in (35, 36):
        assert _shape_geometry(reference_slide7[index]) in _picture_geometries(generated_slide7)


def test_profile_powerpoint_embedded_media_matches_final_references(electric_report, hybrid_report) -> None:
    logo_hash = _file_hash(PROJECT_ROOT / "reference_files" / "astauto-light-text_web.jpg")
    for result, reference in (
        (electric_report, ELECTRIC_REFERENCE_DECK),
        (hybrid_report, ELECTRIC_REFERENCE_DECK),
    ):
        generated_hashes = _media_hashes(result.presentation_path)
        assert len(generated_hashes) >= len(_media_hashes(reference))
        assert logo_hash in generated_hashes


def test_profile_powerpoint_dynamic_values_update_without_losing_reference_runs(
    electric_report,
    hybrid_report,
    tmp_path: Path,
) -> None:
    electric_result = _with_values(
        electric_report.excel_result,
        {
            "distance_km_last": 13.5,
            "battery_soc_last": 44.4,
            "battery_energy_consumption_wh_per_km": 1234.5,
        },
    )
    electric_output = build_profile_powerpoint_report(electric_result, tmp_path / "electric_dynamic")
    electric = Presentation(electric_output.presentation_path)
    assert _run_texts(list(electric.slides[0].shapes)[18]) == ["13.50", " km"]
    assert _run_texts(list(electric.slides[0].shapes)[26]) == ["44.40", " %"]
    assert _run_texts(list(electric.slides[11].shapes)[4]) == [
        "13.50 km",
        "  covered   \u00b7   SOC  ",
        "44.40 %",
        "   \u00b7   consumption  ",
        "1,234.5 Wh/km",
    ]

    hybrid_result = _with_values(
        hybrid_report.excel_result,
        {
            "engine_fuel_consumption_last": 8.75,
            "generator_power_1_max": 42.0,
            "engine_power_required_max": 55.0,
        },
    )
    hybrid_output = build_profile_powerpoint_report(hybrid_result, tmp_path / "hybrid_dynamic")
    hybrid_text = _visible_text(hybrid_output.presentation_path)
    assert "8.75 kg" in hybrid_text
    assert "42.00 kW" in hybrid_text
    assert "55.00 kW" in hybrid_text
    assert "RANGE EXTENDER INACTIVE IN THIS SIMULATION" not in hybrid_text


def test_profile_powerpoint_latest_electric_uses_corrected_range_85(tmp_path: Path) -> None:
    report = generate_reporting_profile_engineering_report(
        _latest_electric_csv(),
        ELECTRIC_PROFILE,
        tmp_path / "latest_electric",
        ImportOptions(strict=True),
    )
    text = _visible_text(report.presentation_path)
    kpis = {item.definition.kpi_id: item.value for item in report.excel_result.statistics_result.kpis}
    stats = {item.definition.statistic_id: item.value for item in report.excel_result.statistics_result.statistics}

    assert report.report_path.name == _latest_electric_csv().with_suffix(".xlsx").name
    assert report.presentation_path.name == _latest_electric_csv().with_suffix(".pptx").name
    assert stats["battery_power_max"] == pytest.approx(0.0)
    assert kpis["battery_capacity_100"] == pytest.approx(50.0)
    assert kpis["range_85_battery_km"] == pytest.approx(11.24909139072848)
    assert "RANGE @ 85%" in text
    assert "11.25 km" in text
    assert "9.47 km" not in text
    assert "Road Profile" in text
    assert "Wheel Steering Angles" in text
    assert "MAX HEIGHT" in text
    assert "5.99 m" in text
    assert "MAX ABS STEER" in text
    assert "0.00\u00b0" in text


def test_profile_powerpoint_traction_cards_consume_canonical_metrics(tmp_path: Path) -> None:
    report = generate_reporting_profile_engineering_report(
        _latest_hybrid_csv(),
        HYBRID_PROFILE,
        tmp_path / "hybrid_traction_mapping",
        ImportOptions(strict=True),
    )
    stats = _profile_statistics_as_powerpoint_statistics(report.excel_result)
    by_id = {item.statistic_id: item for item in stats.statistics}
    text = _visible_text(report.presentation_path)

    assert by_id["edu_mech_power_rl_max"].display_name == "EDU MAX POWER"
    assert by_id["edu_mech_power_rl_max"].channel_id == "edu_mech_power_rl"
    assert by_id["edu_mech_power_rl_max"].value == pytest.approx(55.53472977546917)
    assert by_id["total_edu_mech_power_max"].display_name == "MAX TOTAL EDU MECH POWER"
    assert by_id["total_edu_mech_power_max"].channel_id == "total_edu_mech_power"
    assert by_id["total_edu_mech_power_max"].value == pytest.approx(111.06945955093833)
    slide = Presentation(report.presentation_path).slides[8]
    slide_text = [shape.text for shape in slide.shapes if shape.has_text_frame]
    assert "RR EDU MAX POWER" in slide_text
    assert "RR WHEEL MAX POWER" in slide_text
    for channel in ("edu_mech_power_rr", "wheel_power_rr"):
        item = by_id[channel + "_max"]
        assert item.channel_id == channel
        assert item.value == pytest.approx(report.excel_result.math_result.values_by_semantic_name[channel].max())
        assert f"{item.value:.2f} kW" in slide_text
    assert "55.53 kW" in text
    assert "111.07 kW" not in text
    assert "WHEEL MAX POWER" in text
    assert "EDU MAX SPEED" in text
    assert "EDU MAX TORQUE" in text


def test_profile_powerpoint_replaces_mission_with_drive_cycle(electric_report, hybrid_report) -> None:
    for result in (electric_report, hybrid_report):
        text = _visible_text(result.presentation_path)
        assert "DRIVE CYCLE TIME" in text
        assert "Machine Specifications" in text
        assert "MISSION TIME" not in text
        assert "Mission Structure" not in text
        assert "Mission duration" not in text
        assert "Mission distance" not in text


def test_profile_powerpoint_astauto_theme_constants_are_configured(electric_report) -> None:
    config = _profile_powerpoint_config(electric_report.excel_result, output_filename="theme_check.pptx")
    assert config["theme"]["accent_fill"] == "2E56D0"
    assert config["theme"]["accent_border"] == "17246E"
    assert config["theme"]["rule_color"] == "D98A2B"
    assert config["theme"]["text_color"] == "0E1A4A"


def test_profile_powerpoint_latest_caiman_hybrid_uses_dynamic_identity(tmp_path: Path) -> None:
    report = generate_reporting_profile_engineering_report(
        _latest_hybrid_csv(),
        HYBRID_PROFILE,
        tmp_path / "caiman_hybrid",
        ImportOptions(strict=True),
    )
    text = _visible_text(report.presentation_path)

    assert report.report_path.name == _latest_hybrid_csv().with_suffix(".xlsx").name
    assert report.presentation_path.name == _latest_hybrid_csv().with_suffix(".pptx").name
    assert report.excel_result.report_metadata.report_title == "Caiman SP Hybrid"
    assert _slide_titles(report.presentation_path)[0] == "Caiman SP Hybrid"
    assert "RoboSprayer Hybrid" not in text
    assert "Caiman SP Hybrid" in text
    assert "v1.5.1" in text
    assert "The range extender becomes active at approximately 15 min, with generator power reaching 80 kW." in text
    assert "Range-extender activity is derived from non-zero resolved engine/generator statistics." not in text
    values = {item.definition.statistic_id: item.value for item in report.excel_result.statistics_result.statistics}
    assert values["wheel_power_total_max"] > 100.0
    assert "WHEEL MAX POWER" in text

    prs = Presentation(report.presentation_path)
    assert len(prs.slides) == 12
    slide_8_text = [shape.text.strip() for shape in prs.slides[7].shapes if getattr(shape, "text", "").strip()]
    for label in ("AGRO CAPACITY (INFERRED)", "NET AGRO CHARGE/DISCHARGE RATE", "FINAL BATTERY SOC", "FUEL CONSUMPTION", "DRIVE CYCLE TIME"):
        assert label in slide_8_text
    assert "FUEL\nCONSUMPTION" not in text
    assert "ROAD HEIGHT NOT AVAILABLE" in text
    assert "The active Hybrid source profile does not expose a Road Height channel." in text
    assert "All steering-angle channels remain at 0.00\u00b0 for this drive cycle." in text

    overview = prs.slides[1]
    reference = Presentation(ELECTRIC_REFERENCE_DECK).slides[1]
    assert overview.shapes[2].text == "System & Simulation Overview"
    assert overview.shapes[3].text == "Hybrid profile resolution and deterministic simulation scope"
    for index, heading in ((17, "Machine Specifications"), (22, "Hybrid System Context")):
        assert overview.shapes[index].text == heading
        run = overview.shapes[index].text_frame.paragraphs[0].runs[0]
        assert run.font.name == "Cambria" and run.font.size.pt == 17 and run.font.bold
        assert str(run.font.color.rgb) == "0E1A4A"
    expected_bodies = {
        18: [
            "Machine: Caiman SP; powertrain: Hybrid.",
            "Mass / GVW: 9,300 kg (TBC); target speed: Not specified",
            "Battery: Not specified; motor: Not specified",
            "Generator: Not specified; engine: Not specified",
        ],
        23: [
            "Battery SOC: 57.40 % to 46.20 %", "Fuel consumption: 3.63 kg",
            "Maximum generator power: 80.00 kW",
            "Range-extender activity is reported directly from resolved simulation channels.",
            "Inactive channels remain visible as zero deterministic outputs.",
        ],
    }
    for index, statements in expected_bodies.items():
        body = overview.shapes[index]
        paragraphs = body.text_frame.paragraphs
        assert [p.text for p in paragraphs] == [f"\u25b8  {line}" for line in statements]
        source = reference.shapes[index].text_frame.paragraphs[0]
        for paragraph in paragraphs:
            bullet, content = paragraph.runs
            assert bullet.text == "\u25b8  " and str(bullet.font.color.rgb) == "2E56D0"
            assert str(content.font.color.rgb) == "29384D" and not content.font.bold
            for run, reference_run in zip(paragraph.runs, source.runs):
                assert run.font.name == "Calibri" and run.font.size.pt == 11.5
                assert etree.tostring(run._r.rPr) == etree.tostring(reference_run._r.rPr)
            assert etree.tostring(paragraph._p.pPr) == etree.tostring(source._p.pPr)
        assert body.text_frame.margin_left == reference.shapes[index].text_frame.margin_left
        assert body.top + body.height <= overview.shapes[24].top
    assert [overview.shapes[i].text for i in (5, 7, 9, 11, 13)] == [
        "Mass 9,300 kg (TBC)", "Hybrid powertrain", "Target Not specified",
        "Battery Not specified", "Motor Not specified",
    ]
    assert [overview.shapes[i].text for i in (26, 30, 34, 38)] == [
        "DRIVE CYCLE TIME", "DISTANCE", "MAX SPEED", "MAX GEN POWER",
    ]
    assert [overview.shapes[i].text for i in (27, 31, 35, 39)] == [
        "29.48 min", "12.00 km", "33.78 kph", "80.00 kW",
    ]
    assert len(overview.shapes) == len(reference.shapes)
    for actual, expected in zip(overview.shapes, reference.shapes):
        assert (actual.left, actual.top, actual.width, actual.height) == (
            expected.left, expected.top, expected.width, expected.height,
        )


def test_profile_powerpoint_content_profiles_keep_their_definitions_and_share_visual_template() -> None:
    electric_source = ELECTRIC_PROFILE.read_text(encoding="utf-8")
    hybrid_source = HYBRID_PROFILE.read_text(encoding="utf-8")
    engine_source = Path("src/vsm_postprocessing/profile_powerpoint_report_engine.py").read_text(encoding="utf-8")

    assert "powerpoint_template: reference_files/RoboSprayer_Electric_Report_Astauto_Colours.pptx" in electric_source
    assert "powerpoint_template: reference_files/Caiman_SP_Hybrid_Report_Astauto_Colours.pptx" in hybrid_source
    assert "fallback_mode: auxiliary_tyre_energy" not in electric_source
    legacy_template = "Hybrid_SP_" + "Cai" + "man" + "_Sprayer_Report_FINAL (1).pptx"
    assert legacy_template not in electric_source
    assert legacy_template not in hybrid_source
    for forbidden in ("3853", "12.00 km", "64.20 min", "2804.6", "17,418", "114.00 km", "290.28 min"):
        assert forbidden not in engine_source


def test_streamlit_profile_workflow_exposes_powerpoint_without_custom_analysis_regression() -> None:
    source = (PROJECT_ROOT / "src" / "vsm_postprocessing" / "ui_app.py").read_text(encoding="utf-8")

    assert "Custom Analysis" in source
    assert "generate_reporting_profile_engineering_report" in source
    assert "Download PowerPoint Engineering Report" in source
    assert "PowerPoint output is not available yet" not in source


def _slide_titles(path: Path) -> list[str]:
    prs = Presentation(path)
    titles = []
    for index, slide in enumerate(prs.slides, start=1):
        texts = [getattr(shape, "text", "").strip() for shape in slide.shapes if getattr(shape, "text", "").strip()]
        titles.append(texts[1] if index == 1 else texts[0])
    return titles


def _reference_titles(path: Path) -> list[str]:
    prs = Presentation(path)
    slots = {
        "electric": {1: 3, 2: 2, 3: 2, 4: 2, 5: 2, 6: 2, 7: 2, 8: 2, 9: 2, 10: 2},
        "hybrid": {1: 2, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0, 7: 0, 8: 0, 9: 0, 10: 1},
    }
    key = "electric" if "Electric" in path.name else "hybrid"
    return [list(slide.shapes)[slots[key][index]].text.strip() for index, slide in enumerate(prs.slides, start=1)]


def _first_run_font(shape):
    paragraph = shape.text_frame.paragraphs[0]
    return paragraph.runs[0].font if paragraph.runs else paragraph.font


def _run_texts(shape) -> list[str]:
    return _run_texts_from_paragraph(shape.text_frame.paragraphs[0])


def _run_texts_from_paragraph(paragraph) -> list[str]:
    return [run.text for run in paragraph.runs]


def _run_styles(shape) -> list[tuple[str | None, float | None, bool | None, str | None]]:
    styles = []
    for run in shape.text_frame.paragraphs[0].runs:
        font = run.font
        styles.append(
            (
                font.name,
                font.size.pt if font.size else None,
                font.bold,
                str(font.color.rgb) if getattr(font.color, "rgb", None) else None,
            )
        )
    return styles


def _find_text_shape(slide, text: str):
    return next(shape for shape in slide.shapes if getattr(shape, "has_text_frame", False) and text in shape.text)


def _shape_geometry(shape) -> tuple[int, int, int, int]:
    return shape.left, shape.top, shape.width, shape.height


def _shape_geometry_in(shape) -> tuple[float, float, float, float]:
    return tuple(value / 914400 for value in _shape_geometry(shape))


def _assert_geometry_close(generated_shape, reference_shape, tolerance: float = 0.015) -> None:
    for generated, reference in zip(
        _shape_geometry_in(generated_shape), _shape_geometry_in(reference_shape)
    ):
        assert generated == pytest.approx(reference, abs=tolerance)


def _picture_geometries(shapes) -> set[tuple[int, int, int, int]]:
    return {_shape_geometry(shape) for shape in shapes if shape.shape_type == 13}


def _largest_plot_picture(slide):
    pictures = [
        shape
        for shape in slide.shapes
        if shape.shape_type == 13 and shape.width > 2_000_000 and shape.height > 2_000_000
    ]
    return max(pictures, key=lambda shape: shape.width * shape.height)


def _media_hashes(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as package:
        return sorted(
            hashlib.sha256(package.read(name)).hexdigest()
            for name in package.namelist()
            if name.startswith("ppt/media/") and not name.endswith("/")
        )


def _file_hash(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _picture_hashes_by_slide(path: Path) -> dict[int, list[str]]:
    prs = Presentation(path)
    return {
        index: [
            hashlib.sha256(shape.image.blob).hexdigest()
            for shape in slide.shapes
            if shape.shape_type == 13
        ]
        for index, slide in enumerate(prs.slides, start=1)
    }


def _with_values(excel_result, replacements: dict[str, float]):
    result = copy.copy(excel_result)
    statistics_result = copy.copy(excel_result.statistics_result)
    statistics_result.statistics = [
        replace(item, value=replacements.get(item.definition.statistic_id, item.value))
        for item in statistics_result.statistics
    ]
    statistics_result.kpis = [
        replace(item, value=replacements.get(item.definition.kpi_id, item.value))
        for item in statistics_result.kpis
    ]
    result.statistics_result = statistics_result
    return result


def _visible_text(path: Path) -> str:
    prs = Presentation(path)
    return "\n".join(
        getattr(shape, "text", "")
        for slide in prs.slides
        for shape in slide.shapes
        if getattr(shape, "text", "").strip()
    )


@pytest.mark.parametrize("fixture_name", ["electric_report", "hybrid_report"])
def test_all_generated_slides_share_electric_visual_system(request, fixture_name):
    import hashlib
    from vsm_postprocessing.profile_powerpoint_report_engine import _ASTAUTO_LOGO_WIDTH, _ASTAUTO_LOGO_TOP, _ASTAUTO_LOGO_RIGHT_MARGIN
    result = request.getfixturevalue(fixture_name)
    prs = Presentation(result.presentation_path)
    reference = Presentation(ELECTRIC_REFERENCE_DECK)
    expected_hash = hashlib.sha256((PROJECT_ROOT / "reference_files/astauto-light-text_web.jpg").read_bytes()).hexdigest()
    for index, slide in enumerate(prs.slides):
        role = 9 if index == 11 else 8 if index in (9, 10) else index
        assert slide.element.cSld.bg.xml == reference.slides[role].element.cSld.bg.xml
        expected_title = result.powerpoint_result.powerpoint_result.config.slides[index].title
        title = _find_text_shape(slide, expected_title)
        font = _first_run_font(title)
        assert font.name == "Cambria" and font.bold
        assert font.size.pt == (46 if index == 0 else 25)
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    assert run.font.name not in {"Arial", "Georgia", "Aptos"}
        logos = [s for s in slide.shapes if s.shape_type == 13 and s.top == _ASTAUTO_LOGO_TOP
                 and s.left == prs.slide_width - _ASTAUTO_LOGO_RIGHT_MARGIN - _ASTAUTO_LOGO_WIDTH]
        assert len(logos) == 1, index + 1
        assert hashlib.sha256(logos[0].image.blob).hexdigest() == expected_hash
        assert logos[0].width == _ASTAUTO_LOGO_WIDTH
        footer = _find_text_shape(slide, "VSM ENGINEERING   \u00b7   POST-PROCESSING TOOL  v1.5.1")
        assert footer.left == 548640 and footer.top == 6419088
        assert _first_run_font(footer).name == "Calibri"
        if index not in (9, 10):
            from vsm_postprocessing.profile_powerpoint_report_engine import _format_statistic_value
            report = result.powerpoint_result.powerpoint_result
            statistics = {item.statistic_id: item for item in report.statistics_result.statistics}
            values = {" ".join(shape.text.split()) for shape in slide.shapes if shape.has_text_frame}
            from vsm_postprocessing.agro_reporting import reporting_metric_rows
            reporting = {row['metric_id']: row['display'] for row in reporting_metric_rows(result.excel_result.statistics_result, result.report_metadata)}
            for metric_id in report.config.slides[index].statistic_ids:
                if metric_id in statistics:
                    expected = reporting.get(metric_id, _format_statistic_value(statistics[metric_id]))
                    assert " ".join(expected.split()) in values, (index + 1, metric_id)
        if index in (9, 10):
            caption = _find_text_shape(slide, result.powerpoint_result.powerpoint_result.config.slides[index].subtitle)
            assert caption.top == reference.slides[8].shapes[3].top
            assert caption.left == reference.slides[8].shapes[3].left
            caption_font = _first_run_font(caption)
            assert caption_font.name == "Calibri" and caption_font.size.pt == 12.5 and caption_font.italic


def test_logo_slot_repairs_wrong_picture_and_is_idempotent():
    from pptx.util import Inches
    from vsm_postprocessing.profile_powerpoint_report_engine import _add_astauto_logo
    prs = Presentation(ELECTRIC_REFERENCE_DECK)
    slide = prs.slides[7]
    for shape in list(slide.shapes):
        if shape.shape_type == 13 and shape.top < Inches(.5) and shape.left > Inches(11):
            shape.element.getparent().remove(shape.element)
    slide.shapes.add_picture(str(PROJECT_ROOT / "reference_files/Wheel_Steering_Angles_Reference.png"),
                             prs.slide_width - Inches(.28) - Inches(1.45), Inches(.16), width=Inches(1.45))
    _add_astauto_logo(slide, prs)
    _add_astauto_logo(slide, prs)
    logos = [s for s in slide.shapes if s.shape_type == 13 and s.top == Inches(.16)]
    assert len(logos) == 1
    assert logos[0].image.blob == (PROJECT_ROOT / "reference_files/astauto-light-text_web.jpg").read_bytes()


def test_plot_replacement_rejects_logo_slot(tmp_path):
    from types import SimpleNamespace
    from vsm_postprocessing.errors import PowerPointReportError
    from vsm_postprocessing.profile_powerpoint_report_engine import _replace_plot_slots
    prs = Presentation(ELECTRIC_REFERENCE_DECK)
    slide = prs.slides[7]
    shapes = list(slide.shapes)
    index = next(i for i,s in enumerate(shapes) if s.shape_type == 13 and s.top < 300000 and s.left > 10000000)
    layout = SimpleNamespace(plot_slots={8: (SimpleNamespace(picture=index),)})
    rendered = SimpleNamespace(png_file=str(PROJECT_ROOT / "reference_files/astauto-light-text_web.jpg"))
    with pytest.raises(PowerPointReportError, match="never a header/logo"):
        _replace_plot_slots(slide, shapes, 8, ["plot"], {"plot": rendered}, tmp_path, layout)


def test_shared_cards_expand_for_five_metric_variant_without_losing_content():
    from types import SimpleNamespace
    from vsm_postprocessing.profile_powerpoint_report_engine import _replace_kpi_slots, _ELECTRIC_LAYOUT
    prs = Presentation(ELECTRIC_REFERENCE_DECK)
    slide = prs.slides[7]
    original_pictures = _picture_geometries(list(slide.shapes))
    statistics = [SimpleNamespace(display_name=f"Metric {i}", value=100 + i, channel_unit="kW") for i in range(5)]
    _replace_kpi_slots(list(slide.shapes), 8, statistics, _ELECTRIC_LAYOUT)
    texts = [s.text for s in slide.shapes if s.has_text_frame]
    for i in range(5):
        assert f"Metric {i}" in texts
        assert f"{100+i:.2f} kW" in texts
    assert _picture_geometries(list(slide.shapes)) == original_pictures
    title = _find_text_shape(slide, "Agrochemical & Battery Behaviour")
    assert _first_run_font(title).name == "Cambria"

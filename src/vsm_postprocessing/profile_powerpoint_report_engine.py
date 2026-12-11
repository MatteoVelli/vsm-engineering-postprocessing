from __future__ import annotations

from copy import deepcopy
import json
import math
import re
import warnings
from dataclasses import asdict, dataclass, replace
from pathlib import Path
from typing import Any, Mapping

import yaml
import numpy as np
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.util import Inches, Pt
from pptx.parts.slide import SlideLayoutPart
from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

from .errors import PowerPointReportError
from .battery import AUTONOMY_ID
from .diagnostics import diagnostic_records, visible_diagnostics
from .excel_report_engine import ProfileExcelReportResult, generate_profile_excel_report
from .importer import ImportOptions
from .powerpoint_report_engine import (
    PowerPointReportResult,
    load_powerpoint_report_config,
    _write_metadata as _write_powerpoint_metadata,
)
from .profile_statistics import CanonicalReportMetric, build_canonical_report_metrics
from .profile_soil_kpis import build_soil_powerpoint_metrics, soil_kpi_cards
from .profile_plotting import ProfilePlottingResult, render_profile_plots
from .report_metadata import ReportMetadata
from .agro_reporting import DEPARTURE_QUALIFICATION, WORK_PER_KM, presentation_reporting_rows
from .machine_specifications import machine_metadata_pills, machine_overview_lines
from .report_profile import ReportingProfile
from .statistics_engine import (
    StatisticResult,
    StatisticsConfig,
    StatisticsOutputOptions,
    StatisticsResult,
    compute_statistic,
)
from .utils import source_report_filename, client_display_filename, normalize_display_unit, sha256_file
from .version import __version__


_AUTONOMY_SLIDES = {'executive_results', 'agrochemical_battery'}

_PRESENTATION_SLIDE_ORDER = (
    "cover",
    "system_overview",
    "executive_results",
    "vehicle_operation",
    "battery_system",
    "battery_power_recovery",
    "range_extender_generator",
    "profile_energy_range",
    "agrochemical_battery",
    "traction_auxiliaries",
    "road_profile",
    "wheel_steering_angles",
    "simulation_summary",
)
_HYBRID_ACTIVITY_IDS = (
    "engine_fuel_consumption_last",
    "fuel_flow_max",
    "engine_speed_max",
    "engine_torque_max",
    "engine_power_required_max",
    "engine_energy_delivered_sum",
    "generator_torque_1_max",
    "generator_power_1_max",
)
@dataclass(frozen=True)
class _AstautoTheme:
    # The approved Electric deck owns native backgrounds, cards, icons and geometry.
    template: str = "reference_files/RoboSprayer_Electric_Report_Astauto_Colours.pptx"
    title_font: str = "Cambria"
    body_font: str = "Calibri"
    title_size: float = 25
    cover_title_size: float = 46
    subtitle_size: float = 12.5
    content_background: str = "F4F6FA"


_PPT_THEME = _AstautoTheme()
_ASTAUTO_LOGO_PATH = Path("reference_files/astauto-light-text_web.jpg")
_ASTAUTO_LOGO_WIDTH = Inches(1.45)
_ASTAUTO_LOGO_TOP = Inches(0.16)
_ASTAUTO_LOGO_RIGHT_MARGIN = Inches(0.28)
_ASTAUTO_BLUE = RGBColor.from_string("2E56D0")
_ASTAUTO_NAVY = RGBColor.from_string("17246E")
_ASTAUTO_ORANGE = RGBColor.from_string("D98A2B")
_ASTAUTO_TEXT = RGBColor.from_string("0E1A4A")
_ASTAUTO_MUTED = RGBColor.from_string("5C6B82")
_ASTAUTO_CARD_BORDER = RGBColor.from_string("E3E8F0")
_ASTAUTO_PANEL_FILL = RGBColor.from_string("F7F9FC")
_V7_REFERENCE_DECK_PATH = Path("reference_files/RoboSprayer_Electric_Report_Astauto_v7.pptx")
_V7_HEADER_ICON_RECT = (0.6, 0.52, 0.64, 0.64)
_V7_HEADER_ICON_IMAGE_RECT = (0.75, 0.67, 0.34, 0.34)
_V7_TITLE_RECT = (1.45, 0.44, 11.4, 0.5)
_V7_SUBTITLE_RECT = (1.47, 0.94, 11.4, 0.32)
_V7_KPI_CARD_LEFT = 0.6
_V7_KPI_CARD_TOP = 1.72
_V7_KPI_CARD_WIDTH = 1.89
_V7_KPI_CARD_HEIGHT = 1.28
_V7_KPI_CARD_GAP = 0.16
_V7_KPI_DOT_OFFSET = (0.18, 0.17, 0.11, 0.11)
_V7_KPI_LABEL_OFFSET = (0.36, 0.11, 1.39, 0.4)
_V7_KPI_VALUE_OFFSET = (0.32, 0.54, 1.47, 0.6)
_V7_ROAD_PANEL_RECT = (3.057, 3.15, 7.22, 3.73)
_V7_ROAD_IMAGE_RECT = (3.177, 3.27, 6.98, 3.49)
_V7_STEERING_PANEL_RECT = (3.337, 3.15, 6.66, 3.45)
_V7_STEERING_IMAGE_RECT = (3.457, 3.27, 6.42, 3.21)
_V7_HYBRID_ROAD_PLOT_PANEL_RECT = (0.9, 3.15, 5.58, 3.45)
_V7_HYBRID_ROAD_PLOT_IMAGE_RECT = (1.02, 3.77, 5.34, 2.67)
_V7_HYBRID_ROAD_HEIGHT_PANEL_RECT = (6.86, 3.15, 5.58, 3.45)
_V7_STEERING_ZERO_NOTE_RECT = (0.6, 6.66, 12.13, 0.24)
_V7_FOOTER_RECT = (0.6, 7.02, 9.0, 0.3)
_V7_PAGE_RECT = (11.0, 7.02, 1.73, 0.3)


@dataclass(frozen=True)
class PowerPointReferenceShapeSpec:
    slide_number: int
    shape_index: int
    name: str
    shape_type: str
    x_in: float
    y_in: float
    width_in: float
    height_in: float
    text: str
    font_family: str | None
    font_size_pt: float | None
    bold: bool | None
    italic: bool | None
    font_color: str | None
    paragraph_alignment: str | None
    fill_color: str | None
    fill_transparency: float | None
    outline_color: str | None
    line_width_pt: float | None
    z_order: int


@dataclass(frozen=True)
class PowerPointReferenceSlideSpec:
    slide_number: int
    title: str | None
    shape_count: int
    picture_count: int
    text_shape_count: int
    shapes: tuple[PowerPointReferenceShapeSpec, ...] = ()


@dataclass(frozen=True)
class PowerPointReferenceDeckSpec:
    source_path: Path
    slide_count: int
    slide_width_in: float
    slide_height_in: float
    titles: tuple[str, ...]
    slides: tuple[PowerPointReferenceSlideSpec, ...]


@dataclass
class ProfilePowerPointReportResult:
    presentation_path: Path
    manifest_path: Path
    summary_path: Path
    config_path: Path
    plot_assets_dir: Path
    excel_result: ProfileExcelReportResult
    powerpoint_result: PowerPointReportResult

    @property
    def sample_count(self) -> int:
        return self.excel_result.sample_count

    @property
    def slide_count(self) -> int:
        return self.powerpoint_result.slide_count

    @property
    def plot_count(self) -> int:
        return self.powerpoint_result.plot_count

    @property
    def displayed_kpi_count(self) -> int:
        return self.powerpoint_result.displayed_kpi_count


@dataclass(frozen=True)
class _TemplateTextSlots:
    title: int
    subtitle: int
    footer: int | None
    page_number: int | None
    body: tuple[int, ...] = ()
    eyebrow: int | None = None


@dataclass(frozen=True)
class _TemplateKpiSlot:
    label: int
    value: int


@dataclass(frozen=True)
class _TemplatePlotSlot:
    picture: int


@dataclass(frozen=True)
class _TemplateLayoutSpec:
    text_slots: dict[int, _TemplateTextSlots]
    kpi_slots: dict[int, tuple[_TemplateKpiSlot, ...]]
    plot_slots: dict[int, tuple[_TemplatePlotSlot, ...]]


_ELECTRIC_TEXT_SLOTS: dict[int, _TemplateTextSlots] = {
    1: _TemplateTextSlots(title=3, subtitle=4, footer=39, page_number=40, body=(6, 8, 10, 12, 14), eyebrow=2),
    2: _TemplateTextSlots(title=2, subtitle=3, footer=40, page_number=41, body=(6, 8, 10, 12, 14, 17, 18, 22, 23)),
    3: _TemplateTextSlots(title=2, subtitle=3, footer=38, page_number=39, body=(37,)),
    4: _TemplateTextSlots(title=2, subtitle=3, footer=21, page_number=22),
    5: _TemplateTextSlots(title=2, subtitle=3, footer=30, page_number=31),
    6: _TemplateTextSlots(title=2, subtitle=3, footer=26, page_number=27),
    7: _TemplateTextSlots(title=2, subtitle=3, footer=33, page_number=34, body=(32,)),
    8: _TemplateTextSlots(title=2, subtitle=3, footer=22, page_number=23),
    9: _TemplateTextSlots(title=2, subtitle=3, footer=30, page_number=31),
    10: _TemplateTextSlots(title=2, subtitle=3, footer=31, page_number=32, body=(4, 6)),
}

_ELECTRIC_KPI_SLOTS: dict[int, tuple[_TemplateKpiSlot, ...]] = {
    1: (_TemplateKpiSlot(17, 18), _TemplateKpiSlot(21, 22), _TemplateKpiSlot(25, 26), _TemplateKpiSlot(29, 30), _TemplateKpiSlot(33, 34), _TemplateKpiSlot(37, 38)),
    2: (_TemplateKpiSlot(26, 27), _TemplateKpiSlot(30, 31), _TemplateKpiSlot(34, 35), _TemplateKpiSlot(38, 39)),
    3: (_TemplateKpiSlot(7, 8), _TemplateKpiSlot(11, 12), _TemplateKpiSlot(15, 16), _TemplateKpiSlot(19, 20), _TemplateKpiSlot(23, 24), _TemplateKpiSlot(27, 28), _TemplateKpiSlot(31, 32), _TemplateKpiSlot(35, 36)),
    4: (_TemplateKpiSlot(6, 7), _TemplateKpiSlot(10, 11), _TemplateKpiSlot(14, 15), _TemplateKpiSlot(18, 19)),
    5: (_TemplateKpiSlot(6, 7), _TemplateKpiSlot(10, 11), _TemplateKpiSlot(14, 15), _TemplateKpiSlot(18, 19), _TemplateKpiSlot(22, 23), _TemplateKpiSlot(26, 27)),
    6: (_TemplateKpiSlot(6, 7), _TemplateKpiSlot(10, 11), _TemplateKpiSlot(14, 15), _TemplateKpiSlot(18, 19), _TemplateKpiSlot(22, 23)),
    7: (_TemplateKpiSlot(6, 7), _TemplateKpiSlot(10, 11), _TemplateKpiSlot(14, 15), _TemplateKpiSlot(18, 19), _TemplateKpiSlot(22, 23), _TemplateKpiSlot(26, 27)),
    8: (_TemplateKpiSlot(6, 7), _TemplateKpiSlot(10, 11), _TemplateKpiSlot(14, 15), _TemplateKpiSlot(18, 19)),
    9: (_TemplateKpiSlot(6, 7), _TemplateKpiSlot(10, 11), _TemplateKpiSlot(14, 15), _TemplateKpiSlot(18, 19), _TemplateKpiSlot(22, 23), _TemplateKpiSlot(26, 27)),
    10: (_TemplateKpiSlot(9, 10), _TemplateKpiSlot(13, 14), _TemplateKpiSlot(17, 18), _TemplateKpiSlot(21, 22), _TemplateKpiSlot(25, 26), _TemplateKpiSlot(29, 30)),
}

_ELECTRIC_PLOT_SLOTS: dict[int, tuple[_TemplatePlotSlot, ...]] = {
    4: (_TemplatePlotSlot(23),),
    5: (_TemplatePlotSlot(32), _TemplatePlotSlot(33)),
    6: (_TemplatePlotSlot(28), _TemplatePlotSlot(29)),
    7: (_TemplatePlotSlot(35), _TemplatePlotSlot(36)),
    8: (_TemplatePlotSlot(24), _TemplatePlotSlot(25)),
    9: (_TemplatePlotSlot(32), _TemplatePlotSlot(33)),
}

_ELECTRIC_LAYOUT = _TemplateLayoutSpec(_ELECTRIC_TEXT_SLOTS, _ELECTRIC_KPI_SLOTS, _ELECTRIC_PLOT_SLOTS)

def inspect_reference_powerpoint_layout(path: str | Path) -> PowerPointReferenceDeckSpec:
    """Return a concise structural specification for a reference PowerPoint deck."""

    source = Path(path).expanduser().resolve()
    if not source.exists() or not source.is_file():
        raise PowerPointReportError(f"Reference PowerPoint deck does not exist: {source}")
    try:
        prs = Presentation(source)
    except Exception as exc:
        raise PowerPointReportError(f"Could not open reference PowerPoint deck '{source}': {exc}") from exc

    slides: list[PowerPointReferenceSlideSpec] = []
    titles: list[str] = []
    for slide_number, slide in enumerate(prs.slides, start=1):
        text_items: list[str] = []
        picture_count = 0
        text_shape_count = 0
        shape_specs: list[PowerPointReferenceShapeSpec] = []
        for shape in slide.shapes:
            if shape.shape_type == 13:
                picture_count += 1
            if getattr(shape, "has_text_frame", False):
                text = " ".join(paragraph.text for paragraph in shape.text_frame.paragraphs).strip()
                if text:
                    text_shape_count += 1
                    text_items.append(text)
            shape_specs.append(_reference_shape_spec(slide_number, len(shape_specs), shape))
        title = text_items[0] if text_items else None
        if title:
            titles.append(title)
        slides.append(
            PowerPointReferenceSlideSpec(
                slide_number=slide_number,
                title=title,
                shape_count=len(slide.shapes),
                picture_count=picture_count,
                text_shape_count=text_shape_count,
                shapes=tuple(shape_specs),
            )
        )
    return PowerPointReferenceDeckSpec(
        source_path=source,
        slide_count=len(prs.slides),
        slide_width_in=round(prs.slide_width / 914400, 3),
        slide_height_in=round(prs.slide_height / 914400, 3),
        titles=tuple(titles),
        slides=tuple(slides),
    )


def _reference_shape_spec(slide_number: int, shape_index: int, shape: Any) -> PowerPointReferenceShapeSpec:
    font_family = None
    font_size_pt = None
    bold = None
    italic = None
    font_color = None
    paragraph_alignment = None
    text = ""
    if getattr(shape, "has_text_frame", False):
        text = shape.text.strip()
        paragraphs = shape.text_frame.paragraphs
        if paragraphs:
            paragraph_alignment = str(paragraphs[0].alignment) if paragraphs[0].alignment is not None else None
            font = paragraphs[0].runs[0].font if paragraphs[0].runs else paragraphs[0].font
            font_family = font.name
            font_size_pt = round(font.size.pt, 2) if font.size is not None else None
            bold = font.bold
            italic = font.italic
            font_color = _color_hex(font.color)
    return PowerPointReferenceShapeSpec(
        slide_number=slide_number,
        shape_index=shape_index,
        name=shape.name,
        shape_type=str(shape.shape_type),
        x_in=round(shape.left / 914400, 3),
        y_in=round(shape.top / 914400, 3),
        width_in=round(shape.width / 914400, 3),
        height_in=round(shape.height / 914400, 3),
        text=text,
        font_family=font_family,
        font_size_pt=font_size_pt,
        bold=bold,
        italic=italic,
        font_color=font_color,
        paragraph_alignment=paragraph_alignment,
        fill_color=_shape_fill_color(shape),
        fill_transparency=_fill_transparency(shape),
        outline_color=_color_hex(getattr(getattr(shape, "line", None), "color", None)),
        line_width_pt=round(shape.line.width.pt, 2) if getattr(shape, "line", None) is not None and shape.line.width else None,
        z_order=shape_index,
    )


def _color_hex(color: Any) -> str | None:
    if color is None:
        return None
    try:
        rgb = color.rgb
    except Exception:
        return None
    return str(rgb) if rgb is not None else None


def _fill_transparency(shape: Any) -> float | None:
    try:
        return float(shape.fill.transparency)
    except Exception:
        return None


def _shape_fill_color(shape: Any) -> str | None:
    try:
        return _color_hex(shape.fill.fore_color)
    except Exception:
        return None


def generate_profile_powerpoint_report(
    input_file: str | Path,
    profile_file: str | Path,
    output_dir: str | Path,
    import_options: ImportOptions | None = None,
    *,
    output_filename: str | None = None,
    machine_name_override: str | None = None,
) -> ProfilePowerPointReportResult:
    excel_result = generate_profile_excel_report(
        input_file,
        profile_file,
        output_dir,
        import_options,
        machine_name_override=machine_name_override,
    )
    return build_profile_powerpoint_report(excel_result, output_dir, output_filename=output_filename)


def build_profile_powerpoint_report(
    excel_result: ProfileExcelReportResult,
    output_dir: str | Path,
    *,
    output_filename: str | None = None,
) -> ProfilePowerPointReportResult:
    profile = excel_result.profile
    if profile.presentation is None or not profile.presentation.slides:
        raise PowerPointReportError(f"Reporting profile '{profile.profile_id}' does not define presentation slides")

    destination = Path(output_dir).expanduser().resolve()
    destination.mkdir(parents=True, exist_ok=True)
    config_path = destination / "profile_powerpoint_report_config.yaml"
    payload = _profile_powerpoint_config(
        excel_result,
        output_filename=output_filename or _report_output_filename(excel_result.report_metadata, ".pptx"),
    )
    motor_capability = None
    motor_status = None
    if profile.metadata.powertrain in {'electric', 'hybrid'}:
        from .motor_capability import read_motor_capability, render_motor_capability, insert_motor_slide_definition
        motor_status = (excel_result.workbook_structure or {}).get('motor_capability', {
            'status': 'omitted', 'warning': 'Motor capability slide omitted: this report has no validated motor capability inputs.'})
        if motor_status['status'] == 'included':
            motor_capability = render_motor_capability(read_motor_capability(excel_result.report_path), destination / 'motor_capability')
            motor_capability['profile_id'] = profile.profile_id
            motor_capability['input_origin'] = 'Current-run user-provided motor reference curves'
            payload['slides'] = insert_motor_slide_definition(payload['slides'])
            motor_status = {'status': 'included', **motor_capability}
            for warning in motor_capability['warnings']:
                warnings.warn(warning, UserWarning, stacklevel=2)
    extra_ids = {row['metric_id'] for row in presentation_reporting_rows(excel_result.statistics_result, excel_result.report_metadata)}
    for slide in payload['slides']:
        if slide['slide_id'] == 'agrochemical_battery':
            slide['statistics'] = ['agro_capacity_observed_kg', WORK_PER_KM] + [
                name for name in slide['statistics'] if name != 'agrochemical_discharge_max']
            if len(slide['statistics']) > 6:
                slide['layout'] = 'profile_extended_kpis'
    for slide in payload['slides']:
        if slide['slide_id'] == 'battery_system' and 'battery_mass_kg' in extra_ids:
            slide['statistics'].append('battery_mass_kg')
            slide['layout'] = 'profile_extended_kpis'
    if profile.metadata.excel_template:
        # An explicitly deselected card/chart has no content of that type. Keep
        # the fixed template page, using the valid empty overview configuration.
        for slide in payload["slides"]:
            if ((slide["type"] == "kpi_grid" and not slide["statistics"])
                    or (slide["type"] in {"plot_full", "plot_pair"} and not slide["plots"])):
                slide["type"] = "overview"
    config_path.write_text(
        yaml.safe_dump(
            payload,
            sort_keys=False,
            allow_unicode=False,
        ),
        encoding="utf-8",
    )
    builder = _build_template_profile_powerpoint_report
    if profile.metadata.powertrain == "diesel":
        from .diesel_powerpoint_report import build_diesel_powerpoint

        builder = build_diesel_powerpoint
    builder_options = {} if profile.metadata.powertrain == 'diesel' else {'motor_capability': motor_capability, 'motor_status': motor_status}
    powerpoint_result = builder(
        excel_result,
        config_path,
        destination,
        plot_assets_dir=excel_result.plot_assets_dir,
        **builder_options,
    )
    result = ProfilePowerPointReportResult(
        presentation_path=powerpoint_result.presentation_path,
        manifest_path=powerpoint_result.manifest_path,
        summary_path=powerpoint_result.summary_path,
        config_path=config_path,
        plot_assets_dir=excel_result.plot_assets_dir,
        excel_result=excel_result,
        powerpoint_result=powerpoint_result,
    )
    _write_profile_manifest(result)
    return result


def _profile_powerpoint_plots(
    excel_result: ProfileExcelReportResult, output_dir: Path,
) -> ProfilePlottingResult:
    """Render configured presentation series without changing Excel assets/data."""
    original = excel_result.plotting_result
    presentation = excel_result.profile.presentation
    overrides = presentation.plot_series_overrides if presentation else {}
    agro = excel_result.statistics_result.reporting_agro
    payload_plots = {p.plot_id for p in original.rendered_plots
                     if agro and agro.capacity.status == 'inferred' and 'reporting_agro_mass' in p.primary_series_ids}
    redraw = overrides.keys() | payload_plots
    if not redraw:
        return original
    definitions = tuple(replace(plot, series=overrides.get(plot.plot_id, plot.series))
                        for plot in excel_result.profile.plots if plot.plot_id in redraw)
    rendered = render_profile_plots(
        excel_result.dataset, replace(excel_result.profile, plots=definitions),
        output_dir / "presentation_plots", resolution=excel_result.resolution,
        math_result=excel_result.math_result, reporting_agro=agro,
        payload_mass_label="Payload Mass" if agro and agro.capacity.status == "inferred" else None,
    )
    updated = {plot.plot_id: plot for plot in original.rendered_plots if plot.plot_id not in redraw}
    updated.update({plot.plot_id: plot for plot in rendered.rendered_plots})
    return replace(
        original,
        rendered_plots=[updated[plot.plot_id] for plot in sorted(excel_result.profile.plots, key=lambda plot: plot.order or 999_999)
                        if plot.plot_id in updated],
        unavailable_plots=[plot for plot in original.unavailable_plots if plot.definition.plot_id not in redraw]
                          + rendered.unavailable_plots,
        series_summaries={**{key: value for key, value in original.series_summaries.items() if key not in redraw},
                          **rendered.series_summaries},
    )


def _build_template_profile_powerpoint_report(
    excel_result: ProfileExcelReportResult,
    config_path: Path,
    output_dir: Path,
    *,
    plot_assets_dir: Path,
    motor_capability: dict | None = None,
    motor_status: dict | None = None,
) -> PowerPointReportResult:
    config = load_powerpoint_report_config(config_path)
    template_path = _resolve_visual_template()
    spec = inspect_reference_powerpoint_layout(template_path)
    if spec.slide_count != 10:
        raise PowerPointReportError(f"Reference PowerPoint template must contain 10 slides: {template_path}")

    statistics_result = _profile_statistics_as_powerpoint_statistics(excel_result)
    statistics_by_id = {item.statistic_id: item for item in statistics_result.statistics}
    plotting_result = _profile_powerpoint_plots(excel_result, output_dir)
    plots_by_id = {item.plot_id: item for item in plotting_result.rendered_plots}
    torque_presentation = None
    if any(s.slide_id == 'torque_maps' for s in config.slides):
        from .torque_maps_presentation import render_torque_maps, torque_maps_metadata
        from .continuous_torque_ppt import continuous_torque_cards
        torque_presentation = torque_maps_metadata(render_torque_maps(excel_result.report_path, output_dir / 'torque_maps_presentation'))
        torque_presentation['kpi_cards'] = continuous_torque_cards(excel_result.continuous_torque_assessment)
    assets = Path(plot_assets_dir).expanduser().resolve()
    layout = _ELECTRIC_LAYOUT
    prs = Presentation(template_path)
    pair_rects = tuple(
        (shape.left, shape.top, shape.width, shape.height)
        for slot in _ELECTRIC_PLOT_SLOTS[9]
        for shape in (prs.slides[8].shapes[slot.picture],)
    )
    prs.core_properties.title = config.title
    prs.core_properties.subject = config.subject or config.subtitle or "Deterministic VSM engineering report"
    prs.core_properties.author = config.author
    prs.core_properties.keywords = config.keywords or ""
    prs.core_properties.comments = config.comments or f"Generated by VSM Engineering Post-Processing Tool v{__version__}"

    if len(config.slides) < 12:
        raise PowerPointReportError(
            f"Profile presentation requires at least 12 slides but generated configuration has {len(config.slides)}"
        )
    if len(prs.slides) != 10:
        raise PowerPointReportError(f"Profile presentation requires a 10-slide Astauto template: {template_path}")

    for slide_number, (slide, slide_def) in enumerate(zip(list(prs.slides)[:9], config.slides[:9]), start=1):
        _render_template_slide(
            slide,
            slide_number,
            len(config.slides),
            slide_def,
            statistics_by_id,
            plots_by_id,
            assets,
            config.footer,
            excel_result,
            layout,
        )
        _add_astauto_logo(slide, prs)

    summary_slide = list(prs.slides)[9]
    _render_template_slide(
        summary_slide,
        len(config.slides),
        len(config.slides),
        config.slides[-1],
        statistics_by_id,
        plots_by_id,
        assets,
        config.footer,
        excel_result,
        layout,
        layout_slide_number=10,
    )
    _add_astauto_logo(summary_slide, prs)

    road_slide = prs.slides.add_slide(_blank_slide_layout(prs))
    _render_road_profile_slide(
        road_slide,
        prs,
        config.slides[9],
        statistics_by_id,
        plots_by_id,
        assets,
        config.footer,
        excel_result,
        slide_number=10,
        slide_count=len(config.slides),
    )

    steering_slide = prs.slides.add_slide(_blank_slide_layout(prs))
    _render_wheel_steering_slide(
        steering_slide,
        prs,
        config.slides[10],
        statistics_by_id,
        plots_by_id,
        assets,
        config.footer,
        excel_result,
        slide_number=11,
        slide_count=len(config.slides),
    )

    for slide_number, slide_def in enumerate(config.slides[11:-1], start=12):
        slide = prs.slides.add_slide(_blank_slide_layout(prs))
        if slide_def.slide_id == 'motor_torque_power':
            if motor_capability is None:
                raise PowerPointReportError('Motor capability slide requires validated source data.')
            _render_motor_capability_slide(slide, prs, motor_capability, assets, config.footer, excel_result,
                                           slide_number=slide_number, slide_count=len(config.slides))
            continue
        _render_additional_plot_pair_slide(
            slide, prs, slide_def, statistics_by_id, plots_by_id, assets, config.footer, excel_result, pair_rects,
            slide_number=slide_number, slide_count=len(config.slides),
            torque_presentation=torque_presentation,
        )

    _move_slide(prs, 9, len(prs.slides) - 1)
    energy_title_updates = _update_energy_kpi_titles(prs, config.slides)
    _add_reusable_content_layout(prs)

    presentation_path = output_dir / config.output_filename
    _write_machine_notes(prs, excel_result, config, torque_presentation)
    if motor_capability is not None:
        for slide, definition in zip(prs.slides, config.slides):
            if definition.slide_id == 'motor_torque_power':
                slide.notes_slide.notes_text_frame.text = json.dumps(motor_capability, indent=2, allow_nan=False)
    try:
        prs.save(presentation_path)
    except Exception as exc:
        raise PowerPointReportError(f"Could not save PowerPoint report '{presentation_path}': {exc}") from exc

    result = PowerPointReportResult(
        presentation_path=presentation_path,
        manifest_path=output_dir / "powerpoint_report_manifest.json",
        summary_path=output_dir / "powerpoint_report_summary.txt",
        plot_assets_dir=assets,
        config_path=config_path,
        config=config,
        statistics_result=statistics_result,
        plotting_result=plotting_result,  # type: ignore[arg-type]
        supplemental_kpis=_rendered_supplemental_kpis(prs, config),
    )
    _write_powerpoint_metadata(result)
    manifest = json.loads(result.manifest_path.read_text(encoding='utf-8'))
    manifest['energy_title_updates'] = energy_title_updates
    manifest['motor_capability'] = motor_status
    result.manifest_path.write_text(json.dumps(manifest, indent=2, allow_nan=False), encoding='utf-8')
    if motor_status and motor_status.get('warning'):
        with result.summary_path.open('a', encoding='utf-8') as summary:
            summary.write('\nWARNING: ' + motor_status['warning'] + '\n')
    if torque_presentation is not None:
        manifest = json.loads(result.manifest_path.read_text(encoding='utf-8'))
        manifest['torque_maps_presentation'] = torque_presentation
        result.manifest_path.write_text(json.dumps(manifest, indent=2, allow_nan=False), encoding='utf-8')
    _write_template_fidelity_summary(result, template_path)
    return result


def _render_template_slide(
    slide: Any,
    slide_number: int,
    slide_count: int,
    slide_def: Any,
    statistics_by_id: Mapping[str, StatisticResult],
    plots_by_id: Mapping[str, Any],
    assets: Path,
    footer: str | None,
    excel_result: ProfileExcelReportResult,
    layout: _TemplateLayoutSpec,
    *,
    layout_slide_number: int | None = None,
) -> None:
    shapes = list(slide.shapes)
    template_slide_number = layout_slide_number or slide_number
    text_slots = layout.text_slots[template_slide_number]
    _set_shape_text(shapes[text_slots.title], slide_def.title)
    if slide_def.subtitle is not None:
        _set_shape_text(shapes[text_slots.subtitle], slide_def.subtitle)
    if text_slots.footer is not None:
        _update_footer_preserve_template(shapes[text_slots.footer], excel_result, footer)
    if text_slots.page_number is not None:
        _update_page_number_preserve_template(shapes[text_slots.page_number], slide_number, slide_count)

    if template_slide_number == 1:
        if text_slots.eyebrow is not None:
            _set_shape_text(shapes[text_slots.eyebrow], "VSM ENGINEERING   \u00b7   FEASIBILITY STUDY")
        for slot_index, body_slot in enumerate(text_slots.body):
            _set_shape_text(shapes[body_slot], _cover_metadata_items(excel_result)[slot_index])
        _add_cover_source_filename(slide, excel_result)
    elif template_slide_number == 2:
        _render_overview_template_body(shapes, excel_result, layout)
    elif template_slide_number == 3 and slide_def.body:
        _set_shape_text(shapes[text_slots.body[0]], slide_def.body[0])
    elif template_slide_number == 7 and slide_def.body and text_slots.body:
        _set_shape_text(shapes[text_slots.body[0]], slide_def.body[0])
    elif template_slide_number == 8 and text_slots.body:
        _set_shape_text(shapes[text_slots.body[0]], "\n".join(slide_def.body))
    elif template_slide_number == 10 and slide_def.body:
        if len(text_slots.body) > 1:
            _set_summary_banner_preserve_runs(shapes[text_slots.body[0]], _summary_banner(excel_result))
            _set_shape_text(shapes[text_slots.body[1]], "\n".join(slide_def.body))
        else:
            _set_shape_text(shapes[text_slots.body[0]], "\n".join(slide_def.body))

    stats = [statistics_by_id[stat_id] for stat_id in slide_def.statistic_ids if stat_id in statistics_by_id]
    extra = {item['metric_id']: item for item in presentation_reporting_rows(excel_result.statistics_result, excel_result.report_metadata)}
    if template_slide_number == 8 and excel_result.profile.metadata.powertrain in {'electric', 'hybrid'}:
        # Keep capacity/rate visible even when Hybrid substitutes inactive-agro plots.
        rate_id = WORK_PER_KM
        stats = [item for item in stats if item.statistic_id not in {'agrochemical_discharge_max', 'agro_capacity_observed_kg', rate_id}]
        stats = [statistics_by_id['agro_capacity_observed_kg'], statistics_by_id[rate_id], *stats]
    if AUTONOMY_ID in extra and slide_def.slide_id in _AUTONOMY_SLIDES:
        stats.append(replace(statistics_by_id[AUTONOMY_ID], display_name='AUTONOMY'))
        _add_autonomy_qualification(slide, excel_result, template_slide_number)
    _replace_kpi_slots(shapes, template_slide_number, stats, layout, display_overrides={key: item['display'] for key, item in extra.items()})
    if template_slide_number == 8 and excel_result.profile.metadata.powertrain in {'electric', 'hybrid'}:
        agro = excel_result.statistics_result.reporting_agro
        note = None
        if agro and 'rate_kg_per_m' in agro.working_window:
            span = agro.working_window['distance_m']
            note = f'First working segment: {span:,.2f} m. + loading / − unloading.'
            if agro.working_window.get('departure_excursion'):
                note += ' ' + DEPARTURE_QUALIFICATION
        elif agro and agro.capacity.value is None:
            note = 'Payload mass unavailable: ' + agro.capacity.reason.replace('negative inferred contents', 'negative calculated mass')
        if note:
            _add_text_box(slide, note, Inches(.6), Inches(3.08), Inches(12.13), Inches(.25), font_size=9, color=_ASTAUTO_MUTED)
    if template_slide_number in {5, 8}:
        slide.notes_slide.notes_text_frame.text = json.dumps({
            'reporting_inputs': asdict(excel_result.report_metadata.reporting_inputs),
            'agro_reporting': excel_result.statistics_result.reporting_agro.to_dict() if excel_result.statistics_result.reporting_agro else None,
        }, indent=2)
    _replace_plot_slots(slide, shapes, template_slide_number, list(slide_def.plot_ids), plots_by_id, assets, layout,
                        allow_unavailable=bool(excel_result.profile.metadata.excel_template) or (
                            template_slide_number == 8 and excel_result.statistics_result.reporting_agro is not None
                            and excel_result.statistics_result.reporting_agro.capacity.value is None))
    if template_slide_number == 7 and _is_inactive_hybrid_slide(excel_result) and not text_slots.body:
        _add_notice(
            slide,
            "RANGE EXTENDER INACTIVE IN THIS SIMULATION\n"
            "ICE/generator channels resolved; no operating activity detected in this simulation.",
        )
    if template_slide_number == 8 and not text_slots.body:
        agro = excel_result.statistics_result.reporting_agro
        warning = agro.working_window['reason'] if agro else None
        if warning:
            _add_text_box(slide, warning, Inches(.6), Inches(6.64), Inches(12.13), Inches(.30),
                          font_size=10, color=_ASTAUTO_MUTED, italic=True)
        elif slide_def.body and (excel_result.profile.metadata.powertrain or '').lower() == 'hybrid':
            _add_text_box(slide, '\n'.join(slide_def.body), Inches(.6), Inches(6.66), Inches(12.13), Inches(.24),
                          font_size=10.5, color=_ASTAUTO_MUTED, italic=True)
    _replace_drive_cycle_terminology(slide)


def _add_autonomy_qualification(slide, result, page):
    autonomy = result.statistics_result.battery_autonomy
    scope = {
        'operating_only': 'Recorded cycle: excluding loading/unloading.',
        'unknown': 'Recorded cycle: loading/unloading exclusion unverified.',
        'includes_loading_unloading': 'Recorded cycle: includes loading/unloading.',
    }[autonomy.inputs.battery_autonomy_cycle_scope]
    basis = 'Autonomy basis: 85% initial SOC'
    if result.profile.metadata.powertrain == 'hybrid':
        basis += ', net battery depletion'
    detail = autonomy.reason or autonomy.warning
    color = RGBColor.from_string('FFFFFF') if page == 3 else _ASTAUTO_NAVY
    top = 1.27 if detail else 1.34
    _add_text_box(slide, f'{scope}    {basis}.', Inches(.6), Inches(top), Inches(12.13),
                  Inches(.21), font_size=11, color=color).name = 'Autonomy cycle qualification'
    if detail:
        _add_text_box(slide, detail, Inches(.6), Inches(1.48), Inches(12.13), Inches(.21),
                      font_size=11, color=color, bold=True).name = 'Autonomy engineering qualification'


def _rendered_supplemental_kpis(prs, config):
    """Count each rendered autonomy value and each additional torque card once."""
    result = {}
    for slide, definition in zip(prs.slides, config.slides):
        metrics = []
        for shape in slide.shapes:
            if shape.name == AUTONOMY_ID:
                metrics.append(AUTONOMY_ID)
            elif shape.name.startswith('Continuous torque ') and shape.name.endswith(' value'):
                key = shape.name.removeprefix('Continuous torque ').removesuffix(' value')
                metrics.append('continuous_torque_' + key)
        if metrics:
            result[definition.slide_id] = tuple(metrics)
    return result


_ENERGY_KPI_TITLES = {'TYRE TOTAL ENERGY', 'AUX ENERGY', 'TOTAL ENERGY'}
_ENERGY_KPI_PREFIX = 'VSM energy KPI: '


def _mark_energy_kpi_title(shape: Any, metric_id: str) -> None:
    if ' '.join(shape.text.split()) in _ENERGY_KPI_TITLES:
        shape.name = _ENERGY_KPI_PREFIX + metric_id


def _update_energy_kpi_titles(prs: Presentation, definitions: Any) -> list[dict]:
    """Change identified card labels only; retain all value XML and card geometry."""
    updates = []
    before_number = 0
    for number, (slide, definition) in enumerate(zip(prs.slides, definitions), 1):
        if definition.slide_id == 'motor_torque_power':
            continue
        before_number += 1
        for shape in slide.shapes:
            if not shape.name.startswith(_ENERGY_KPI_PREFIX):
                continue
            old = ' '.join(shape.text.split())
            if old not in _ENERGY_KPI_TITLES:
                continue
            paragraph = shape.text_frame.paragraphs[0]
            style = deepcopy(paragraph.runs[0]._r.rPr) if paragraph.runs else None
            paragraph.clear()
            for i, text in enumerate((old, 'CONSUMPTION')):
                if i:
                    paragraph.add_line_break()
                run = paragraph.add_run()
                run.text = text
                if style is not None:
                    run._r.insert(0, deepcopy(style))
            for extra in list(shape.text_frame.paragraphs)[1:]:
                extra._p.getparent().remove(extra._p)
            shape.text_frame.word_wrap = True
            shape.text_frame.margin_top = 0
            shape.text_frame.margin_bottom = 0
            shape.text_frame.vertical_anchor = MSO_ANCHOR.TOP
            shape.height = max(shape.height, Inches(.4))
            updates.append(dict(slide_id=definition.slide_id, slide_before=before_number,
                                slide_after=number, metric_id=shape.name.removeprefix(_ENERGY_KPI_PREFIX),
                                before=old, after=old + ' CONSUMPTION'))
    return updates


def _render_motor_capability_slide(slide, prs, data, assets, footer, excel_result, *, slide_number, slide_count):
    from .motor_capability import SLIDE_TITLE
    slide.name = 'VSM motor_torque_power'
    _apply_custom_astauto_background(slide, prs)
    _add_custom_header(slide, SLIDE_TITLE, 'Motor capability reference / design data', assets,
                       icon_slide_number=9, reference_slide=prs.slides[8])
    for text, left in [('MOTOR BRAND:', .6), ('MOTOR TYPE / MODEL:', 6.65)]:
        _add_text_box(slide, text, Inches(left), Inches(1.52), Inches(5.9), Inches(.38),
                      font_size=15, color=_ASTAUTO_TEXT)
    _add_custom_plot_panel(slide, Path(data['image']), _rect((.6, 2.05, 12.13, 4.5)),
                           _rect((.8, 2.10, 11.73, 4.40)))
    if data['warnings']:
        _add_text_box(slide, 'Power validation incomplete; review source checks in slide notes.',
                      Inches(.6), Inches(6.65), Inches(12.13), Inches(.25), font_size=10, color=_ASTAUTO_MUTED)
    _add_custom_footer(slide, prs, excel_result, footer, slide_number, slide_count)
    _add_astauto_logo(slide, prs)


def _render_road_profile_slide(
    slide: Any,
    prs: Presentation,
    slide_def: Any,
    statistics_by_id: Mapping[str, StatisticResult],
    plots_by_id: Mapping[str, Any],
    assets: Path,
    footer: str | None,
    excel_result: ProfileExcelReportResult,
    *,
    slide_number: int,
    slide_count: int,
) -> None:
    _apply_custom_astauto_background(slide, prs)
    _add_custom_header(
        slide,
        slide_def.title,
        slide_def.subtitle or "Road height and road gradient over the drive cycle",
        assets,
        icon_slide_number=10,
        reference_slide=prs.slides[8],
    )
    is_hybrid = (excel_result.profile.metadata.powertrain or "").strip().lower() == "hybrid"
    height_available = "track_height" in excel_result.plotting_result.values_by_semantic_name
    if is_hybrid:
        cards = (
            ("MAX GRADIENT", "road_gradient_max", "%"),
            ("MIN GRADIENT", "road_gradient_min", "%"),
            ("GRADIENT RANGE", "road_gradient_range", "%"),
            ("ROAD HEIGHT", "road_height_max", "m"),
            ("HEIGHT RANGE", "road_height_range", "m"),
            ("DISTANCE", "distance_km_last", "km"),
        )
    else:
        cards = (
            ("MAX GRADIENT", "road_gradient_max", "%"),
            ("MIN GRADIENT", "road_gradient_min", "%"),
            ("MAX HEIGHT", "road_height_max", "m"),
            ("MIN HEIGHT", "road_height_min", "m"),
            ("HEIGHT RANGE", "road_height_range", "m"),
            ("DISTANCE", "distance_km_last", "km"),
        )
    _add_custom_kpi_cards(slide, statistics_by_id, cards)
    image_path = _plot_path_or_none("road_profile", plots_by_id, assets)
    if is_hybrid and not height_available:
        _add_custom_plot_panel(
            slide,
            image_path,
            _rect(_V7_HYBRID_ROAD_PLOT_PANEL_RECT),
            _rect(_V7_HYBRID_ROAD_PLOT_IMAGE_RECT),
        )
        _add_road_height_unavailable_panel(slide, *_rect(_V7_HYBRID_ROAD_HEIGHT_PANEL_RECT))
    else:
        _add_custom_plot_panel(slide, image_path, _rect(_V7_ROAD_PANEL_RECT), _rect(_V7_ROAD_IMAGE_RECT))
    _add_custom_footer(slide, prs, excel_result, footer, slide_number, slide_count)
    _add_astauto_logo(slide, prs)


def _render_wheel_steering_slide(
    slide: Any,
    prs: Presentation,
    slide_def: Any,
    statistics_by_id: Mapping[str, StatisticResult],
    plots_by_id: Mapping[str, Any],
    assets: Path,
    footer: str | None,
    excel_result: ProfileExcelReportResult,
    *,
    slide_number: int,
    slide_count: int,
) -> None:
    _apply_custom_astauto_background(slide, prs)
    _add_custom_header(
        slide,
        slide_def.title,
        slide_def.subtitle or "Front and rear wheel steering behaviour over the drive cycle",
        assets,
        icon_slide_number=11,
        reference_slide=prs.slides[8],
    )
    _add_custom_kpi_cards(
        slide,
        statistics_by_id,
        (
            ("MAX STEER FL", "steer_fl_max", "deg"),
            ("MAX STEER FR", "steer_fr_max", "deg"),
            ("MAX STEER RL", "steer_rl_max", "deg"),
            ("MAX STEER RR", "steer_rr_max", "deg"),
            ("MAX ABS STEER", "steer_abs_max", "deg"),
            ("DISTANCE", "distance_km_last", "km"),
        ),
    )
    image_path = _plot_path_or_none("wheel_steering_angles", plots_by_id, assets)
    _add_custom_plot_panel(slide, image_path, _rect(_V7_STEERING_PANEL_RECT), _rect(_V7_STEERING_IMAGE_RECT))
    if _all_steering_channels_zero(statistics_by_id):
        _add_text_box(
            slide,
            "All steering-angle channels remain at 0.00\u00b0 for this drive cycle.",
            *_rect(_V7_STEERING_ZERO_NOTE_RECT),
            font_size=10.5,
            color=_ASTAUTO_MUTED,
            italic=True,
            font_name="Calibri",
        )
    _add_custom_footer(slide, prs, excel_result, footer, slide_number, slide_count)
    _add_astauto_logo(slide, prs)


def _render_additional_plot_pair_slide(
    slide: Any,
    prs: Presentation,
    slide_def: Any,
    statistics_by_id: Mapping[str, StatisticResult],
    plots_by_id: Mapping[str, Any],
    assets: Path,
    footer: str | None,
    excel_result: ProfileExcelReportResult,
    pair_rects: tuple[tuple[int, int, int, int], ...],
    *,
    slide_number: int,
    slide_count: int,
    caption_element: Any = None,
    reference_slide: Any = None,
    torque_presentation: Any = None,
    plot_gutter: int | None = None,
) -> None:
    reference_slide = reference_slide if reference_slide is not None else prs.slides[8]
    _apply_custom_astauto_background(slide, prs, reference_slide=reference_slide)
    _add_custom_header(
        slide, slide_def.title, slide_def.subtitle or "", assets,
        icon_slide_number=9, reference_slide=reference_slide,
        caption_element=caption_element,
    )
    cards = tuple(card for card in soil_kpi_cards(slide_def.slide_id) if card[1] in slide_def.statistic_ids)
    _add_custom_kpi_cards(slide, statistics_by_id, cards)
    torque_cards = []
    if slide_def.slide_id == 'torque_maps':
        from .continuous_torque_ppt import add_continuous_torque_kpi
        torque_cards = add_continuous_torque_kpi(slide, excel_result.continuous_torque_assessment)
    # Other plot-pair slides retain their approved template positions.
    margin = Inches(.12)
    if plot_gutter is not None and len(pair_rects) == 2:
        # Gutter is measured between card edges, including their image padding.
        # Fit two equal cards inside the existing outer bounds; do not push a
        # plot towards the slide edge or alter the image data/card styling.
        outer_left = pair_rects[0][0] - margin
        outer_right = pair_rects[1][0] + pair_rects[1][2] + margin
        card_width = (outer_right - outer_left - plot_gutter) // 2
        pair_rects = tuple(
            (outer_left + index * (card_width + plot_gutter) + margin,
             rect[1], card_width - 2 * margin, rect[3])
            for index, rect in enumerate(pair_rects)
        )
    definitions = excel_result.profile.plots_by_id()
    unavailable = {p.definition.plot_id: p.reason for p in excel_result.plotting_result.unavailable_plots}
    for index, plot_id in enumerate(slide_def.plot_ids):
        left, reference_top, width, height = pair_rects[index]
        top = reference_top if cards else Inches(2.4)
        path = _plot_path_or_none(plot_id, plots_by_id, assets)
        if slide_def.slide_id == 'torque_maps' and torque_presentation is not None:
            chart = torque_presentation['charts'].get(plot_id, {})
            path = Path(chart['image']) if chart.get('image') else None
            top = reference_top if torque_cards else Inches(2.4)
        _add_custom_plot_panel(
            slide, path,
            (left - margin, top - margin, width + 2 * margin, height + 2 * margin),
            (left, top, width, height),
        )
        if path is None:
            definition = definitions.get(plot_id)
            _add_text_box(slide, definition.title if definition else plot_id,
                          left, top + Inches(.15), width, Inches(.6),
                          font_size=11, color=_ASTAUTO_TEXT, bold=True, align=PP_ALIGN.CENTER)
            _add_text_box(slide, unavailable.get(plot_id, "Plot not selected or source data unavailable."),
                          left + margin, top + height - Inches(.65), width - 2 * margin, Inches(.5),
                          font_size=9, color=_ASTAUTO_MUTED, align=PP_ALIGN.CENTER)
    _add_custom_footer(slide, prs, excel_result, footer, slide_number, slide_count)
    _add_astauto_logo(slide, prs)


def _add_reusable_content_layout(prs: Presentation) -> None:
    """Derive a selectable native layout from the deck's normal content slide.

    python-pptx has no public layout-creation API; isolate the package/XML wiring
    here, retaining the existing master and copying only template-owned shapes.
    """
    reference = prs.slides[8]
    master = reference.slide_layout.slide_master
    element = deepcopy(reference.slide_layout.element)
    element.set("type", "obj")
    element.set("preserve", "1")
    element.cSld.set("name", "Astauto VSM - Additional content")
    for shape in list(element.spTree)[2:]:
        element.spTree.remove(shape)
    if element.cSld.bg is not None:
        element.cSld.remove(element.cSld.bg)
    element.cSld.insert(0, deepcopy(reference._element.cSld.bg))
    package = prs.part.package
    part = SlideLayoutPart(package.next_partname("/ppt/slideLayouts/slideLayout%d.xml"),
                           CT.PML_SLIDE_LAYOUT, package, element)
    part.relate_to(master.part, RT.SLIDE_MASTER)
    # Title/caption are editable placeholders; footer and logo live on the layout.
    selected = [reference.shapes[2], reference.shapes[3]]
    selected.extend(shape for shape in reference.shapes
                    if shape.top > Inches(7) and shape.has_text_frame)
    selected.extend(shape for shape in reference.shapes
                    if shape.shape_type == 13 and abs(shape.top - _ASTAUTO_LOGO_TOP) < 9144)
    for index, shape in enumerate(selected, start=2):
        clone = deepcopy(shape.element)
        clone.xpath(".//p:cNvPr")[0].set("id", str(index))
        for node in clone.iter():
            for attribute, value in list(node.attrib.items()):
                if attribute in {qn("r:embed"), qn("r:link"), qn("r:id")}:
                    rel = reference.part.rels[value]
                    target = rel.target_ref if rel.is_external else rel.target_part
                    node.set(attribute, part.relate_to(target, rel.reltype, rel.is_external))
        if index in (2, 3):
            placeholder = OxmlElement("p:ph")
            placeholder.set("type", "title" if index == 2 else "body")
            placeholder.set("idx", str(index - 2))
            clone.xpath(".//p:nvPr")[0].append(placeholder)
            texts = clone.xpath(".//a:t")
            texts[0].text = "Additional information" if index == 2 else "Add a caption"
            for text in texts[1:]:
                text.text = ""
        elif shape.has_text_frame and re.fullmatch(r"\s*\d+\s*/\s*\d+\s*", shape.text):
            # A native slide-number field avoids copying the report's fixed 9 / 12.
            paragraph = clone.xpath(".//a:p")[0]
            run_properties = deepcopy(clone.xpath(".//a:rPr")[0])
            for child in list(paragraph):
                if child.tag != qn("a:pPr"):
                    paragraph.remove(child)
            field = OxmlElement("a:fld")
            field.set("id", "{EDCB2D53-A9AC-482D-97BB-2DB99F020A63}")
            field.set("type", "slidenum")
            field.append(run_properties)
            text = OxmlElement("a:t")
            text.text = "1"
            field.append(text)
            paragraph.append(field)
        element.spTree.insert_element_before(clone, "p:extLst")
    layout_id = OxmlElement("p:sldLayoutId")
    ids = master.element.get_or_add_sldLayoutIdLst()
    layout_id.set("id", str(max(int(item.get("id")) for item in ids) + 1))
    layout_id.set(qn("r:id"), master.part.relate_to(part, RT.SLIDE_LAYOUT))
    ids.append(layout_id)


def _apply_custom_astauto_background(slide: Any, _prs: Presentation, *, reference_slide: Any = None) -> None:
    reference_slide = reference_slide if reference_slide is not None else _prs.slides[8]
    source_background = reference_slide._element.cSld.bg
    slide._element.cSld.insert(0, deepcopy(source_background))


def _rect(values: tuple[float, float, float, float]) -> tuple[int, int, int, int]:
    left, top, width, height = values
    return Inches(left), Inches(top), Inches(width), Inches(height)


def _add_custom_header(
    slide: Any,
    title: str,
    subtitle: str,
    assets: Path,
    *,
    icon_slide_number: int,
    reference_slide: Any,
    caption_element: Any = None,
) -> None:
    icon = slide.shapes.add_shape(MSO_SHAPE.OVAL, *_rect(_V7_HEADER_ICON_RECT))
    icon.fill.solid()
    icon.fill.fore_color.rgb = _ASTAUTO_BLUE
    icon.line.fill.background()
    icon_path = _reference_header_icon_path(icon_slide_number, assets)
    if icon_path is not None:
        slide.shapes.add_picture(str(icon_path), *_rect(_V7_HEADER_ICON_IMAGE_RECT))
    _add_text_box(
        slide,
        title,
        *_rect(_V7_TITLE_RECT),
        font_size=25,
        color=_ASTAUTO_TEXT,
        bold=True,
        font_name=_PPT_THEME.title_font,
    )
    # Copy the normal caption's full shape XML to preserve typography and geometry.
    caption = deepcopy(caption_element if caption_element is not None else reference_slide.shapes[3].element)
    caption.xpath(".//p:cNvPr")[0].set("id", str(slide.shapes._next_shape_id))
    slide.shapes._spTree.insert_element_before(caption, "p:extLst")
    _set_shape_text(slide.shapes[-1], subtitle)


def _add_custom_kpi_cards(
    slide: Any,
    statistics_by_id: Mapping[str, StatisticResult],
    cards: tuple[tuple[str, str, str], ...],
    *,
    card_width: float = _V7_KPI_CARD_WIDTH,
    card_left: float = _V7_KPI_CARD_LEFT,
    display_values: Mapping[str, str] | None = None,
) -> list[tuple[Any, Any, Any, Any]]:
    """Draw the established cards, optionally spanning a different column count."""
    created = []
    extra_width = card_width - _V7_KPI_CARD_WIDTH
    for index, (label, metric_id, unit) in enumerate(cards):
        left = Inches(
            card_left + index * (card_width + _V7_KPI_CARD_GAP)
        )
        top = Inches(_V7_KPI_CARD_TOP)
        width = Inches(card_width)
        height = Inches(_V7_KPI_CARD_HEIGHT)
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor.from_string("FFFFFF")
        card.line.color.rgb = _ASTAUTO_CARD_BORDER
        card.line.width = Pt(1)

        accent_color = _custom_kpi_accent_color(index)
        dot_left, dot_top, dot_width, dot_height = _V7_KPI_DOT_OFFSET
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            left + Inches(dot_left),
            top + Inches(dot_top),
            Inches(dot_width),
            Inches(dot_height),
        )
        dot.fill.solid()
        dot.fill.fore_color.rgb = accent_color
        dot.line.fill.background()

        label_left, label_top, label_width, label_height = _V7_KPI_LABEL_OFFSET
        label_shape = _add_text_box(
            slide,
            label,
            left + Inches(label_left),
            top + Inches(label_top),
            Inches(label_width + extra_width),
            Inches(label_height),
            font_size=8.5,
            color=_ASTAUTO_MUTED,
            bold=True,
            font_name="Calibri",
        )
        _mark_energy_kpi_title(label_shape, metric_id)
        value_left, value_top, value_width, value_height = _V7_KPI_VALUE_OFFSET
        value_width += extra_width
        if unit == "kWh/km":
            value_left, value_width = .08, card_width - .16
        value_shape = _add_text_box(
            slide,
            display_values[metric_id] if display_values is not None else _format_custom_metric_value(statistics_by_id.get(metric_id), unit),
            left + Inches(value_left),
            top + Inches(value_top),
            Inches(value_width),
            Inches(value_height),
            font_size=19,
            color=accent_color,
            bold=True,
            font_name="Calibri",
            align=PP_ALIGN.CENTER if unit == "kWh/km" else PP_ALIGN.LEFT,
        )
        if unit == "kWh/km":
            value_shape.text_frame.word_wrap = False
            value_shape.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        created.append((card, dot, label_shape, value_shape))
    return created


def _custom_kpi_accent_color(index: int) -> RGBColor:
    if index == 5:
        return _ASTAUTO_TEXT
    return _ASTAUTO_BLUE if index % 2 == 0 else _ASTAUTO_ORANGE


def _add_custom_plot_panel(
    slide: Any,
    image_path: Path | None,
    panel_rect: tuple[int, int, int, int],
    image_rect: tuple[int, int, int, int],
) -> None:
    left, top, width, height = panel_rect
    panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    _style_plot_background_card(panel)
    if image_path is None:
        _add_unavailable_plot_text(slide, left, top, width, height)
        return
    image_left, image_top, image_width, image_height = image_rect
    slide.shapes.add_picture(
        str(image_path), image_left, image_top, width=image_width, height=image_height
    )


def _style_plot_background_card(panel: Any) -> None:
    """Use the approved template plot-card geometry and explicit subtle shadow.

    Only chart/image containers use this helper; KPI card styling is separate.
    Remove theme references so their effects cannot override the explicit style.
    """
    panel.adjustments[0] = 0.01617
    panel.fill.solid()
    panel.fill.fore_color.rgb = RGBColor.from_string("FFFFFF")
    panel.line.fill.background()
    for style in panel.element.findall(qn('p:style')):
        panel.element.remove(style)
    properties = panel.element.spPr
    for tag in ('a:effectLst', 'a:effectDag'):
        for effect in properties.findall(qn(tag)):
            properties.remove(effect)
    effects = OxmlElement('a:effectLst')
    shadow = OxmlElement('a:outerShdw')
    for name, value in {'blurRad': '152400', 'dist': '50800', 'dir': '5400000',
                        'sx': '100000', 'sy': '100000', 'kx': '0', 'ky': '0',
                        'algn': 'bl', 'rotWithShape': '0'}.items():
        shadow.set(name, value)
    colour = OxmlElement('a:srgbClr')
    colour.set('val', '0A1524')
    alpha = OxmlElement('a:alpha')
    alpha.set('val', '13000')
    colour.append(alpha)
    shadow.append(colour)
    effects.append(shadow)
    properties.append(effects)


def _add_road_height_unavailable_panel(slide: Any, left: int, top: int, width: int, height: int) -> None:
    panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    panel.fill.solid()
    panel.fill.fore_color.rgb = _ASTAUTO_PANEL_FILL
    panel.line.color.rgb = _ASTAUTO_CARD_BORDER
    panel.line.width = Pt(0.8)
    _add_text_box(
        slide,
        "ROAD HEIGHT NOT AVAILABLE",
        left + Inches(0.42),
        top + Inches(1.13),
        width - Inches(0.84),
        Inches(0.33),
        font_size=15,
        color=_ASTAUTO_NAVY,
        bold=True,
        align=PP_ALIGN.CENTER,
    )
    _add_text_box(
        slide,
        "The active Hybrid source profile does not expose a Road Height channel.",
        left + Inches(0.58),
        top + Inches(1.57),
        width - Inches(1.16),
        Inches(0.44),
        font_size=10.2,
        color=_ASTAUTO_MUTED,
        align=PP_ALIGN.CENTER,
    )
    rule = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        left + Inches(1.85),
        top + Inches(2.2),
        Inches(2.2),
        Inches(0.04),
    )
    rule.fill.solid()
    rule.fill.fore_color.rgb = _ASTAUTO_ORANGE
    rule.line.fill.background()


def _add_unavailable_plot_text(slide: Any, left: int, top: int, width: int, height: int) -> None:
    _add_text_box(
        slide,
        "PLOT DATA NOT AVAILABLE",
        left + Inches(0.3),
        top + (height // 2) - Inches(0.24),
        width - Inches(0.6),
        Inches(0.36),
        font_size=13,
        color=_ASTAUTO_MUTED,
        bold=True,
        align=PP_ALIGN.CENTER,
    )


def _reference_header_icon_path(slide_number: int, assets: Path) -> Path | None:
    deck_path = _resolve_v7_reference_deck_path()
    if deck_path is None:
        return None
    try:
        reference = Presentation(deck_path)
        slide = reference.slides[slide_number - 1]
    except (IndexError, OSError, ValueError):
        return None
    for shape in slide.shapes:
        if shape.shape_type != 13:
            continue
        image = shape.image
        if image.size != (256, 256):
            continue
        assets.mkdir(parents=True, exist_ok=True)
        icon_path = assets / f"v7_slide_{slide_number}_header_icon.{image.ext}"
        if not icon_path.exists() or icon_path.read_bytes() != image.blob:
            icon_path.write_bytes(image.blob)
        return icon_path
    return None


def _resolve_v7_reference_deck_path() -> Path | None:
    candidates = []
    if _V7_REFERENCE_DECK_PATH.is_absolute():
        candidates.append(_V7_REFERENCE_DECK_PATH)
    else:
        project_root = Path(__file__).resolve().parents[2]
        candidates.append(project_root / _V7_REFERENCE_DECK_PATH)
        candidates.append(Path.cwd() / _V7_REFERENCE_DECK_PATH)
    for candidate in candidates:
        if candidate.exists() and candidate.is_file():
            return candidate.resolve()
    return None


def _add_custom_footer(
    slide: Any,
    _prs: Presentation,
    result: ProfileExcelReportResult,
    footer: str | None,
    slide_number: int,
    slide_count: int,
) -> None:
    text = _canonical_footer_text()
    page_text = f"{slide_number}  /  {slide_count}"
    _add_text_box(
        slide,
        text,
        *_rect(_V7_FOOTER_RECT),
        font_size=8.5,
        color=_ASTAUTO_TEXT,
        bold=True,
        font_name="Calibri",
    )
    _add_text_box(
        slide,
        page_text,
        *_rect(_V7_PAGE_RECT),
        font_size=8.5,
        color=_ASTAUTO_MUTED,
        align=PP_ALIGN.RIGHT,
        font_name="Calibri",
    )


def _add_text_box(
    slide: Any,
    text: str,
    left: int,
    top: int,
    width: int,
    height: int,
    *,
    font_size: float,
    color: RGBColor,
    bold: bool = False,
    italic: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    font_name: str = _PPT_THEME.body_font,
) -> Any:
    shape = slide.shapes.add_textbox(left, top, width, height)
    text_frame = shape.text_frame
    text_frame.clear()
    text_frame.margin_left = Inches(0)
    text_frame.margin_right = Inches(0)
    text_frame.margin_top = Inches(0)
    text_frame.margin_bottom = Inches(0)
    text_frame.word_wrap = True
    text_frame.vertical_anchor = MSO_ANCHOR.TOP
    paragraph = text_frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    font = run.font
    font.name = font_name
    font.size = Pt(font_size)
    font.bold = bold
    font.italic = italic
    font.color.rgb = color
    return shape


def _format_custom_metric_value(stat: StatisticResult | None, unit: str) -> str:
    if stat is None or not math.isfinite(stat.value):
        return "N/A"
    value = stat.value
    normalized_unit = _display_unit(unit) or unit
    if normalized_unit == "deg":
        return f"{value:.2f}\u00b0"
    if normalized_unit == "rpm":
        return f"{value:,.0f} rpm"
    if abs(value) >= 1000:
        value_text = f"{value:,.1f}"
    else:
        value_text = f"{value:.2f}"
    return f"{value_text} {normalized_unit}" if normalized_unit else value_text


def _plot_path_or_none(plot_id: str, plots_by_id: Mapping[str, Any], assets: Path) -> Path | None:
    rendered = plots_by_id.get(plot_id)
    if rendered is None:
        return None
    image_path = _profile_plot_path(rendered, assets)
    return image_path if image_path.exists() else None


def _all_steering_channels_zero(statistics_by_id: Mapping[str, StatisticResult]) -> bool:
    corner_stats = [
        statistics_by_id.get("steer_fl_max"),
        statistics_by_id.get("steer_fr_max"),
        statistics_by_id.get("steer_rl_max"),
        statistics_by_id.get("steer_rr_max"),
    ]
    if not all(item is not None and math.isfinite(item.value) for item in corner_stats):
        return False
    return all(abs(item.value) <= 1e-9 for item in corner_stats if item is not None)


def _move_slide(prs: Presentation, old_index: int, new_index: int) -> None:
    slide_id_list = prs.slides._sldIdLst
    slide_id = list(slide_id_list)[old_index]
    slide_id_list.remove(slide_id)
    slide_id_list.insert(new_index, slide_id)


def _blank_slide_layout(prs: Presentation) -> Any:
    return prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]


def _resolve_visual_template() -> Path:
    candidate = Path(_PPT_THEME.template).expanduser()
    if candidate.is_absolute():
        path = candidate
    else:
        project_root = Path(__file__).resolve().parents[2]
        path = project_root / candidate
        if not path.exists():
            path = Path.cwd() / candidate
    if not path.exists() or not path.is_file():
        raise PowerPointReportError(f"Profile PowerPoint template is missing: {path}")
    return path.resolve()


def _cover_metadata_items(result: ProfileExcelReportResult) -> tuple[str, str, str, str, str]:
    return machine_metadata_pills(result.report_metadata)


def _write_machine_notes(prs, result, config, torque_presentation=None):
    """Replace template notes on every page with this run's provenance."""
    metrics = {s.statistic_id: s.to_dict() for s in _profile_statistics_as_powerpoint_statistics(result).statistics}
    for slide, definition in zip(prs.slides, config.slides):
        displayed = list(definition.statistic_ids)
        if AUTONOMY_ID in metrics and definition.slide_id in _AUTONOMY_SLIDES:
            displayed.append(AUTONOMY_ID)
        slide.notes_slide.notes_text_frame.text = json.dumps({
            'machine_name': result.report_metadata.machine_name,
            'powertrain': result.report_metadata.powertrain_name,
            'source_filename': result.report_metadata.source_filename,
            'source_sha256': result.dataset.quality.source_sha256,
            'profile_id': result.profile.profile_id,
            'configuration_detection': result.report_metadata.configuration_detection,
            'machine_specifications': result.report_metadata.machine_specifications,
            'metadata_warnings': result.report_metadata.warnings,
            'diagnostic_records': diagnostic_records(result.statistics_result.diagnostics),
            'reporting_inputs': asdict(result.report_metadata.reporting_inputs),
            'agro_reporting': result.statistics_result.reporting_agro.to_dict() if result.statistics_result.reporting_agro else None,
            'statistics': {key: metrics[key] for key in displayed if key in metrics},
            'plots': list(definition.plot_ids),
            **({'continuous_torque': result.continuous_torque_assessment.summary()} if definition.slide_id == 'torque_maps' and result.continuous_torque_assessment is not None else {}),
            **({'torque_maps_presentation': torque_presentation} if definition.slide_id == 'torque_maps' and torque_presentation is not None else {}),
        }, indent=2, allow_nan=False)


def _add_cover_source_filename(slide: Any, result: ProfileExcelReportResult) -> None:
    """Show exact input metadata in the space above the cover's KPI grid."""
    # Keep the title, cards and branding intact. Make room for multiple readable
    # lines by moving the small metadata pills into the gap above the cards.
    shapes = list(slide.shapes)
    shapes[4].top, shapes[4].height = Inches(2.11), Inches(.25)
    for shape in shapes[5:15]:
        shape.top = Inches(3.35)
    box = slide.shapes.add_textbox(Inches(.62), Inches(2.40), Inches(12.08), Inches(.90))
    box.name = "VSM source filename"
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    paragraph = frame.paragraphs[0]
    paragraph._p.get_or_add_pPr().set("latinLnBrk", "1")
    paragraph.space_before = paragraph.space_after = Pt(0)
    paragraph.line_spacing = 1.0
    paragraph.font.name = "Calibri"
    paragraph.font.size = Pt(13)
    paragraph.font.color.rgb = RGBColor.from_string("B7C7E4")
    paragraph.text = "Source: " + result.report_metadata.source_filename


def _source_label(result: ProfileExcelReportResult) -> str:
    filename = result.report_metadata.source_filename
    safe_machine_prefix = result.report_metadata.safe_output_stem.split("_", 1)[0].lower()
    if filename.lower().startswith(safe_machine_prefix):
        return f"{result.report_metadata.machine_name} raw VSM CSV"
    if len(filename) > 34:
        return "Profile source dataset"
    return filename


def _summary_banner(result: ProfileExcelReportResult) -> str:
    values = _statistic_values(result)
    distance = _formatted_value(values, "distance_km_last", "km")
    soc = _formatted_value(values, "battery_soc_last", "%")
    powertrain = (result.profile.metadata.powertrain or "").lower()
    if powertrain == "hybrid":
        third = f"fuel {_formatted_value(values, 'engine_fuel_consumption_last', 'kg')}"
    else:
        third = f"consumption {_formatted_value(values, 'battery_energy_consumption_wh_per_km', 'Wh/km')}"
    return f"{distance}  covered   \u00b7   SOC  {soc}   \u00b7   {third.replace(' ', '  ', 1)}"


def _set_overview_card_body(shape: Any, text: str) -> None:
    """Retain the shared template's bullet/body runs for every statement."""
    lines = text.split("\n")
    paragraphs = list(shape.text_frame.paragraphs)
    for _ in range(len(lines) - len(paragraphs)):
        shape.text_frame._txBody.append(deepcopy(paragraphs[0]._p))
    for paragraph in paragraphs[len(lines):]:
        paragraph._p.getparent().remove(paragraph._p)
    _set_shape_text(shape, "\n".join(
        line if line.startswith("\u25b8  ") else f"\u25b8  {line}" for line in lines
    ))


def _render_overview_template_body(
    shapes: list[Any],
    result: ProfileExcelReportResult,
    layout: _TemplateLayoutSpec,
) -> None:
    values = _statistic_values(result)
    powertrain = (result.profile.metadata.powertrain or "profile").lower()
    initial_soc = _formatted_value(values, "battery_soc_first", "%")
    final_soc = _formatted_value(values, "battery_soc_last", "%")

    mission_title_slot, mission_body_slot = 17, 18
    context_title_slot, context_body_slot = 22, 23

    for index, text in zip((5, 7, 9, 11, 13), _cover_metadata_items(result)):
        _set_shape_text(shapes[index], text)

    _set_shape_text(shapes[mission_title_slot], 'Machine Specifications')
    _set_overview_card_body(shapes[mission_body_slot], '\n'.join(machine_overview_lines(result.report_metadata)))
    right_title = "Hybrid System Context" if powertrain == "hybrid" else "Computation Context"
    _set_shape_text(shapes[context_title_slot], right_title)
    if powertrain == "electric":
        inactive_count = sum(1 for item in result.resolution.resolved.values() if item.is_all_zero)
        body = (
            f"\u25b8  Calculated MATH channels: {result.math_count:,}.",
            f"\u25b8  Calculated statistics: {result.statistic_count:,}  \u00b7  KPIs: {result.kpi_count:,}.",
            f"\u25b8  Rendered profile plots: {result.plot_count:,}.",
            f"\u25b8  Inactive / all-zero resolved channels: {inactive_count:,}.",
        )
    elif powertrain == "hybrid":
        body = (
            f"Battery SOC: {initial_soc} to {final_soc}",
            f"Fuel consumption: {_formatted_value(values, 'engine_fuel_consumption_last', 'kg')}",
            f"Maximum generator power: {_formatted_value(values, 'generator_power_1_max', 'kW')}",
            "Range-extender activity is reported directly from resolved simulation channels.",
            "Inactive channels remain visible as zero deterministic outputs.",
        )
    else:
        body = (
            f"Battery SOC: {initial_soc} to {final_soc}",
            f"Battery capacity used: {_formatted_value(values, 'battery_capacity_used', 'kWh')}",
            f"Energy consumption: {_formatted_value(values, 'battery_energy_consumption_wh_per_km', 'Wh/km')}",
            f"Estimated range @ 85% battery: {_formatted_value(values, 'range_85_battery_km', 'km')}",
            "Electrical system outputs are sourced from profile KPIs and rendered plots.",
        )
    _set_overview_card_body(shapes[context_body_slot], '\n'.join((*body, *visible_diagnostics(result.report_metadata.warnings))))


def _replace_kpi_slots(
    shapes: list[Any],
    slide_number: int,
    statistics: list[StatisticResult],
    layout: _TemplateLayoutSpec,
    display_overrides: Mapping[str, str] | None = None,
) -> None:
    slots = list(layout.kpi_slots.get(slide_number, ()))
    # A content variant can request more KPIs (e.g. the five-KPI inactive-agro view).
    # Clone the shared card, never silently drop metrics or borrow nearby text shapes.
    expanded = len(statistics) > len(slots)
    while slots and len(slots) < len(statistics):
        group = _kpi_card_group(shapes, slots[-1])
        collection = group[0]._parent
        start = len(shapes)
        for source in group:
            clone = deepcopy(source.element)
            clone.xpath(".//p:cNvPr")[0].set("id", str(collection._next_shape_id))
            collection._spTree.insert_element_before(clone, "p:extLst")
            shapes.append(collection[-1])
        slots.append(_TemplateKpiSlot(start + 2, start + 3))
    _fit_kpi_slot_groups(shapes, tuple(slots), len(statistics), force=expanded)
    if statistics and getattr(statistics[-1], 'statistic_id', None) == AUTONOMY_ID:
        _layout_autonomy_cards([_kpi_card_group(shapes, slot) for slot in slots[:len(statistics)]], slide_number)
    for index, slot in enumerate(slots):
        if index >= len(statistics):
            continue
        _set_shape_text(shapes[slot.label], _statistic_label(statistics[index]))
        _mark_energy_kpi_title(shapes[slot.label], getattr(statistics[index], 'statistic_id', _statistic_label(statistics[index])))
        display = _format_statistic_value(statistics[index])
        if display_overrides:
            display = display_overrides.get(getattr(statistics[index], 'statistic_id', ''), display)
        _set_value_text_preserve_runs(shapes[slot.value], display)
        if (getattr(statistics[index], 'statistic_id', None) == WORK_PER_KM and shapes[slot.value].width < Inches(2)
                and len(display.split()[0]) >= 8):
            # Leave room for the unit on six-card slides with a signed four-digit rate.
            for run in shapes[slot.value].text_frame.paragraphs[0].runs:
                limit = Pt(10 if 'kg/km' in run.text else 20)
                if run.font.size and run.font.size > limit:
                    run.font.size = limit
        if getattr(statistics[index], 'statistic_id', None) == AUTONOMY_ID:
            shapes[slot.value].name = AUTONOMY_ID
        if len(display) > 22:
            for paragraph in shapes[slot.value].text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(14)


def _layout_autonomy_cards(groups, page):
    """Reflow the template's native card, dot, label and value inside its KPI area."""
    executive = page == 3
    compact = not executive and len(groups) > 6
    columns = min(3, len(groups)) if executive else math.ceil(len(groups) / 2) if compact else len(groups)
    rows = math.ceil(len(groups) / columns)
    gap = Inches(.16)
    row_gap = Inches(.14 if executive else .06)
    top = Inches(1.85 if executive else 1.72)
    height = (Inches(4.16 if executive else 1.30) - (rows - 1) * row_gap) // rows
    width = (Inches(12.13) - (columns - 1) * gap) // columns
    for index, (card, dot, label, value) in enumerate(groups):
        x = Inches(.6) + (index % columns) * (width + gap)
        y = top + (index // columns) * (height + row_gap)
        card.left, card.top, card.width, card.height = x, y, width, height
        dot.left, dot.top = x + Inches(.12 if compact else .18), y + Inches(.12 if compact else .17)
        label.left, label.top = dot.left + Inches(.18), y + Inches(.07)
        label.text_frame.margin_left = label.text_frame.margin_right = 0
        label.text_frame.margin_top = label.text_frame.margin_bottom = 0
        label.height = Inches(.48)
        value.text_frame.word_wrap = False
        value.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        if compact:
            # Two short rows above the original charts. Labels and values sit side by side.
            value.width = int(width * .44)
            value.left = x + width - value.width - Inches(.10)
            label.width = value.left - label.left - Inches(.05)
            value.top, value.height = y + Inches(.07), height - Inches(.14)
            value.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            value.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
            for i, run in enumerate(value.text_frame.paragraphs[0].runs):
                run.font.size = Pt(18 if i == 0 else 10)
        else:
            label.width = x + width - Inches(.10) - label.left
            value.left, value.width = x + Inches(.20), width - Inches(.30)
            value.height = Inches(.60)
            value.top = y + height - value.height - Inches(.10)
        if index == len(groups) - 1 and not executive:
            dot.fill.fore_color.rgb = _ASTAUTO_ORANGE
            value.text_frame.paragraphs[0].runs[0].font.color.rgb = _ASTAUTO_ORANGE


def _fit_kpi_slot_groups(shapes: list[Any], slots: tuple[_TemplateKpiSlot, ...], statistic_count: int, *, force: bool = False) -> None:
    if not slots or (statistic_count >= len(slots) and not force):
        return
    groups = [_kpi_card_group(shapes, slot) for slot in slots]
    used_count = min(max(0, statistic_count), len(slots))
    rows = sorted({group[0].top for group in groups})
    columns = math.ceil(used_count / len(rows)) if used_count else 1
    left = min(group[0].left for group in groups)
    right = max(group[0].left + group[0].width for group in groups)
    gap = Inches(.16)
    width = int((right - left - gap * (columns - 1)) / columns)
    for index, (slot, group) in enumerate(zip(slots, groups)):
        if index >= used_count:
            for shape in group:
                shape.element.getparent().remove(shape.element)
            continue
        card = group[0]
        dx = left + (index % columns) * (width + gap) - card.left
        dy = rows[index // columns] - card.top
        width_delta = width - card.width
        for shape in group:
            shape.left += dx
            shape.top += dy
        card.width = width
        shapes[slot.label].width += width_delta
        shapes[slot.value].width += width_delta


def _kpi_card_group(shapes: list[Any], slot: _TemplateKpiSlot) -> tuple[Any, ...]:
    # The shared Electric card consists of background, accent dot, label and value.
    return tuple(shapes[slot.label - 2:slot.value + 1])


def _add_astauto_logo(slide: Any, prs: Presentation) -> None:
    logo_path = _resolve_astauto_logo_path()
    if logo_path is None:
        return
    left = prs.slide_width - _ASTAUTO_LOGO_RIGHT_MARGIN - _ASTAUTO_LOGO_WIDTH
    pictures = [shape for shape in slide.shapes if shape.shape_type == 13
                and abs(shape.left - left) < 9144 and abs(shape.top - _ASTAUTO_LOGO_TOP) < 9144]
    canonical = logo_path.read_bytes()
    if len(pictures) == 1 and pictures[0].image.blob == canonical and pictures[0].width == _ASTAUTO_LOGO_WIDTH:
        return
    for picture in pictures:
        picture.element.getparent().remove(picture.element)
    slide.shapes.add_picture(str(logo_path), left, _ASTAUTO_LOGO_TOP, width=_ASTAUTO_LOGO_WIDTH)


def _resolve_astauto_logo_path() -> Path | None:
    candidates = []
    if _ASTAUTO_LOGO_PATH.is_absolute():
        candidates.append(_ASTAUTO_LOGO_PATH)
    else:
        project_root = Path(__file__).resolve().parents[2]
        candidates.append(project_root / _ASTAUTO_LOGO_PATH)
        candidates.append(Path.cwd() / _ASTAUTO_LOGO_PATH)
    for candidate in candidates:
        if candidate.exists() and candidate.is_file():
            return candidate.resolve()
    return None


def _replace_plot_slots(
    slide: Any,
    shapes: list[Any],
    slide_number: int,
    plot_ids: list[str],
    plots_by_id: Mapping[str, Any],
    assets: Path,
    layout: _TemplateLayoutSpec,
    *,
    allow_unavailable: bool = False,
) -> None:
    for index, slot in enumerate(layout.plot_slots.get(slide_number, ())):
        if index >= len(plot_ids) and not allow_unavailable:
            continue
        plot_id = plot_ids[index] if index < len(plot_ids) else "unselected"
        rendered = plots_by_id.get(plot_id)
        if rendered is None:
            if allow_unavailable:
                picture = shapes[slot.picture]
                left, top, width, height = picture.left, picture.top, picture.width, picture.height
                picture._element.getparent().remove(picture._element)
                _add_unavailable_plot_text(slide, left, top, width, height)
                continue
            raise PowerPointReportError(f"Configured PowerPoint plot ID was not rendered: {plot_id}")
        image_path = _profile_plot_path(rendered, assets)
        if not image_path.exists():
            raise PowerPointReportError(f"Plot asset for '{plot_id}' does not exist: {image_path}")
        picture = shapes[slot.picture]
        if picture.shape_type != 13 or picture.top < Inches(1.4):
            raise PowerPointReportError("Plot slot must reference a content picture, never a header/logo asset")
        _replace_picture(slide, picture, image_path)


def _replace_picture(slide: Any, picture_shape: Any, image_path: Path) -> None:
    left, top, width, height = picture_shape.left, picture_shape.top, picture_shape.width, picture_shape.height
    element = picture_shape._element
    element.getparent().remove(element)
    slide.shapes.add_picture(str(image_path), left, top, width=width, height=height)


def _profile_plot_path(rendered: Any, assets: Path) -> Path:
    output_file = getattr(rendered, "output_file", None) or getattr(rendered, "png_file", None)
    if output_file is None:
        raise PowerPointReportError(f"Rendered plot does not expose an output file: {rendered!r}")
    candidate = Path(output_file)
    return candidate if candidate.is_absolute() else assets / candidate.name


def _set_shape_text(shape: Any, text: str) -> None:
    if not getattr(shape, "has_text_frame", False):
        return
    if _text_equivalent(shape.text, str(text)):
        return
    if _replace_paragraph_text_preserve_runs(shape, str(text)):
        return
    tf = shape.text_frame
    paragraphs = list(tf.paragraphs)
    paragraph = paragraphs[0]
    for extra in paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    runs = list(paragraph.runs)
    if runs:
        run = runs[0]
        for extra in runs[1:]:
            extra._r.getparent().remove(extra._r)
    else:
        run = paragraph.add_run()
    run.text = str(text)


def _text_equivalent(left: str, right: str) -> bool:
    return left.replace("\x0b", "\n") == right.replace("\x0b", "\n")


def _replace_paragraph_text_preserve_runs(shape: Any, text: str) -> bool:
    paragraphs = list(shape.text_frame.paragraphs)
    lines = text.replace("\x0b", "\n").split("\n")
    if len(lines) != len(paragraphs):
        return False
    for paragraph, line in zip(paragraphs, lines):
        runs = list(paragraph.runs)
        if not runs:
            return False
        if len(runs) >= 2 and line.startswith(runs[0].text):
            runs[1].text = line[len(runs[0].text):]
            for extra in runs[2:]:
                extra.text = ""
        elif len(runs) == 1:
            runs[0].text = line
        else:
            return False
    return True


def _set_value_text_preserve_runs(shape: Any, text: str) -> None:
    if not getattr(shape, "has_text_frame", False):
        return
    if _text_equivalent(shape.text, text):
        return
    paragraphs = list(shape.text_frame.paragraphs)
    if len(paragraphs) == 1:
        runs = list(paragraphs[0].runs)
        if len(runs) >= 2:
            value, unit = _split_value_unit(text)
            runs[0].text = value
            runs[1].text = f" {unit}" if unit else ""
            for extra in runs[2:]:
                extra.text = ""
            return
    _set_shape_text(shape, text)


def _replace_drive_cycle_terminology(slide: Any) -> None:
    replacements = {
        "MISSION TIME": "DRIVE CYCLE TIME",
        "Mission Structure": "Drive Cycle Structure",
        "Mission duration": "Drive cycle duration",
        "Mission distance": "Drive cycle distance",
        "Mission time": "Drive cycle time",
        "Mission": "Drive Cycle",
        "mission": "drive cycle",
    }
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        text = shape.text
        updated = text
        for source, target in replacements.items():
            updated = updated.replace(source, target)
        if updated != text:
            _set_shape_text(shape, updated)


def _set_summary_banner_preserve_runs(shape: Any, text: str) -> None:
    if not getattr(shape, "has_text_frame", False):
        return
    if _text_equivalent(shape.text, text):
        return
    first_separator = "  covered   \u00b7   SOC  "
    second_separator = "   \u00b7   fuel  " if "   \u00b7   fuel  " in text else "   \u00b7   consumption  "
    if first_separator in text and second_separator in text:
        distance, remainder = text.split(first_separator, 1)
        soc, consumption = remainder.split(second_separator, 1)
        runs = list(shape.text_frame.paragraphs[0].runs)
        if len(runs) >= 5:
            for run, replacement in zip(
                runs,
                (distance, first_separator, soc, second_separator, consumption),
            ):
                run.text = replacement
            for extra in runs[5:]:
                extra.text = ""
            return
    _set_shape_text(shape, text)


def _split_value_unit(text: str) -> tuple[str, str]:
    stripped = text.strip()
    if " " not in stripped:
        return stripped, ""
    value, unit = stripped.rsplit(" ", 1)
    return value, unit


def _canonical_footer_text() -> str:
    return f"VSM ENGINEERING   \u00b7   POST-PROCESSING TOOL  v{__version__}"


def _update_footer_preserve_template(shape: Any, result: ProfileExcelReportResult, footer: str | None) -> None:
    if getattr(shape, "has_text_frame", False):
        _set_shape_text(shape, _canonical_footer_text())


def _update_page_number_preserve_template(shape: Any, slide_number: int, slide_count: int) -> None:
    if not getattr(shape, "has_text_frame", False):
        return
    text = shape.text
    match = re.search(r"(\d+)(\s*/\s*)(\d+)", text)
    target = f"{slide_number}{match.group(2)}{slide_count}" if match else f"{slide_number} / {slide_count}"
    _set_shape_text(shape, target)


def _capture_text_style(shape: Any) -> dict[str, Any]:
    tf = shape.text_frame
    paragraph = tf.paragraphs[0]
    font = paragraph.runs[0].font if paragraph.runs else paragraph.font
    return {
        "margin_left": tf.margin_left,
        "margin_right": tf.margin_right,
        "margin_top": tf.margin_top,
        "margin_bottom": tf.margin_bottom,
        "vertical_anchor": tf.vertical_anchor,
        "alignment": paragraph.alignment,
        "font_name": font.name,
        "font_size": font.size,
        "font_bold": font.bold,
        "font_italic": font.italic,
        "font_color": _font_color(font),
    }


def _apply_text_frame_style(tf: Any, style: Mapping[str, Any]) -> None:
    tf.margin_left = style["margin_left"]
    tf.margin_right = style["margin_right"]
    tf.margin_top = style["margin_top"]
    tf.margin_bottom = style["margin_bottom"]
    tf.vertical_anchor = style["vertical_anchor"]


def _apply_paragraph_style(paragraph: Any, style: Mapping[str, Any]) -> None:
    for run in paragraph.runs:
        _apply_font_style(run.font, style)


def _apply_font_style(font: Any, style: Mapping[str, Any]) -> None:
    font.name = style["font_name"]
    font.size = style["font_size"]
    font.bold = style["font_bold"]
    font.italic = style["font_italic"]
    if style["font_color"] is not None:
        font.color.rgb = RGBColor.from_string(style["font_color"])


def _font_color(font: Any) -> str | None:
    try:
        rgb = font.color.rgb
    except Exception:
        return None
    return str(rgb) if rgb is not None else None


def _add_notice(slide: Any, text: str) -> None:
    box = slide.shapes.add_textbox(914400 * 0.85, 914400 * 6.52, 914400 * 11.8, 914400 * 0.36)
    tf = box.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.CENTER
    p.font.name = _PPT_THEME.body_font
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = RGBColor.from_string("6B7C88")


def _statistic_label(stat: StatisticResult) -> str:
    return stat.display_name.split("[", 1)[0].strip()


def _format_statistic_value(stat: StatisticResult) -> str:
    value = stat.value
    unit = _display_unit(stat.channel_unit)
    if not math.isfinite(value):
        value_text = "n/a"
    else:
        magnitude = abs(value)
        if unit == "rpm":
            value_text = f"{value:,.0f}"
        elif unit in {"Wh/km", "Wh/Km"}:
            value_text = f"{value:,.1f}"
        elif magnitude >= 10000:
            value_text = f"{value:,.0f}"
        elif magnitude >= 1000:
            value_text = f"{value:,.1f}"
        elif unit in {"km", "min", "kg", "kW", "kWh", "%", "kph", "Nm", "l/h"}:
            value_text = f"{value:.2f}"
        else:
            value_text = f"{value:.3f}".rstrip("0").rstrip(".")
    return f"{value_text} {unit}" if unit else value_text


def _display_unit(unit: str | None) -> str | None:
    if not unit:
        return None
    normalized = normalize_display_unit(unit.strip()) or ""
    return {"Km": "km", "Kg": "kg", "KW": "kW", "KWh": "kWh", "Wh/Km": "Wh/km"}.get(normalized, normalized)


def _is_inactive_hybrid_slide(result: ProfileExcelReportResult) -> bool:
    return (result.profile.metadata.powertrain or "").lower() == "hybrid" and not _hybrid_subsystem_active(result)


def _agrochemical_active(result: ProfileExcelReportResult) -> bool:
    report = result.statistics_result.reporting_agro
    if report is not None:
        return bool(report.mass_values is not None and np.any(np.abs(report.mass_values) > 1e-9))
    values = _statistic_values(result)
    if abs(values.get("agrochemical_discharge_max", 0.0)) > 1e-9:
        return True
    resolved = result.resolution.resolved.get("agrochemical_discharge_force")
    return bool(resolved and resolved.is_active and not resolved.is_all_zero)


def _write_template_fidelity_summary(result: PowerPointReportResult, template_path: Path) -> None:
    spec = inspect_reference_powerpoint_layout(template_path)
    payload = {
        "status": "PASS",
        "template": str(template_path),
        "generated": str(result.presentation_path),
        "slide_count": result.slide_count,
        "template_slide_count": spec.slide_count,
        "generated_slide_count": result.slide_count,
        "slide_width_in": spec.slide_width_in,
        "slide_height_in": spec.slide_height_in,
        "template_reuse": (
            "Generated deck edits the reference PowerPoint template and appends generated "
            "Astauto-style Road Profile, Wheel Steering Angles and configured additional plot-pair slides."
        ),
        "checked_slots": {
            "text": spec.slide_count,
            "kpi_cards": result.displayed_kpi_count,
            "plot_slots": result.plot_count,
        },
    }
    result.presentation_path.with_name("powerpoint_template_fidelity_summary.json").write_text(
        json.dumps(payload, indent=2),
        encoding="utf-8",
    )


def _profile_powerpoint_config(
    excel_result: ProfileExcelReportResult,
    *,
    output_filename: str,
) -> dict[str, Any]:
    profile = excel_result.profile
    if profile.metadata.powertrain == "diesel":
        from .diesel_powerpoint_report import diesel_powerpoint_config

        return diesel_powerpoint_config(excel_result, output_filename=output_filename)
    powertrain = (profile.metadata.powertrain or "").strip().lower()
    is_hybrid = powertrain == "hybrid"
    is_active_hybrid = _hybrid_subsystem_active(excel_result) if is_hybrid else False
    slides_by_id = profile.presentation.slides_by_id() if profile.presentation else {}

    def slide_config(slide_id: str) -> Any:
        try:
            return slides_by_id[slide_id]
        except KeyError as exc:
            raise PowerPointReportError(
                f"Reporting profile '{profile.profile_id}' is missing presentation slide '{slide_id}'"
            ) from exc

    slide_7_id = "range_extender_generator" if is_hybrid else "profile_energy_range"
    slide_8 = _slide_8_definition(excel_result, slide_config("agrochemical_battery"))
    ordered_ids = (
        "cover",
        "system_overview",
        "executive_results",
        "vehicle_operation",
        "battery_system",
        "battery_power_recovery",
        slide_7_id,
        slide_8.slide_id,
        "traction_auxiliaries",
        "road_profile",
        "wheel_steering_angles",
        "simulation_summary",
    )
    for slide_id in ordered_ids:
        slide_config(slide_id)

    footer = (profile.presentation.footer if profile.presentation else None) or "VSM Engineering Post-Processing Tool"
    title = excel_result.report_metadata.report_title
    subtitle = _cover_subtitle(excel_result, is_hybrid)
    return {
        "version": 1,
        "presentation": {
            "title": title,
            "subtitle": subtitle,
            "output_filename": output_filename,
            "footer": footer,
            "author": "VSM Engineering",
            "subject": f"{excel_result.report_metadata.report_title} deterministic profile engineering report",
            "keywords": "VSM, profile-driven, engineering report",
            "comments": f"Generated from deterministic profile outputs by v{__version__}.",
        },
        "theme": {
            "title_font_size": _PPT_THEME.title_size,
            "subtitle_font_size": _PPT_THEME.subtitle_size,
            "kpi_label_font_size": 9.5,
            "kpi_value_font_size": 20,
            "body_font_size": 10.5,
            "accent_fill": "2E56D0",
            "accent_border": "17246E",
            "text_color": "0E1A4A",
            "muted_text_color": "5C6B82",
            "background_color": _PPT_THEME.content_background,
            "rule_color": "D98A2B",
        },
        "slides": [
            _slide(
                slide_config("cover"),
                "cover",
                title,
                subtitle,
                body=_cover_body(excel_result),
            ),
            _slide(
                slide_config("system_overview"),
                "overview",
                "System & Simulation Overview",
                _overview_subtitle(excel_result),
                body=_overview_body(excel_result),
            ),
            _slide(
                slide_config("executive_results"),
                "kpi_grid",
                "Executive Results",
                "Deterministic KPIs from the validated profile pipeline",
                body=("Calculations are sourced from the profile statistics and KPI results.",),
            ),
            _slide(
                slide_config("vehicle_operation"),
                "plot_full",
                "Vehicle Operation",
                "Speed trace from the validated profile plot output",
            ),
            _slide(
                slide_config("battery_system"),
                "plot_pair",
                "Battery and Electrical Energy System" if is_hybrid else "Battery & Electrical Energy System",
                "State of charge, stored energy and battery demand",
            ),
            _slide(
                slide_config("battery_power_recovery"),
                "plot_pair",
                "Battery Power and Energy Recovery" if is_hybrid else "Battery Power & Energy Recovery",
                "Charge/discharge behavior and released/recuperated energy"
                if is_hybrid
                else "Charge / discharge behaviour and released / recuperated energy",
            ),
            _slide(
                slide_config(slide_7_id),
                "plot_pair",
                "Range Extender and Generator" if is_hybrid else "Energy Consumption & Estimated Range",
                _slide_7_subtitle(is_hybrid, is_active_hybrid),
                body=_slide_7_body(excel_result, is_hybrid, is_active_hybrid),
            ),
            _slide(
                slide_8,
                "plot_pair",
                _slide_8_title(slide_8),
                _slide_8_subtitle(slide_8, is_hybrid),
                body=_slide_8_body(slide_8),
            ),
            _slide(
                slide_config("traction_auxiliaries"),
                "plot_pair",
                "Traction, EDU and Auxiliary Energy Demand"
                if is_hybrid
                else "Traction, EDU & Auxiliary Energy Demand",
                "Wheel, EDU, tyre and auxiliary demand from profile plots",
            ),
            _slide(
                slide_config("road_profile"),
                "plot_full",
                "Road Profile",
                "Road height and road gradient over the drive cycle",
            ),
            _slide(
                slide_config("wheel_steering_angles"),
                "plot_full",
                "Wheel Steering Angles",
                "Front and rear wheel steering behaviour over the drive cycle",
            ),
            *(
                _slide(definition, "plot_pair", definition.title, definition.subtitle)
                for definition in (profile.presentation.slides if profile.presentation else ())
                if definition.mode == "additional_plot_pair" and definition.plots
            ),
            _slide(
                slide_config("simulation_summary"),
                "conclusion",
                "Simulation Summary",
                "Deterministic profile result snapshot",
                body=_summary_body(excel_result, is_hybrid, is_active_hybrid),
            ),
        ],
    }


def _slide(
    definition: Any,
    slide_type: str,
    title: str,
    subtitle: str | None,
    *,
    body: tuple[str, ...] = (),
) -> dict[str, Any]:
    return {
        "slide_id": definition.slide_id,
        "type": slide_type,
        "title": title,
        "subtitle": subtitle,
        "statistics": list(definition.statistics),
        "plots": list(definition.plots),
        "body": list(body),
    }


def _slide_8_definition(excel_result: ProfileExcelReportResult, definition: Any) -> Any:
    powertrain = (excel_result.profile.metadata.powertrain or "").strip().lower()
    if powertrain != "hybrid" or _agrochemical_active(excel_result):
        return definition
    fallback_mode = definition.fallback_mode or "auxiliary_tyre_energy"
    if fallback_mode != "auxiliary_tyre_energy":
        return definition
    statistics = (
        "total_auxiliary_power_max",
        "auxiliary_energy_accumulated_max",
        "tyre_total_energy_accumulated_last",
        "battery_soc_last",
        "time_minutes_last",
    )
    plots = ("auxiliaries_energy_consumption", "tyres_energy_consumption")
    return replace(definition, statistics=statistics, plots=plots)


def _slide_8_title(definition: Any) -> str:
    if definition.plots == ("auxiliaries_energy_consumption", "tyres_energy_consumption"):
        return "Auxiliary and Tyre Energy Demand"
    return "Payload & Battery Behaviour"


def _slide_8_subtitle(definition: Any, is_hybrid: bool) -> str:
    if definition.plots == ("auxiliaries_energy_consumption", "tyres_energy_consumption"):
        return "Fallback profile view selected because the remaining-load source is inactive"
    return "Profile-supported system interaction from the active source data"


def _slide_8_body(definition: Any) -> tuple[str, ...]:
    if definition.plots == ("auxiliaries_energy_consumption", "tyres_energy_consumption"):
        return ("Remaining-load source is inactive/all-zero; this slide substitutes configured auxiliary and tyre energy demand.",)
    return ()


def _profile_statistics_as_powerpoint_statistics(excel_result: ProfileExcelReportResult) -> StatisticsResult:
    canonical = build_canonical_report_metrics(excel_result.statistics_result)
    statistics = [
        _canonical_metric_as_powerpoint_item(metric)
        for metric in (*canonical, *build_soil_powerpoint_metrics(excel_result, canonical))
    ]
    reporting_rows = (presentation_reporting_rows(excel_result.statistics_result, excel_result.report_metadata)
                      if getattr(excel_result, 'report_metadata', None) is not None else ())
    for item in reporting_rows:
        metric = CanonicalReportMetric(
            metric_id=item['metric_id'], excel_label=item['label'], powerpoint_label=item['ppt_label'],
            value=item['value'] if item['value'] is not None else float('nan'), unit=item['unit'],
            source_channel=item['source'], source_name=item['source'], source_kind='reporting',
            statistic='REPORT', calculation=item['definition'], placement_group='reporting', notes=item['reason'])
        statistics.append(_canonical_metric_as_powerpoint_item(metric))
    # Current profiles declare RR cards in the shared statistics pipeline.
    # Retain presentation-only calculation solely for explicit legacy profiles.
    configured_statistics = excel_result.profile.statistics_by_id()
    if excel_result.profile.metadata.powertrain in {"electric", "hybrid"}:
        for channel_id, label in (
            ("edu_mech_power_rr", "RR EDU MAX POWER"),
            ("wheel_power_rr", "RR WHEEL MAX POWER"),
        ):
            if excel_result.profile.metadata.excel_template or channel_id + "_max" in configured_statistics:
                continue
            channels = excel_result.plotting_result.channels_by_semantic_name
            values = excel_result.plotting_result.values_by_semantic_name
            if channel_id not in channels or channel_id not in values:
                if excel_result.profile.metadata.excel_template:
                    continue
                raise PowerPointReportError(f"Slide 9 requires RR channel '{channel_id}'")
            channel = channels[channel_id]
            value, used, omitted = compute_statistic(values[channel_id], "max")
            metric = CanonicalReportMetric(
                metric_id=channel_id + "_max", excel_label=channel.display_name,
                powerpoint_label=label, value=value, unit=channel.unit,
                source_channel=channel_id, source_name=channel.display_name,
                source_kind=channel.kind, statistic="MAX",
                calculation=f"MAX({channel_id})", placement_group="traction_auxiliaries",
                sample_count=len(values[channel_id]), used_sample_count=used,
                omitted_sample_count=omitted,
            )
            statistics.append(_canonical_metric_as_powerpoint_item(metric))
    return StatisticsResult(
        dataset=excel_result.dataset,
        config_path=excel_result.report_path,
        config=StatisticsConfig(version=1, statistics=(), output=StatisticsOutputOptions()),
        channels_by_id=excel_result.plotting_result.channels_by_semantic_name,
        values_by_id=excel_result.plotting_result.values_by_semantic_name,
        statistics=statistics,
        math_result=None,
    )


def _canonical_metric_as_powerpoint_item(metric: CanonicalReportMetric) -> StatisticResult:
    return StatisticResult(
        statistic_id=metric.metric_id,
        channel_id=metric.source_channel,
        channel_display_name=metric.excel_label,
        channel_unit=metric.unit,
        channel_kind=metric.source_kind,
        operation=metric.statistic.lower(),
        placement_group=metric.placement_group,
        nan_policy=metric.nan_policy,
        value=metric.value,
        sample_count=metric.sample_count,
        used_sample_count=metric.used_sample_count,
        omitted_sample_count=metric.omitted_sample_count,
        display_name=metric.powerpoint_label,
        description=_metric_description(metric),
        comparison=None,
    )


def _metric_description(metric: CanonicalReportMetric) -> str:
    source = metric.source_name or metric.source_channel
    parts = [
        f"Canonical metric '{metric.metric_id}'",
        f"source={source}",
        f"statistic={metric.statistic}",
        f"calculation={metric.calculation}",
    ]
    if metric.notes:
        parts.append(metric.notes)
    return "; ".join(parts)


def _cover_subtitle(result: ProfileExcelReportResult, is_hybrid: bool) -> str:
    if is_hybrid:
        return "VSM Engineering - Feasibility Study"
    return f"Deterministic feasibility study on a validated {result.sample_count:,}-sample electric field profile."


def _cover_body(result: ProfileExcelReportResult) -> tuple[str, ...]:
    profile = result.profile
    return (
        f"Source: {client_display_filename(result.dataset.source_path)}",
        f"Machine: {result.report_metadata.machine_name}",
        f"Powertrain: {result.report_metadata.powertrain_name}",
        f"Samples: {result.sample_count:,}",
        f"Profile: {profile.metadata.name}",
        f"Tool version: v{__version__}",
    )


def _overview_subtitle(result: ProfileExcelReportResult) -> str:
    powertrain = (result.profile.metadata.powertrain or "profile").title()
    return f"{powertrain} profile resolution and deterministic simulation scope"


def _overview_body(result: ProfileExcelReportResult) -> tuple[str, ...]:
    powertrain = (result.profile.metadata.powertrain or "profile").title()
    values = _statistic_values(result)
    left = (
        f"Machine: {result.report_metadata.machine_name}",
        f"Source dataset: {_source_label(result)}",
        f"Imported samples: {result.sample_count:,}",
        f"Drive cycle duration: {_formatted_value(values, 'time_minutes_last', 'min')}",
        f"Drive cycle distance: {_formatted_value(values, 'distance_km_last', 'km')}",
    )
    right = (
        f"Powertrain type: {powertrain}",
        f"Battery SOC: {_formatted_value(values, 'battery_soc_first', '%')} to {_formatted_value(values, 'battery_soc_last', '%')}",
        f"Battery capacity used: {_formatted_value(values, 'battery_capacity_used', 'kWh')}",
        f"Energy consumption: {_formatted_value(values, 'battery_energy_consumption_wh_per_km', 'Wh/km')}",
        _inactive_overview_line(result),
    )
    return (*left, *right)


def _inactive_overview_line(result: ProfileExcelReportResult) -> str:
    powertrain = (result.profile.metadata.powertrain or "").lower()
    if powertrain == "hybrid":
        return "Hybrid engine/generator activity is reported from resolved channel values."
    return "Electrical range and consumption are profile KPI outputs."


def _slide_7_subtitle(is_hybrid: bool, is_active_hybrid: bool) -> str:
    if not is_hybrid:
        return "Battery energy consumption and range indicators"
    if is_active_hybrid:
        return "Engine demand, fuel consumption and generator behavior"
    return "Resolved range-extender channels are inactive in this simulation"


def _slide_7_body(result: ProfileExcelReportResult, is_hybrid: bool, is_active_hybrid: bool) -> tuple[str, ...]:
    if not is_hybrid:
        return ("Range and consumption are deterministic profile KPI outputs.",)
    if is_active_hybrid:
        return (_range_extender_activity_sentence(result),)
    return (
        "RANGE EXTENDER INACTIVE IN THIS SIMULATION\n"
        "ICE/generator channels resolved; no operating activity detected in this simulation.",
    )


def _range_extender_activity_sentence(result: ProfileExcelReportResult) -> str:
    values_by_name = result.plotting_result.values_by_semantic_name
    generator = values_by_name.get("generator_power_1")
    time_minutes = values_by_name.get("time_minutes")
    activation = None
    max_power = _statistic_values(result).get("generator_power_1_max")
    if generator is not None:
        finite_generator = generator[np.isfinite(generator)]
        if finite_generator.size and max_power is None:
            max_power = float(np.nanmax(generator))
        if time_minutes is not None and len(time_minutes) == len(generator):
            active_indices = np.flatnonzero(np.isfinite(generator) & (np.abs(generator) > 1e-9))
            if active_indices.size:
                activation = float(time_minutes[int(active_indices[0])])
    activation_text = (
        f"{activation:.0f} min"
        if activation is not None and math.isfinite(activation)
        else "the resolved activation point"
    )
    power_text = (
        f"{max_power:.0f} kW"
        if max_power is not None and math.isfinite(max_power)
        else "the resolved maximum"
    )
    return f"The range extender becomes active at approximately {activation_text}, with generator power reaching {power_text}."


def _summary_body(result: ProfileExcelReportResult, is_hybrid: bool, is_active_hybrid: bool) -> tuple[str, ...]:
    values = _statistic_values(result)
    sentences = [
        _sentence(
            "Deterministic run covered {distance} in {time}.",
            distance=_formatted_value(values, "distance_km_last", "km"),
            time=_formatted_value(values, "time_minutes_last", "min"),
        ),
        _sentence(
            "Final battery SOC is {soc}.",
            soc=_formatted_value(values, "battery_soc_last", "%"),
        ),
    ]
    if is_hybrid:
        sentences.append(
            _sentence(
                "Fuel consumption is {fuel}; maximum generator power is {generator}.",
                fuel=_formatted_value(values, "engine_fuel_consumption_last", "kg"),
                generator=_formatted_value(values, "generator_power_1_max", "kW"),
            )
        )
        if not is_active_hybrid:
            sentences.append("Resolved ICE/generator channels are inactive/all-zero for this run.")
    else:
        sentences[1] = _sentence(
            "Final battery SOC is {soc} from an {initial_soc} initial state.",
            soc=_formatted_value(values, "battery_soc_last", "%"),
            initial_soc=_formatted_value(values, "battery_soc_first", "%"),
        )
        sentences.append(
            _sentence(
                "Battery capacity used is {used}; estimated range for 85% battery is {range_value}.",
                used=_formatted_value(values, "battery_capacity_used", "kWh"),
                range_value=_formatted_value(values, "range_85_battery_km", "km"),
            )
        )
    sentences.append("Results are deterministic simulation outputs; acceptance conclusions require explicit engineering criteria.")
    if not is_hybrid:
        return tuple(f"\u25b8  {item}" for item in sentences if item)
    return tuple(item for item in sentences if item)


def _sentence(template: str, **values: str) -> str:
    if any(value == "n/a" for value in values.values()):
        return ""
    return template.format(**values)


def _statistic_values(result: ProfileExcelReportResult) -> dict[str, float]:
    values = {item.definition.statistic_id: item.value for item in result.statistics_result.statistics}
    values.update({item.definition.kpi_id: item.value for item in result.statistics_result.kpis})
    return values


def _formatted_value(values: Mapping[str, float], statistic_id: str, unit: str) -> str:
    value = values.get(statistic_id)
    if value is None or not math.isfinite(value):
        return "n/a"
    if unit == "rpm":
        return f"{value:,.0f} {unit}"
    if abs(value) >= 1000:
        return f"{value:,.1f} {unit}"
    return f"{value:.2f} {unit}"


def _hybrid_subsystem_active(result: ProfileExcelReportResult) -> bool:
    values = _statistic_values(result)
    if any(abs(values.get(statistic_id, 0.0)) > 1e-9 for statistic_id in _HYBRID_ACTIVITY_IDS):
        return True
    active_semantic_names = {
        "engine_fuel_consumption",
        "fuel_flow",
        "engine_speed",
        "engine_torque",
        "generator_torque_1",
    }
    return any(
        semantic_name in active_semantic_names and resolved.is_active and not resolved.is_all_zero
        for semantic_name, resolved in result.resolution.resolved.items()
    )


def _report_output_filename(report_metadata: ReportMetadata, suffix: str) -> str:
    return source_report_filename(report_metadata.source_filename, suffix)


def _write_profile_manifest(result: ProfilePowerPointReportResult) -> None:
    payload = {
        "status": "PASS",
        "profile_id": result.excel_result.profile.profile_id,
        "profile_name": result.excel_result.profile.metadata.name,
        "machine_name": result.excel_result.report_metadata.machine_name,
        "powertrain": result.excel_result.report_metadata.powertrain_name,
        "report_title": result.excel_result.report_metadata.report_title,
        "reporting_inputs": asdict(result.excel_result.report_metadata.reporting_inputs),
        "configuration_detection": result.excel_result.report_metadata.configuration_detection,
        "machine_specifications": result.excel_result.report_metadata.machine_specifications,
        "metadata_warnings": result.excel_result.report_metadata.warnings,
        "diagnostic_records": diagnostic_records(result.excel_result.statistics_result.diagnostics),
        "reporting_metrics": presentation_reporting_rows(result.excel_result.statistics_result, result.excel_result.report_metadata),
        "agro_reporting": result.excel_result.statistics_result.reporting_agro.to_dict() if result.excel_result.statistics_result.reporting_agro else None,
        "safe_output_stem": result.presentation_path.stem,
        "source_file": str(result.excel_result.dataset.source_path),
        "source_sha256": sha256_file(result.excel_result.dataset.source_path),
        "presentation": str(result.presentation_path),
        "sample_count": result.sample_count,
        "slide_count": result.slide_count,
        "plot_count": result.plot_count,
        "displayed_kpi_count": result.displayed_kpi_count,
        "excel_report": str(result.excel_result.report_path),
        "plot_assets_dir": str(result.plot_assets_dir),
    }
    if result.excel_result.continuous_torque_assessment is not None:
        payload['continuous_torque_assessment'] = result.excel_result.continuous_torque_assessment.summary()
    profile_manifest = result.presentation_path.with_name("profile_powerpoint_report_manifest.json")
    soil_statistics = [s.to_dict() for s in result.powerpoint_result.statistics_result.statistics
                       if s.placement_group in {"tyre_total", "soil_bulldozing", "soil_compaction"}]
    if soil_statistics:
        payload["soil_kpis"] = soil_statistics
    profile_manifest.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    # The public result points at the renderer manifest; retain traceability
    # there as well as in the profile-specific companion manifest.
    manifest = json.loads(result.manifest_path.read_text(encoding='utf-8'))
    for key in ('reporting_inputs', 'reporting_metrics', 'agro_reporting', 'configuration_detection', 'machine_specifications', 'metadata_warnings', 'diagnostic_records'):
        manifest[key] = payload[key]
    if 'continuous_torque_assessment' in payload:
        manifest['continuous_torque_assessment'] = payload['continuous_torque_assessment']
        manifest['displayed_kpi_count'] = result.displayed_kpi_count
    result.manifest_path.write_text(json.dumps(manifest, indent=2, allow_nan=False), encoding='utf-8')

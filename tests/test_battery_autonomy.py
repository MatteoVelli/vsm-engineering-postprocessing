import json

import numpy as np
from openpyxl import load_workbook
from pptx import Presentation
import pytest
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

from vsm_postprocessing.battery import AUTONOMY_CHANNELS, AUTONOMY_ID, AUTONOMY_LABEL, calculate_battery_autonomy
from vsm_postprocessing.errors import ConfigurationError
from vsm_postprocessing.excel_report_engine import generate_profile_excel_report
from vsm_postprocessing.profile_powerpoint_report_engine import build_profile_powerpoint_report
from vsm_postprocessing.reporting_inputs import ReportingInputs
from test_sergio_october_15 import csv_for, dataset_for, profile_path


REFERENCE_HOURS = 5.372797952957385


def autonomy(**changes):
    kwargs = dict(energy=[297.780, 294.393], soc=[85, 84.1198], time=[0, 154],
                  energy_unit='kWh', soc_unit='%', time_unit='s', inputs=ReportingInputs())
    return calculate_battery_autonomy(**{**kwargs, **changes})


def test_sergio_nq4_and_factor_direction():
    assert autonomy().hours == pytest.approx(REFERENCE_HOURS, abs=1e-13, rel=0)
    assert autonomy(time=[0, 2.5666666667], time_unit='min').hours == pytest.approx(REFERENCE_HOURS, rel=2e-11)
    assert autonomy(inputs=ReportingInputs(battery_autonomy_correction_factor=1.4)).hours == pytest.approx(REFERENCE_HOURS/2)


def test_energy_endpoints_use_their_own_timestamps_and_soc():
    result = autonomy(time=[10, 20, 80, 174, 200], energy=[np.nan, 297.780, np.inf, 294.393, np.nan],
                      soc=[72, 85, 84.7, 84.1198, 83])
    assert result.hours == pytest.approx(REFERENCE_HOURS, rel=1e-14)


def test_near_balanced_hybrid_preserves_estimate_and_flags_endpoint_sensitivity():
    result = autonomy(powertrain='hybrid', energy=[100, 102, 99.999],
                      soc=[85, 86, 84.999], time=[0, 1800, 3600])
    assert result.hours == pytest.approx(142857.142857)
    assert 'High sensitivity' in result.warning
    assert not autonomy(powertrain='hybrid').warning


@pytest.mark.parametrize('changes,reason', [
    ({'energy': None}, 'channel'), ({'soc': None}, 'channel'), ({'time': None}, 'channel'),
    ({'energy': []}, 'aligned'), ({'energy': [10, 'bad']}, 'numeric'),
    ({'energy': [np.nan, np.inf]}, 'finite energy'), ({'energy': [2, -1]}, 'nonnegative'),
    ({'soc': [np.nan, 84]}, 'Initial SOC'), ({'soc': [57.4, 50]}, 'no validated energy model'),
    ({'time': [1, 1]}, 'increasing'), ({'time': [2, 1]}, 'increasing'),
    ({'time': [1, np.nan]}, 'finite'), ({'time': [1, np.inf]}, 'finite'),
    ({'energy': [10, 10]}, 'No positive net'), ({'energy': [10, 12]}, 'No positive net'),
    ({'time_unit': 'ms'}, 'Expected'), ({'energy_unit': 'Wh'}, 'Expected'), ({'soc_unit': '-'}, 'Expected'),
    ({'inputs': ReportingInputs(battery_autonomy_cycle_scope='includes_loading_unloading')}, 'intervals'),
])
def test_unavailable(changes, reason):
    result = autonomy(**changes)
    assert result.hours is None and reason in result.reason


@pytest.mark.parametrize('factor', [0, -1, float('inf'), float('nan'), True, None])
def test_invalid_correction_factor(factor):
    with pytest.raises(ConfigurationError, match='correction_factor'):
        ReportingInputs(battery_autonomy_correction_factor=factor)


def test_nominal_capacity_alone_cannot_supply_off_baseline_stored_energy():
    inputs = ReportingInputs(battery_nominal_capacity_kwh=350, battery_nominal_capacity_status='confirmed',
                             battery_nominal_capacity_provenance='Nominal specification only')
    assert autonomy(soc=[80, 79], inputs=inputs).hours is None


@pytest.mark.parametrize('kind,count,final_energy,scope', [
    ('electric', 2, 294.393, 'operating_only'), ('hybrid', 7, 294.393, 'operating_only'),
    ('hybrid', 3, 300, 'unknown'), ('electric', 4, 297.780, 'operating_only'),
    ('hybrid', 3, 297.779, 'operating_only'), ('electric', 3, 294.393, 'includes_loading_unloading'),
])
def test_exported_autonomy(tmp_path, kind, count, final_energy, scope):
    data = dataset_for(kind, np.linspace(230, 384, count))
    energy, soc, _ = AUTONOMY_CHANNELS
    nondepleting = final_energy >= 297.780
    final_soc = 85 if final_energy == 297.780 else 86 if nondepleting else 84.1198
    data.values[:, data.channel_index(energy)] = np.linspace(297.780, final_energy, count)
    data.values[:, data.channel_index(soc)] = np.linspace(85, final_soc, count)
    if kind == 'hybrid' and not nondepleting:
        data.values[1, data.channel_index(energy)] = 299  # Intermediate charging, positive net cycle depletion.
    unavailable = nondepleting or scope == 'includes_loading_unloading'
    expected = 'N/A' if unavailable else pytest.approx(297.780 * 154 / (3600 * .7 * (297.780 - final_energy)))
    book = generate_profile_excel_report(csv_for(data, tmp_path / 'Cycle.csv'), profile_path(kind), tmp_path,
                                         reporting_inputs={'battery_autonomy_cycle_scope': scope})
    source = book.statistics_result.battery_autonomy
    assert (source.hours if source.hours is not None else 'N/A') == expected
    cached = load_workbook(book.report_path, data_only=True)
    formulas = load_workbook(book.report_path)
    try:
        summary = formulas.worksheets[0]
        label, = [cell for cell in summary[3] if cell.value == AUTONOMY_LABEL]
        value = summary.cell(4, label.column)
        stat, = [row[2] for row in formulas['Statistics'] if row[0].value == AUTONOMY_ID]
        assert value.value == f"='Statistics'!{stat.coordinate}" and value.number_format == '0.00'
        if scope == 'includes_loading_unloading':
            assert stat.value == '="N/A"'
        else:
            assert 'LOOKUP(' in stat.value and 'MATCH(' in stat.value and f'${count+4}' in stat.value
        assert cached['Statistics'][stat.coordinate].value == expected
        status = stat.offset(column=2)
        assert status.value == f'=IF(ISNUMBER({stat.coordinate}),"extrapolated","unavailable")'
        assert cached['Statistics'][status.coordinate].value == ('unavailable' if unavailable else 'extrapolated')
        assert stat.offset(column=4).value.startswith('At generation:')
        assert ('High sensitivity' in stat.offset(column=4).value) == bool(source.warning)
        assert cached[summary.title][value.coordinate].value == expected
        assert source.cycle_note in summary.cell(5, label.column).value
        assert formulas.calculation.calcMode == 'auto' and formulas.calculation.fullCalcOnLoad
    finally:
        cached.close()
        formulas.close()
    report = build_profile_powerpoint_report(book, tmp_path / 'ppt')
    prs = Presentation(report.presentation_path)
    manifest = json.loads(report.manifest_path.read_text())
    assert manifest['displayed_kpi_count'] == sum(len(s['statistics']) for s in manifest['slides'])
    assert manifest['displayed_kpi_count'] == sum(len(s.statistic_ids) for s in report.powerpoint_result.config.slides) + 2
    assert f'Displayed KPIs: {report.displayed_kpi_count}' in report.summary_path.read_text()
    available_metrics = {item.statistic_id for item in report.powerpoint_result.statistics_result.statistics}
    for index, slide_id in [(2, 'executive_results'), (7, 'agrochemical_battery')]:
        assert report.powerpoint_result.config.slides[index].slide_id == slide_id
        shapes = list(prs.slides[index].shapes)
        label, = [s for s in shapes if s.has_text_frame and s.text == 'AUTONOMY']
        value, = [s for s in shapes if s.name == AUTONOMY_ID]
        assert value.text == source.display
        if source.hours is not None:
            assert [r.text for r in value.text_frame.paragraphs[0].runs] == [f'{source.hours:.2f}', ' h']
        cards = [s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and not s.text
                 and s.width > Inches(1) and Inches(1.7) <= s.top < Inches(6 if index == 2 else 3)]
        assert len(cards) == sum(metric in available_metrics for metric in manifest['slides'][index]['statistics'])
        assert len({(s.width, s.height) for s in cards}) == 1
        card, = [c for c in cards if all(c.left <= s.left and c.top <= s.top
                 and s.left + s.width <= c.left + c.width and s.top + s.height <= c.top + c.height
                 for s in (label, value))]
        assert all(c.shape_id == card.shape_id or c.left + c.width <= card.left or card.left + card.width <= c.left
                   or c.top + c.height <= card.top or card.top + card.height <= c.top for c in cards)
        assert manifest['slides'][index]['statistics'].count(AUTONOMY_ID) == 1
        scope_box, = [s for s in shapes if s.name == 'Autonomy cycle qualification']
        scope_text = {'operating_only': 'excluding loading/unloading', 'unknown': 'loading/unloading exclusion unverified',
                      'includes_loading_unloading': 'includes loading/unloading'}[scope]
        assert scope_box.text.startswith(f'Recorded cycle: {scope_text}.') and '85% initial SOC' in scope_box.text
        assert ('net battery depletion' in scope_box.text) == (kind == 'hybrid')
        details = [s.text for s in shapes if s.name == 'Autonomy engineering qualification']
        assert details == ([source.reason or source.warning] if source.reason or source.warning else [])
        assert all(source.display not in s.text for s in shapes if s.has_text_frame and s.top < card.top
                   and s.name.startswith('Autonomy'))
        assert not any('Battery Autonomy' in s.text for s in shapes if s.has_text_frame)
        assert scope_box.top + scope_box.height <= min(c.top for c in cards)
        note = json.loads(prs.slides[index].notes_slide.notes_text_frame.text)['statistics'][AUTONOMY_ID]
        assert note['value'] == source.hours

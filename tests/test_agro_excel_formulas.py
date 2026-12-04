"""Statistics Value cells must be live formulas with deterministic reader caches."""
from dataclasses import replace
import json

import numpy as np
from openpyxl import Workbook, load_workbook
from openpyxl.formula import Tokenizer
import pytest

from test_profile_math import _channel
from test_sergio_october_15 import dataset_for, profile_for, profile_path, csv_for, remove_channel
from vsm_postprocessing.agro_excel_formulas import excel_reporting_rows, write_agro_statistics_formulas
from vsm_postprocessing.agro_reporting import calculate_reporting_kpis, reporting_metric_rows
from vsm_postprocessing.excel_formulas import save_report_workbook
from vsm_postprocessing.excel_report_engine import _bind_agro_excel_sources, generate_profile_excel_report
from vsm_postprocessing.profile_statistics import calculate_profile_statistics
from vsm_postprocessing.report_metadata import resolve_report_metadata
from vsm_postprocessing.report_selection import ProfileReportSelection


IDS = ('agro_capacity_observed_kg', 'agro_discharge_rate_L_per_m',
       'agro_mass_discharge_rate_kg_per_m', 'agro_discharge_rate_kg_per_km')


def build_book(data, profile, inputs=None):
    # Isolate reporting formulas from unrelated range/energy KPI requirements.
    profile = replace(profile, kpis=())
    metadata = resolve_report_metadata("Unseen machine's run.csv", profile, reporting_inputs=inputs)
    result = calculate_profile_statistics(data, profile)
    result.reporting_agro = calculate_reporting_kpis(result, metadata)
    book = Workbook()
    book.active.title = "Unseen machine's data"
    book.create_sheet('Statistics')
    book.create_sheet('Metadata').sheet_state = 'hidden'
    book.create_sheet('Formula Support').sheet_state = 'hidden'
    _bind_agro_excel_sources(book, result)
    write_agro_statistics_formulas(book, result, metadata)
    start = len(result.statistics) + len(result.kpis) + 8
    cells = {item['metric_id']: book['Statistics'].cell(row, 3)
             for row, item in enumerate(excel_reporting_rows(result, metadata), start)}
    return book, result.reporting_agro, cells


@pytest.mark.parametrize('distance,mass,span,change', [
    ([200, 300, 600, 1100, 1600], [5, 5, 35, 85, 185], 1000, 120),
    ([0, 300, 450], [1000, 700, 500], 450, -500),
    ([0, 250, 250, 450, 600, 750], [0, 250, 250, 450, 450, 600], 450, 450),
    ([0, 250, 350, 1100, 1200], [100, 100, 200, 950, 1050], 950, 950),
    ([0, 0, 300, 1200], [10, 25, 55, 235], 1000, 170),
    ([0, 500, 1000, 1000, 1200], [0, 50, 100, 100, 160], 1000, 100),
    ([0, 300, 600], [100, 100, 100], None, None),
])
def test_first_working_distance(tmp_path, distance, mass, span, change):
    data = dataset_for('electric', np.arange(len(mass)))
    data.values[:, data.channel_index('track_distance')] = distance
    data.values[:, data.channel_index('agrochemical_discharge_force')] = -9.81*np.array(mass)
    book, agro, cells = build_book(data, profile_for('electric'),
        {'density_kg_per_L': 1.25, 'density_provenance': 'Test density'})
    window = agro.working_window
    if span is None:
        assert window['reason']
    else:
        assert window['distance_m'] == pytest.approx(span)
        assert window['mass_change_kg'] == pytest.approx(change)
    path = tmp_path/'working.xlsx'
    save_report_workbook(book, path)
    cached = load_workbook(path, data_only=True)
    try:
        for key, scale in [('payload_working_mass_rate_kg_per_m', 1),
                           ('payload_working_mass_rate_kg_per_km', 1000),
                           ('payload_working_volume_rate_L_per_m', 1/1.25)]:
            assert cells[key].data_type == 'f'
            value = cached['Statistics'][cells[key].coordinate].value
            assert value == ('N/A' if span is None else pytest.approx(change/span*scale))
    finally:
        cached.close()


@pytest.mark.parametrize('fault', ['reset', 'clock'])
def test_smooth_working_segment_requires_a_valid_clock_and_reset(fault):
    data = dataset_for('electric', np.arange(4))
    data.values[:, data.channel_index('agrochemical_discharge_force')] = -9.81*np.arange(4)
    if fault == 'reset':
        data.channels.append(_channel('reset', 'Simulation_Reset', '-', len(data.channels)+1))
        data.values = np.column_stack((data.values, [0, 0, 1, 0]))
    else:
        data.values[-1, data.channel_index('track_time')] = 2
    profile = replace(profile_for('electric'), math_channels=(), statistics=(), kpis=())
    stats = calculate_profile_statistics(data, profile)
    agro = calculate_reporting_kpis(stats, resolve_report_metadata('Clock.csv', profile))
    assert agro.net_mass_rate.value is not None
    assert fault in agro.working_window['reason']


@pytest.mark.parametrize('mass,direction,expected', [
    ([120, 60, 0], 'discharging', 0.4),
    ([0, 60, 120], 'charging', -0.4),
    ([60, 60, 60], 'steady', 0.0),
    ([60, 0, 60], 'mixed', None),
])
def test_signed_tank_rates_and_mixed_cancellation(mass, direction, expected):
    data = dataset_for('electric', np.arange(3))
    data.values[:, data.channel_index('track_distance')] = [0, 150, 300]
    data.values[:, data.channel_index('agrochemical_discharge_force')] = -9.81 * np.array(mass)
    _, agro, cells = build_book(data, profile_for('electric'),
                                {'agro_density_kg_per_L': 1.25, 'density_provenance': 'Test material'})
    assert agro.trace['mass_source']['direction'] == agro.trace['net_mass_discharge']['direction'] == direction
    assert agro.net_mass_rate.value == pytest.approx((mass[0] - mass[-1]) / 0.3)
    if direction == 'mixed':
        assert agro.mass_rate.value is agro.rate.value is None
        assert 'mixed' in agro.mass_rate.reason and 'mixed' in agro.rate.reason
        assert 'mixed' in agro.net_mass_rate.label and any('cancellation' in w for w in agro.trace['warnings'])
    else:
        assert agro.mass_rate.value == pytest.approx(expected)
        assert agro.rate.value == pytest.approx(expected / 1.25)
    for metric in (agro.mass_rate, agro.rate):
        assert 'OR(SUMPRODUCT' in cells[metric.metric_id].value


@pytest.mark.parametrize('reverse', (False, True))
def test_observed_cycles_use_travelled_distance_and_preserve_transfer_guard(tmp_path, reverse):
    mass = np.r_[np.arange(51), 26, 0, np.arange(1, 51), 25, 0, 1, 2]
    if reverse:
        mass = 50 - mass
    data = dataset_for('electric', np.arange(len(mass)))
    data.values[:, data.channel_index('track_distance')] = np.linspace(3000, 5000, len(mass))
    data.values[:, data.channel_index('agrochemical_discharge_force')] = -9.81 * mass
    book, agro, cells = build_book(data, profile_for('electric'))
    assert agro.net_mass_rate.value is agro.mass_rate.value is agro.rate.value is None
    expected = (1, 50, 51) if reverse else (-1, 51, 50)
    assert [m.value for m in agro.observed_rates] == pytest.approx(expected)
    assert all(m.interpretation_status == 'assumed' for m in agro.observed_rates)
    path = tmp_path / 'cycle.xlsx'
    save_report_workbook(book, path)
    cached = load_workbook(path, data_only=True)
    try:
        for metric, value in zip(agro.observed_rates, expected):
            cell = cells[metric.metric_id]
            assert cell.data_type == 'f' and 'SUMPRODUCT' in cell.value
            assert cached['Statistics'][cell.coordinate].value == pytest.approx(value)
    finally:
        cached.close()


@pytest.mark.parametrize('fault', ('single_drop', 'clock', 'time_gap', 'distance', 'reset', 'invalid_reset'))
def test_ambiguous_window_does_not_get_a_cycle_card(fault):
    mass = np.r_[np.arange(51), 26, np.arange(40)]
    if fault != 'single_drop':
        mass[-1] = 0
    data = dataset_for('electric', np.arange(len(mass)))
    data.values[:, data.channel_index('agrochemical_discharge_force')] = -9.81 * mass
    if fault == 'clock':
        time = data.values[:, data.channel_index('track_time')]
        time[-1] = time[-2]
    if fault == 'time_gap':
        data.values[-1, data.channel_index('track_time')] += 1000
    if fault == 'distance':
        data.values[-1, data.channel_index('track_distance')] = 0
    if fault in {'reset', 'invalid_reset'}:
        data.channels.append(_channel('reset', 'Simulation_Reset', '-', len(data.channels)+1))
        reset = np.zeros(len(mass))
        reset[2] = 1 if fault == 'reset' else np.nan
        data.values = np.column_stack((data.values, reset))
    profile = replace(profile_for('electric'), math_channels=(), statistics=(), kpis=())
    stats = calculate_profile_statistics(data, profile)
    agro = calculate_reporting_kpis(stats, resolve_report_metadata('Test.csv', profile))
    assert not agro.observed_rates
    assert agro.net_mass_rate.value is None
    assert agro.working_window["reason"]


@pytest.mark.parametrize('kind', ('electric', 'hybrid', 'diesel'))
@pytest.mark.parametrize('count', (2, 7, 31))
@pytest.mark.parametrize('source', ('direct_mass', 'force_inference'))
def test_all_three_values_have_formulas_and_matching_caches(tmp_path, kind, count, source):
    data = dataset_for(kind, np.arange(count))
    masses = np.linspace(713, 83, count)
    settings = {'density_kg_per_L': 1.2, 'density_provenance': 'Explicit synthetic fluid fixture'}
    data.values[:, data.channel_index('track_distance')] = np.linspace(17, 317, count)
    if source == 'direct_mass':
        data.values[:, data.channel_index('agrochemical_discharge_force')] = 0
        data.channels.append(_channel('chemical_mass', 'Tank contents', 'kg', len(data.channels)+1))
        data.values = np.column_stack((data.values, masses))
        settings.update(agro_mass_source_policy=source, agro_mass_source='Tank contents',
                        agro_mass_source_provenance='Explicit simulation mass fixture')
    else:
        data.values[:, data.channel_index('agrochemical_discharge_force')] = -9.81*masses
    # Exercise kilometer conversion and nonzero counter origins as well.
    profile = profile_for(kind)
    if count == 31:
        channel = data.channels[data.channel_index('track_distance')]
        data.channels[data.channel_index('track_distance')] = replace(channel, unit='km')
        data.values[:, data.channel_index('track_distance')] /= 1000
        profile = replace(profile, raw_channels=tuple(replace(c, unit='km') if c.semantic_name == 'track_distance'
                                                     else c for c in profile.raw_channels))
    book, agro, cells = build_book(data, profile, settings)
    path = tmp_path / 'formulas.xlsx'
    save_report_workbook(book, path)
    formulas, cached = load_workbook(path), load_workbook(path, data_only=True)
    try:
        expected = (agro.capacity.value, agro.rate.value, agro.mass_rate.value, agro.net_mass_rate.value)
        for metric_id, value in zip(IDS, expected):
            cell = formulas['Statistics'][cells[metric_id].coordinate]
            assert cell.data_type == 'f' and cell.value.startswith('=IFERROR(')
            assert Tokenizer(cell.value).items
            assert cached['Statistics'][cell.coordinate].value == pytest.approx(value, rel=1e-13)
            assert 'MAX(' in cell.value if metric_id == IDS[0] else 'SUMPRODUCT(' in cell.value
        assert 'Agro Mass Source' not in formulas
        np.testing.assert_allclose([cached['Metadata'][f'E{r}'].value for r in range(5,count+5)], masses)
        assert formulas['Metadata']['E5'].value == ("='Metadata'!D5" if source == 'direct_mass' else "=-'Metadata'!D5/9.81")
        assert all(formulas['Metadata'].column_dimensions[c].hidden for c in ('D','E','F'))
        assert f'E{count+4}' in cells[IDS[0]].value
        assert 'MEDIAN(' in cells[IDS[2]].value and 'COUNT(' in cells[IDS[2]].value
        density = next(row[1] for row in formulas['Formula Support'] if str(row[0].value).startswith('Agro density'))
        assert density.value == 1.2 and density.coordinate in cells[IDS[1]].value.replace('$', '')
        assert agro.capacity.value == pytest.approx(713)
        assert agro.mass_rate.value == pytest.approx(630/300)
        for key, expected_value in (('payload_working_mass_rate_kg_per_m', -630/300),
                                    ('payload_working_mass_rate_kg_per_km', -1000*630/300),
                                    ('payload_working_volume_rate_L_per_m', -630/(300*1.2)),
                                    ('payload_net_mass_rate_kg_per_m', -630/300),
                                    ('payload_net_mass_rate_kg_per_km', -1000*630/300),
                                    ('payload_mass_increase_kg_per_m', 0),
                                    ('payload_mass_decrease_kg_per_m', -630/300),
                                    ('payload_net_volume_rate_L_per_m', -630/(300*1.2))):
            assert cells[key].data_type == 'f'
            assert cached['Statistics'][cells[key].coordinate].value == pytest.approx(expected_value)
        assert agro.net_mass_rate.value == pytest.approx(630/.317)
        assert agro.rate.value == pytest.approx(630/(1.2*300))
        assert formulas.calculation.calcMode == 'auto'
        assert formulas.calculation.fullCalcOnLoad and not formulas.calculation.forceFullCalc
    finally:
        formulas.close(); cached.close()


@pytest.mark.parametrize('problem', ('no_density', 'zero_distance', 'reversed_distance',
    'negative_distance', 'distance_jump', 'refill', 'mass_jump', 'negative_contents',
    'missing_force', 'zero_force', 'nan_force', 'wrong_unit', 'missing_distance'))
def test_unavailable_values_are_formulas_with_text_na_caches(tmp_path, problem):
    data = dataset_for('electric', np.arange(8))
    mass = np.linspace(100, 30, 8)
    settings = {'density_kg_per_L': 1.2, 'density_provenance': 'Synthetic fixture'}
    distance = data.values[:, data.channel_index('track_distance')]
    if problem == 'no_density':
        settings = {}
    elif problem == 'zero_distance':
        distance[:] = 7
    elif problem == 'reversed_distance':
        distance[3] = -1 + distance[2]
    elif problem == 'negative_distance':
        distance[:] -= 10
    elif problem == 'distance_jump':
        distance[:] = [0, 1, 2, 3, 4, 5, 1000, 1001]
    elif problem == 'refill':
        mass[3] = mass[2] + 3
    elif problem == 'mass_jump':
        mass[:] = [100, 99, 98, 97, 96, 95, 31, 30]
    elif problem == 'negative_contents':
        mass[-1] = -1
    elif problem == 'zero_force':
        mass[:] = 0
    elif problem == 'nan_force':
        mass[3] = np.nan
    data.values[:, data.channel_index('agrochemical_discharge_force')] = -9.81*mass
    if problem == 'missing_force':
        remove_channel(data, 'agrochemical_discharge_force')
    elif problem == 'missing_distance':
        remove_channel(data, 'track_distance')
    elif problem == 'wrong_unit':
        index = data.channel_index('agrochemical_discharge_force')
        data.channels[index] = replace(data.channels[index], unit='kg')
    book, agro, cells = build_book(data, profile_for('electric'), settings)
    path = tmp_path/'unavailable.xlsx'
    save_report_workbook(book, path)
    cached = load_workbook(path, data_only=True)
    try:
        for metric, metric_id in zip((agro.capacity, agro.rate, agro.mass_rate, agro.net_mass_rate), IDS):
            assert cells[metric_id].data_type == 'f'
            value = cached['Statistics'][cells[metric_id].coordinate].value
            assert value == ('N/A' if metric.value is None else pytest.approx(metric.value))
        assert agro.rate.value is None
        assert agro.mass_rate.value is None if problem != 'no_density' else agro.mass_rate.value is not None
        if problem in {'distance_jump', 'mass_jump'}:
            assert agro.net_mass_rate.value is None and 'discontinuity' in agro.net_mass_rate.reason
            assert cells[IDS[3]].value.count('MEDIAN(') == 2
        if problem == 'refill':
            assert book['Statistics'].cell(cells[IDS[3]].row, 2).data_type == 'f'
            assert cached['Statistics'].cell(cells[IDS[3]].row, 2).value.endswith('(mixed)')
    finally:
        cached.close()


@pytest.mark.parametrize('direct_mode', ('volume', 'flow', 'invalid_volume'))
def test_existing_volumetric_modes_keep_their_actual_source(direct_mode, tmp_path):
    data = dataset_for('electric', np.arange(7))
    data.values[:, data.channel_index('agrochemical_discharge_force')] = 0
    settings = {'agro_volume_source' if direct_mode != 'flow' else 'agro_flow_source': 'Spray source',
                'agro_volume_provenance' if direct_mode != 'flow' else 'agro_flow_provenance': 'Explicit synthetic source'}
    if direct_mode != 'invalid_volume':
        data.channels.append(_channel('spray', 'Spray source', 'L' if direct_mode == 'volume' else 'L/min', len(data.channels)+1))
        data.values = np.column_stack((data.values, np.linspace(0, 60, 7) if direct_mode == 'volume' else np.full(7, 600)))
    book, agro, cells = build_book(data, profile_for('electric'), settings)
    path = tmp_path/'volume.xlsx'
    save_report_workbook(book, path)
    cached = load_workbook(path, data_only=True)
    try:
        cell = cells[IDS[1]]
        assert cell.data_type == 'f'
        assert cached['Statistics'][cell.coordinate].value == ('N/A' if direct_mode == 'invalid_volume' else pytest.approx(.2))
        assert 'Agro Mass Source' not in cell.value
        assert agro.capacity.value is None
        assert agro.rate.label == 'Agro Volumetric Throughput'
        public_cell = cells['payload_volumetric_throughput_L_per_m']
        assert public_cell.value == '=' + cell.coordinate
        assert 'payload_net_volume_rate_L_per_m' not in cells
    finally:
        cached.close()


@pytest.mark.parametrize('kind', ('electric', 'hybrid', 'diesel'))
def test_generated_workbook_preserves_layout_metadata_and_value_formulas(tmp_path, kind):
    data = dataset_for(kind, np.arange(7))
    data.values[:, data.channel_index('agrochemical_discharge_force')] = -9.81*np.linspace(871, 57, 7)
    result = generate_profile_excel_report(csv_for(data, tmp_path/'Future_Carrier.csv'), profile_path(kind),
        tmp_path/'report', reporting_inputs={'density_kg_per_L': 1.2, 'density_provenance': 'Synthetic fluid'},
        selection=ProfileReportSelection(export_channels=('track_time',), plots=()))
    formulas, cached = load_workbook(result.report_path), load_workbook(result.report_path, data_only=True)
    try:
        rows = {row[0].value: row for row in formulas['Statistics'] if row[0].value in IDS}
        expected_formats = {row['metric_id']: row.get('number_format', 'General')
                            for row in reporting_metric_rows(result.statistics_result, result.report_metadata)}
        for metric in (result.statistics_result.reporting_agro.capacity, result.statistics_result.reporting_agro.rate,
                       result.statistics_result.reporting_agro.mass_rate, result.statistics_result.reporting_agro.net_mass_rate):
            cell = rows[metric.metric_id][2]
            assert cell.data_type == 'f' and cell.column == 3
            assert cached['Statistics'][cell.coordinate].value == pytest.approx(metric.value)
            assert cell.number_format == expected_formats[metric.metric_id]
            assert cell.border.left.style == 'thin'
        assert formulas['Formula Support'].sheet_state == 'hidden'
        metadata = {row[0]: row[1] for row in cached['Metadata'].values}
        assert json.loads(metadata['Agro reporting diagnostics']) == result.statistics_result.reporting_agro.to_dict()
        assert len(result.report_channels) == 1  # Selected mass is not in the visible raw export.
        assert 'Agro Mass Source' not in formulas
        assert result.workbook_structure['agro_source']['mass']['sheet'] == 'Metadata'
    finally:
        formulas.close(); cached.close()

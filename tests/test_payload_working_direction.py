"""Working-rate regression through profile routing, force inference and Excel."""
from dataclasses import replace
from itertools import islice
import os
from pathlib import Path

import numpy as np
from openpyxl import load_workbook
import pytest

from test_agro_excel_formulas import build_book
from conftest import REFERENCE_FILES_DIR, require_private_reference_file
from test_profile_math import _channel
from test_sergio_october_15 import dataset_for, profile_for, remove_channel
from vsm_postprocessing.agro_reporting import (
    WORK_PER_M, WORK_EXCURSION_KG, WORK_RECOVERY_S, calculate_reporting_kpis,
)
from vsm_postprocessing.excel_formulas import save_report_workbook
from vsm_postprocessing.profile_statistics import calculate_profile_statistics
from vsm_postprocessing.report_metadata import resolve_report_metadata


def diesel_run(mass, distance=None, time=None):
    time = np.arange(len(mass), dtype=float) if time is None else time
    data = dataset_for('diesel', time)
    data.values[:, data.channel_index('track_distance')] = 4*time if distance is None else distance
    data.values[:, data.channel_index('agrochemical_discharge_force')] = -9.81*np.asarray(mass)
    return data


def report(data):
    profile = replace(profile_for('diesel'), statistics=(), kpis=(), math_channels=())
    return calculate_reporting_kpis(calculate_profile_statistics(data, profile),
                                    resolve_report_metadata('Regression.csv', profile))


@pytest.mark.parametrize('direction', [-1, 1])
@pytest.mark.parametrize('step_s', [1., 0.5, 0.125])
@pytest.mark.parametrize('initial_kg', [18., 4000.])
def test_same_reversible_events_at_different_cadences_and_loads(direction, step_s, initial_kg):
    knots = [0., 2., 4., 3., 4.5, 6., 5., 8.]
    time = np.arange(0, 7+step_s, step_s)
    mass = initial_kg + direction*np.interp(time, np.arange(8), knots)
    data = diesel_run(mass, time=time)
    force_before = data.values[:, data.channel_index('agrochemical_discharge_force')].copy()
    agro = report(data)
    assert agro.working_window['rate_kg_per_m'] == pytest.approx(direction*8/28)
    assert agro.working_window['direction'] == direction
    np.testing.assert_array_equal(agro.mass_values, -force_before/9.81)
    np.testing.assert_array_equal(data.values[:, data.channel_index('agrochemical_discharge_force')], force_before)


@pytest.mark.parametrize('direction', [-1, 1])
@pytest.mark.parametrize('progress,time', [
    ([0, 2, 1.5, 1.1, 0.7, 0.2, -0.3, 3], np.arange(8)/4),  # cumulative > 2 kg
    ([0, 3, 2.8, 2.6, 2.4, 2.2, 3.2], np.arange(7)),  # shallow but persistent
    ([0, 3, 2, 2.5, 2, 3.1], np.arange(6)),  # partial recovery keeps original clock
    ([0, 2, 1.8, 1.6], np.arange(4)/2),  # incomplete at end
    ([0, 5, 1, 6], np.arange(4)),  # immediate large refill or emptying
    ([0, 3, 2, 3], np.arange(4)),  # no evidence of resumed progress
    ([0, 3, 2, 2, 3.1], np.arange(5)/2),  # travelled plateau in excursion
    ([0, 0.1, -0.8, 0.2, -0.7, 0.3], np.arange(6)),  # oscillation overwhelms progress
    ([0, 1, 0, 1.5, 0.5, 2], np.arange(6)),  # reverse total equals net progress
])
def test_mixed_direction_rejected_across_full_run(direction, progress, time):
    data = diesel_run(100+direction*np.array(progress), distance=600*np.arange(len(time)), time=time)
    assert 'Mixed payload changes' in report(data).working_window['reason']


@pytest.mark.parametrize('depth,elapsed,valid', [
    (WORK_EXCURSION_KG, WORK_RECOVERY_S, True),
    (WORK_EXCURSION_KG + 1e-6, WORK_RECOVERY_S, False),
    (WORK_EXCURSION_KG, WORK_RECOVERY_S + 1e-6, False),
])
def test_inclusive_physical_bounds(depth, elapsed, valid):
    time = np.array([0., 1., 2., 1.+elapsed])
    window = report(diesel_run([0, 4, 4-depth, 5], time=time)).working_window
    assert ('rate_kg_per_m' in window) == valid


@pytest.mark.parametrize('mass,distance,expected', [
    ([50, 45, 40, 35], [0, 400, 800, 1200], -12.5/1000),
    ([35, 40, 45, 50], [0, 400, 800, 1200], 12.5/1000),
    ([50, 45, 46, 44, 40], [0, 900, 1100, 1300, 1500], -4.5/1000),
    ([50, 45, 40, 41, 39], [0, 600, 1200, 1400, 1500], -(5+5*2/3)/1000),
    ([50, 50, 50], [0, 50, 100], None),
    ([50, 40, 30], [33, 33, 33], None),
    ([50, np.nan, 40], [0, 3, 9], None),
    ([50, np.inf, 40], [0, 3, 9], None),
    ([50, 45, 46, 44], [0, 4, 4, 8], None),
    ([50, 49.5, 51, 49], [0, 750, 1000, 1250], None),  # opposite sign at raw endpoint
])
def test_raw_endpoint_and_existing_validation(mass, distance, expected):
    value = report(diesel_run(mass, distance)).working_window.get('rate_kg_per_m')
    if expected is None:
        assert value is None
    else:
        assert value == pytest.approx(expected)


def test_missing_force():
    data = diesel_run([50, 48, 47])
    remove_channel(data, 'agrochemical_discharge_force')
    assert 'missing' in report(data).working_window['reason']


def test_direct_mass_retains_strict_direction_validation():
    mass = [50, 45, 46, 44]
    data = diesel_run(mass)
    data.channels.append(_channel('direct_mass', 'Tank contents', 'kg', len(data.channels)+1))
    data.values = np.column_stack((data.values, mass))
    _, agro, _ = build_book(data, profile_for('diesel'), {
        'agro_mass_source_policy': 'direct_mass', 'agro_mass_source': 'Tank contents',
        'agro_mass_source_provenance': 'Explicit simulation mass fixture',
    })
    assert 'Mixed payload changes' in agro.working_window['reason']


def test_reported_four_masses_in_synthetic_diesel_export(tmp_path):
    # Only the four mass readings are from the incident description. Neither
    # the leading samples nor these time/distance coordinates are client data.
    mass = [255, 253.4, 252, 250.7, 249.1203, 250.5301, 249.0907, 247.7288]
    distance = 3.5*np.arange(len(mass))
    data = diesel_run(mass, distance)
    book, agro, cells = build_book(data, profile_for('diesel'))
    expected = (mass[-1]-mass[0])/distance[-1]
    assert agro.working_window['rate_kg_per_m'] == pytest.approx(expected)
    assert agro.working_window['reason'] == ''
    path = tmp_path/'incident-excerpt.xlsx'
    assert cells[WORK_PER_M].data_type == 'f'
    save_report_workbook(book, path)
    cached = load_workbook(path, data_only=True)
    try:
        assert cached['Statistics'][cells[WORK_PER_M].coordinate].value == pytest.approx(expected)
        np.testing.assert_allclose([row[0] for row in cached['Metadata'].iter_rows(
            min_row=5, max_row=4+len(mass), min_col=5, max_col=5, values_only=True)], mass)
    finally:
        cached.close()


@pytest.mark.private_reference
def test_original_diesel_workbook_working_rate():
    filename = 'Full_Size_Sprayer_8500Kg_Diesel_UoL_DC_15kph_DriverPC_20pcGrad_FL-RL_Rough.xlsx'
    path = Path(os.environ.get('VSM_TEST_PAYLOAD_WORKBOOK', REFERENCE_FILES_DIR/filename))
    require_private_reference_file(path, 'original Diesel 15 kph workbook')
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        assert book['Statistics']['C72'].value == 'N/A'
        assert 'Mixed payload changes' in book['Statistics']['G72'].value
        meta = book['Metadata']
        assert 'HitchRear_Force_Z_VehicleCoordinates' in meta['D1'].value
        mass = np.array([row[0] for row in meta.iter_rows(min_row=5, min_col=5, max_col=5,
                                                         values_only=True)])
        rows = book.worksheets[0].iter_rows(min_row=3, values_only=True)
        headers = next(rows)
        units = next(rows)
        cols = [headers.index(name) for name in ('Time', 'Distance', 'Rear Hitch Vertical Force')]
        assert [units[i] for i in cols] == ['s', 'm', 'N']
        time, distance, force = np.array([[row[i] for i in cols] for row in islice(rows, len(mass))]).T
    finally:
        book.close()
    np.testing.assert_allclose(-force/9.81, mass, rtol=2e-15, atol=0)
    assert len(mass) == 3004
    steps = np.diff(mass)
    assert (sum(steps < 0), sum(steps == 0), sum(steps > 0)) == (2920, 82, 1)
    # Independent interpolation on the two original samples surrounding 1 km.
    hi = np.flatnonzero(distance > 1000)[0]
    frac = (1000-distance[hi-1])/(distance[hi]-distance[hi-1])
    endpoint = mass[hi-1] + frac*(mass[hi]-mass[hi-1])
    expected = (endpoint-mass[0])/1000
    data = diesel_run(mass, distance, time)
    data.values[:, data.channel_index('agrochemical_discharge_force')] = force
    agro = report(data)
    assert agro.working_window['rate_kg_per_m'] == pytest.approx(expected, abs=1e-12, rel=0)
    assert agro.working_window['direction'] == -1
    assert agro.working_window['recovered_excursions'] == 1
    assert agro.working_window['reason'] == ''
    assert not any('refill' in w.lower() for w in agro.trace['warnings'])
    assert agro.net_payload_change_per_m == pytest.approx((mass[-1]-mass[0])/(distance[-1]-distance[0]))

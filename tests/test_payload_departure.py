"""Observed stationary changes, moving work and live Office parity at departure."""
import hashlib
import json
import os
from pathlib import Path
import subprocess

import numpy as np
from openpyxl import load_workbook
from pptx import Presentation
import pytest

from conftest import REFERENCE_FILES_DIR, require_private_reference_file
from test_agro_excel_formulas import build_book
from test_payload_working_direction import diesel_run, report
from test_profile_math import _channel
from test_sergio_october_15 import profile_for
from vsm_postprocessing.agro_reporting import (DEPARTURE_PROGRESS, DEPARTURE_QUALIFICATION, DEPARTURE_WORK_UNCONFIRMED,
                                              WORK_PER_KM, WORK_PER_M, WORK_VOLUME)
from vsm_postprocessing.excel_formulas import save_report_workbook
from vsm_postprocessing.ui_config import generate_reporting_profile_engineering_report


@pytest.mark.parametrize('direction', [-1, 1])
@pytest.mark.parametrize('initial,amplitude', [(0.01, 0.01), (4000., 1.), (100000., 1.)])
@pytest.mark.parametrize('time', [np.arange(7.), np.arange(25)/4, np.array([0., .7, 1., 2., 2.8, 3., 3.8, 4., 5., 6.])])
def test_departure_is_an_observed_event_at_different_scales_and_cadences(direction, initial, amplitude, time):
    progress = np.interp(time, np.arange(7), [0, -.05, -.07, -.03, .01, .2, .4])
    mass = initial + direction*amplitude*progress
    data = diesel_run(mass, 10 + 3*np.maximum(time-3, 0), time)
    agro = report(data)
    window = agro.working_window
    assert window['direction'] == direction
    assert window['departure_excursion']['depth_kg'] == pytest.approx(.07*amplitude)
    assert window['distance_m'] == 9
    assert window['rate_kg_per_m'] == pytest.approx(direction*amplitude*.43/9)
    assert agro.net_payload_change_per_m == pytest.approx(direction*amplitude*.4/9)
    assert agro.trace['mass_source']['direction'] == 'mixed'
    assert agro.mass_rate.value is None
    np.testing.assert_array_equal(agro.mass_values, -data.values[:, data.channel_index('agrochemical_discharge_force')]/9.81)


@pytest.mark.parametrize('sign', [-1, 1])
@pytest.mark.parametrize('quantity', ['depth', 'outward_seconds', 'return_seconds'])
@pytest.mark.parametrize('offset,accepted', [(-1e-6, True), (0., True), (1e-6, False)])
def test_each_departure_bound(sign, quantity, offset, accepted):
    depth = 2 + (offset if quantity == 'depth' else 0)
    turn = 22 + (offset if quantity == 'outward_seconds' else 0)
    crossed = turn + 2 + (offset if quantity == 'return_seconds' else 0)
    mass = 104.385 + sign*np.array([0, 0, -depth, 1, 4])
    # A stationary hold before the transfer does not consume either leg's time.
    w = report(diesel_run(mass, [7, 7, 7, 11, 15], np.array([0, 20, turn, crossed, crossed+1]))).working_window
    if accepted:
        assert w['rate_kg_per_m'] == pytest.approx(sign*(4+depth)/8)
    else:
        assert 'rate_kg_per_m' not in w
        assert 'Mixed' in w['reason']


@pytest.mark.parametrize('progress,distance', [
    ([0, -.1, -.1, -.2, .05, .6], [0, 0, 0, 0, 1, 2]),  # separate outward changes
    ([0, -.2, -.1, -.1, .05, .6], [0, 0, 0, 0, 1, 2]),  # return plateau
    ([0, -.2, -.1, -.15, .05, .6], [0, 0, 0, 0, 1, 2]),  # multiple turns at rest
    ([0, -.2, .05, .3, .6], [0, 0, 0, 1, 2]),  # recovery entirely stationary
    ([0, -.2, -.15, -.1, .05, .6], [0, 0, .1, .1, 1, 2]),  # interrupted departure
    ([0, -.2, -.1, 0], [0, 0, 1, 2]),  # equality only
    ([0, -.2, -.1], [0, 0, 1]),  # run ends during return
    ([0, -.1, -.2, .2, .8], [0, 0, .1, 1, 2]),  # outward displacement includes travel
    ([0, -.2, .2, .8, .75], [0, 0, 1, 2, 3]),  # unresolved tail
])
def test_unresolved_or_mixed_departure_remains_unavailable(progress, distance):
    w = report(diesel_run(20+np.array(progress), distance, np.arange(len(progress))*.25)).working_window
    assert 'rate_kg_per_m' not in w and w['reason']


@pytest.mark.parametrize('delta,valid', [(-1e-6, False), (0, False), (1e-6, True)])
def test_first_working_segment_must_resolve_departure_depth(delta, valid):
    mass = 20 + np.array([0, -1, -.9, .1+delta, .1+delta, 3])
    w = report(diesel_run(mass, [0, 0, 0, 1, 2, 3], np.arange(len(mass))*.5)).working_window
    if valid:
        assert w['rate_kg_per_m'] == pytest.approx(1+delta)
    else:
        assert w['reason'] == DEPARTURE_PROGRESS


def test_subthreshold_increments_cannot_hide_a_stationary_transfer():
    time = np.linspace(0, 4, 401)
    progress = np.interp(time, [0, 1.5, 3, 4], [0, -2.25, 1, 3])
    data = diesel_run(10+progress, np.maximum(time-1.5, 0), time)
    assert np.max(np.abs(np.diff(progress))) < .03
    assert 'Mixed' in report(data).working_window['reason']


@pytest.mark.parametrize('sign', [-1, 1])
@pytest.mark.parametrize('crossing,additional_travel_gain', [(.1, 0), (.1, .2), (.7, 0)])
def test_stationary_transfer_cannot_establish_moving_work(sign, crossing, additional_travel_gain):
    mass = 100 + sign*np.array([0, -.5, crossing, crossing + additional_travel_gain, crossing + 1])
    stopped = report(diesel_run(mass, [0, 0, 1, 3, 3]))
    moving = report(diesel_run(mass, [0, 0, 1, 3, 5]))
    assert stopped.working_window['reason'] == DEPARTURE_WORK_UNCONFIRMED
    assert 'rate_kg_per_m' not in stopped.working_window
    assert stopped.net_payload_change_per_m == pytest.approx((mass[-1]-mass[0])/3)
    span = 5 if additional_travel_gain else 1
    end = -1 if additional_travel_gain else 2
    assert moving.working_window['rate_kg_per_m'] == pytest.approx((mass[end]-mass[1])/span)


def test_departure_and_later_moving_excursions_share_group_evidence():
    # Two secondary reversals before separation accumulate with the initial change.
    progress = [0, -.6, .1, .4, .2, .5, .3, .8]
    d = [0, 0, 1, 2, 3, 4, 5, 6]
    w = report(diesel_run(20+np.array(progress), d, np.arange(8)*.25)).working_window
    assert w['excursion_evidence']['largest_group_opposition_kg'] == pytest.approx(1)
    assert 'net working progress' in w['reason']
    progress[-1] = 2
    w = report(diesel_run(20+np.array(progress), d, np.arange(8)*.25)).working_window
    assert w['rate_kg_per_m'] == pytest.approx(2.6/6)
    assert w['recovered_excursions'] == 2


@pytest.mark.parametrize('sign', [-1, 1])
def test_first_kilometre_and_full_route_are_different_estimands(sign):
    # 1,000 kg in 2 km, 500 m connecting road. First kilometre transfers 500 kg.
    mass = 1000 + sign*np.array([0, 250, 750, 1000, 1000])
    w = report(diesel_run(mass, [200, 700, 1700, 2200, 2700]))
    assert w.working_window['distance_m'] == 1000
    assert w.working_window['mass_change_kg'] == pytest.approx(sign*500.)
    assert w.working_window['rate_kg_per_m'] == pytest.approx(sign*.5)
    assert w.net_payload_change_per_m == pytest.approx(sign*.4)


@pytest.mark.parametrize('mass,distance,working,route', [
    ([0, 0, 2, 4], [0, 5, 10, 15], .4, 4/15),          # initially empty, later moving load
    ([4, 2, 0, 0], [0, 5, 10, 15], -.4, -4/15),        # ends empty, connecting road
    ([0, 2, 4, 4], [0, 0, 0, 5], None, .8),             # genuine loading at rest
    ([4, 2, 0, 0], [0, 0, 0, 5], None, -.8),            # genuine unloading at rest
    ([1, 2, 3], [0, 0, 0], None, None),                  # undefined denominator
    ([3, 3, 3], [0, 3, 6], None, 0),                     # no work, measured zero route change
    ([10, 9, 8, 8, 7, 6], [0, 3, 6, 9, 13, 17], -2/6, -4/17),  # resolved integer steps
    ([4, 5, 4, 5, 4, 5, 4], list(range(7)), None, 0),    # persistent oscillation
    ([4, 4, 8, 4, 4], list(range(5)), None, 0),          # isolated spike
])
def test_observed_route_and_work_availability(mass, distance, working, route):
    a = report(diesel_run(mass, distance))
    for actual, expected in [(a.working_window.get('rate_kg_per_m'),working), (a.net_payload_change_per_m,route)]:
        if expected is None:
            assert actual is None
        else:
            assert actual == pytest.approx(expected)


def test_scheduled_small_opposite_transfer_on_direct_mass_keeps_its_sign():
    mass = [4, 4.05, 4.07, 4.03, 3.99, 3.8, 3.6]
    data = diesel_run(mass, [0, 0, 0, 0, 1, 3, 7])
    data.channels.append(_channel('direct_mass','Tank contents','kg',len(data.channels)+1))
    data.values = np.column_stack((data.values, mass))
    _, a, _ = build_book(data, profile_for('diesel'), {
        'agro_mass_source_policy':'direct_mass', 'agro_mass_source':'Tank contents',
        'agro_mass_source_provenance':'Synthetic scheduled transfer'})
    assert 'Mixed' in a.working_window['reason']
    assert a.net_payload_change_per_m == pytest.approx(-.4/7)


@pytest.mark.private_reference
def test_sergio_8830_csv_through_both_office_reports(tmp_path):
    name = 'RoboSprayer_8830Kg_Electric_03_UoL_DC_15kph_DriverPC_20pcGrad_FL-RL_Rough.csv'
    source = Path(os.environ.get('VSM_TEST_8830_CSV', REFERENCE_FILES_DIR/name))
    require_private_reference_file(source, 'reported 8,830 kg Electric 15 kph simulation')
    assert hashlib.sha256(source.read_bytes()).hexdigest() == 'b2ffae3aa04a3094a5014e63ed15031f1160095dad8c2798cfd8667fc744e3ac'
    result = generate_reporting_profile_engineering_report(source,
        'config/report_profiles/sergio_2026_10/robosprayer_electric.yaml', tmp_path)
    wb = load_workbook(result.report_path, read_only=True, data_only=True)
    try:
        rows = {r[0]:r for r in wb['Statistics'].values}
        # Independent decimal interpolation on the two samples bracketing 1,000 m.
        assert rows[WORK_PER_KM][2] == pytest.approx(-381.21471165896346, abs=1e-9, rel=0)
        assert rows[WORK_PER_M][2] == pytest.approx(-.38121471165896346, abs=1e-12, rel=0)
        assert rows['payload_max_observed_kg'][2] == pytest.approx(3998.72579001019)
        assert rows['payload_mass_increase_kg_per_m'][2] == pytest.approx(.071355759429154/10742.4)
        assert rows['payload_mass_decrease_kg_per_m'][2] == pytest.approx(-3958.81936799185/10742.4)
        assert rows[WORK_VOLUME][2] == 'N/A' and 'density' in rows[WORK_VOLUME][6]
        assert 'physical cause is unverified' in rows[WORK_PER_M][6]
        assert rows['battery_autonomy_85_h'][2] == pytest.approx(5.433183136362221)
    finally:
        wb.close()
    slides = [[s.text for s in slide.shapes if s.has_text_frame] for slide in Presentation(result.presentation_path).slides]
    assert any('PAYLOAD LOADING/UNLOADING RATE' in labels and '-381.21 kg/km' in labels for labels in slides)
    assert any(DEPARTURE_QUALIFICATION in label for labels in slides for label in labels)


@pytest.mark.skipif(os.environ.get('VSM_TEST_NATIVE_EXCEL') != '1', reason='Opt-in desktop Excel parity test')
def test_live_departure_edits_reclassify_and_convert(tmp_path):
    d = [0, 0, 0, 0, 1, 3, 7]
    progress = np.array([0, -.05, -.07, -.03, .01, .2, .4])
    book, _, cells = build_book(diesel_run(20+progress, d), profile_for('diesel'),
        {'density_kg_per_L': 1.25, 'density_provenance': 'Synthetic material'})
    workbook = tmp_path/'departure.xlsx'
    save_report_workbook(book, workbook)

    def expected(rate):
        scales = {WORK_PER_M:1, WORK_PER_KM:1000, WORK_VOLUME:1/1.25}
        values = {key:dict(type='f', value_cell=cells[key].coordinate,
                           cached_value='N/A' if rate is None else rate*scale) for key,scale in scales.items()}
        values['status'] = dict(type='f', value_cell=f'E{cells[WORK_PER_M].row}',
                                cached_value='unavailable' if rate is None else 'inferred')
        values['volume_status'] = dict(type='f', value_cell=f'E{cells[WORK_VOLUME].row}',
                                       cached_value='unavailable' if rate is None else 'inferred')
        return values

    edits = []
    for label, series, rate in [('mirror', 20-progress, -.43/7),
                                ('unclosed', 20+np.array([0, -.05, -.07, -.03, -.02, -.015, -.01]), None),
                                ('outward plateau', 20+np.array([0, -.05, -.05, -.07, .01, .2, .4]), None),
                                ('restore', 20+progress, .43/7)]:
        edits.append(dict(name=label, metrics=expected(rate), edits=[
            dict(sheet='Metadata', cell=f'D{i}', value=float(-9.81*m)) for i,m in enumerate(series, 5)]))
    for depth, rate in [(2-1e-6, 4/7), (2., 4/7), (2+1e-6, None)]:
        mass = 20 + np.array([0, -.8, -depth, -1, .1, 1, 3])
        edits.append(dict(name=f'{depth} kg', metrics=expected(rate), edits=[
            dict(sheet='Metadata', cell=f'D{i}', value=float(-9.81*m)) for i,m in enumerate(mass, 5)]))
    for sign in (-1, 1):
        mass = 20 + sign*np.array([0, -.05, -.07, -.03, .06, .06, .4])
        metrics = expected(None)
        metrics['reason'] = dict(type='f', value_cell=f'G{cells[WORK_PER_M].row}', cached_value=DEPARTURE_WORK_UNCONFIRMED)
        edits.append(dict(name=f'{sign} transfer at rest', metrics=metrics, edits=[
            *[dict(sheet='Metadata', cell=f'D{i}', value=float(-9.81*m)) for i,m in enumerate(mass, 5)],
            dict(sheet='Metadata', cell='F11', value=3)]))
        edits.append(dict(name=f'{sign} same transfer while moving', metrics=expected(sign*.09),
                          edits=[dict(sheet='Metadata', cell='F11', value=7)]))
    density_row = next(c.row for c in book['Formula Support']['A'] if str(c.value).startswith('Agro density'))
    volume_row = cells[WORK_VOLUME].row
    edits.append(dict(name='restore mass and clear density',
                      edits=[*edits[0]['edits'], dict(sheet='Formula Support', cell=f'B{density_row}', value=None)],
                      metrics={
                          'rate': dict(type='f', value_cell=cells[WORK_PER_M].coordinate, cached_value=-.43/7),
                          'volume': dict(type='f', value_cell=cells[WORK_VOLUME].coordinate, cached_value='N/A'),
                          'status': dict(type='f', value_cell=f'E{volume_row}', cached_value='unavailable'),
                          'reason': dict(type='f', value_cell=f'G{volume_row}', cached_value='Material density required (kg/L).'),
                      }))
    audit = tmp_path/'audit.json'
    audit.write_text(json.dumps([dict(case='departure',workbook=str(workbook),metrics=expected(.43/7),mutations=edits)]))
    subprocess.run(['powershell.exe','-NoProfile','-ExecutionPolicy','Bypass','-File',
                    'scripts/validate_agro_statistics_formulas_excel.ps1','-AuditPath',str(audit)],check=True)

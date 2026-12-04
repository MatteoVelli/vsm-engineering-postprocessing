"""Second-stage physical-time, provenance and live Excel regression cases."""
import json
import os
from pathlib import Path
import subprocess

import numpy as np
from openpyxl import load_workbook
import pytest

from conftest import require_private_reference_file
from test_agro_excel_formulas import build_book
from test_payload_working_direction import diesel_run, report
from test_sergio_october_15 import profile_for, remove_channel
from vsm_postprocessing.agro_reporting import WORK_PER_M, _working_clock_and_reset
from vsm_postprocessing.errors import DataValidationError
from vsm_postprocessing.excel_formulas import save_report_workbook


def independent_events(count):
    # Each 1 kg reversal closes within 2 s. Two more seconds of moving,
    # forward progress separate it from the next reversal.
    progress = [0., .9]
    for _ in range(count):
        peak = progress[-1]
        progress.extend([peak-1, peak+.05, peak+.10, peak+.15])
    return np.array(progress)


@pytest.mark.parametrize('load', [100, 500, 1000, 4000, 10000])
@pytest.mark.parametrize('sign', [-1, 1])
@pytest.mark.parametrize('count', [8, 500])
def test_independent_events_do_not_use_a_lifetime_reverse_budget(load, sign, count):
    mass = load + sign*independent_events(count)
    data = diesel_run(mass)
    original = data.values.copy()
    agro = report(data)
    w = agro.working_window
    assert w['recovered_excursions'] == count
    e = w['excursion_evidence']
    assert e['largest_group_opposition_kg'] == pytest.approx(1)
    assert e['max_depth_kg'] == pytest.approx(1)
    assert e['deepest_event']['recovery_confirmed']
    assert e['max_observed_duration_s'] == 2
    distance = original[:, data.channel_index('track_distance')]
    end = min(distance[-1], 1000)
    assert w['rate_kg_per_m'] == pytest.approx((np.interp(end, distance, mass)-mass[0])/end)
    assert agro.net_payload_change_per_m == pytest.approx((mass[-1]-mass[0])/distance[-1])
    np.testing.assert_array_equal(original, data.values)


def sampled_event(t, sign):
    progress = np.interp(t, [0, 2, 3, 4, 5, 6], [0, 3, 3.8, 2.4, 4.2, 5])
    return diesel_run(1000 + sign*progress, time=np.array(t))


@pytest.mark.parametrize('sign', [-1, 1])
@pytest.mark.parametrize('hz', [.5, 1, 2, 10, 100])
def test_same_physical_event_at_five_cadences(sign, hz):
    data = sampled_event(np.arange(int(6*hz)+1)/hz, sign)
    w = report(data).working_window
    if hz == .5:
        assert 'within the time limit' in w['reason']
        assert not w['excursion_evidence']['unresolved_event']['recovery_confirmed']
    else:
        assert w['rate_kg_per_m'] == pytest.approx(sign*5/24)
        assert w['recovered_excursions'] == 1


@pytest.mark.parametrize('sign', [-1, 1])
def test_irregular_sampling_confirms_observed_recovery(sign):
    w = report(sampled_event([0, .6, 2, 2.7, 3, 3.4, 4, 4.81, 5, 6], sign)).working_window
    e = w['excursion_evidence']['deepest_event']
    assert (e['start_time_s'], e['peak_time_s'], e['end_time_s']) == (3, 4, 4.81)
    assert e['start_mass_kg'] == pytest.approx(1000+sign*3.8)
    assert e['depth_kg'] == pytest.approx(1.4)
    assert e['elapsed_s'] == pytest.approx(1.81)
    assert sign*e['end_minus_start_kg'] > 0


@pytest.mark.parametrize('separation,valid', [(2-1e-6, False), (2., True), (2+1e-6, True)])
@pytest.mark.parametrize('sign', [-1, 1])
def test_observed_gap_between_recovered_events(separation, valid, sign):
    p = independent_events(8)
    dt = np.ones(len(p)-1)
    # Recovery is at sample 3, 7, ... . The next anchor is two intervals later.
    dt[3::4] = separation/2
    dt[4::4] = separation/2
    time = np.r_[0, np.cumsum(dt)]
    w = report(diesel_run(500+sign*p, time=time)).working_window
    assert w['excursion_evidence']['recovered'] == 8
    assert w['excursion_evidence']['largest_group_opposition_kg'] == pytest.approx(1 if valid else 8)
    assert ('rate_kg_per_m' in w) == valid


@pytest.mark.parametrize('fault', ['duplicate', 'backwards', 'nan', 'missing', 'large_gap'])
def test_clock_fault_during_recovery(fault):
    data = diesel_run([100, 102, 104, 103, 105, 107, 109, 111])
    clock = data.values[:, data.channel_index('track_time')]
    if fault == 'missing':
        remove_channel(data, 'track_time')
    elif fault == 'large_gap':
        clock[4:] += 30
    else:
        clock[4] = {'nan': np.nan, 'duplicate': 3, 'backwards': 2.9}[fault]
    diagnostic, _ = _working_clock_and_reset(None if fault == 'missing' else clock, 's', data)
    assert 'clock' in diagnostic
    if fault == 'large_gap':
        assert report(data).working_window == {'reason': diagnostic}
    else:
        # Diesel input validation rejects these before reporting starts.
        with pytest.raises(DataValidationError, match='Track_Time'):
            report(data)


@pytest.mark.parametrize('sign', [-1, 1])
@pytest.mark.parametrize('depth,span,valid', [
    (2-1e-6, 2-1e-6, True), (2, 2, True), (2+1e-6, 2, False), (2, 2+1e-6, False),
])
def test_physical_bounds_survive_force_conversion(sign, depth, span, valid):
    # At 104.385 kg force round-trip can exceed a nominal 2 kg by 1.4e-14 kg.
    mass = 104.385 + sign*np.array([-3, 0, -depth, 1])
    w = report(diesel_run(mass, time=np.array([9., 10., 11., 10+span]))).working_window
    assert ('rate_kg_per_m' in w) == valid


@pytest.mark.parametrize('progress,t,message', [
    ([0, 4, 3.5, 3.9, 3.2, 3.8, 2.6, 3.4, 1.9, 5], np.arange(10)/5, 'mass limit'),
    ([0, 4, 3.5, 3.5, 3, 2.5, 5], np.arange(7)/4, 'plateau'),
    ([0, 4, 3, 5, 6, 1, 8], np.arange(7)/2, 'mass limit'),
    ([0, 3, 5, 4.9], np.arange(4), 'run ended'),
    ([0, 3, 5, 4, 5+1e-11], np.arange(5)/2, 'run ended'),
])
@pytest.mark.parametrize('sign', [-1, 1])
def test_rejection_retains_first_event_evidence(progress, t, message, sign):
    w = report(diesel_run(500 + sign*np.array(progress), time=t)).working_window
    assert message in w['reason']
    e = w['excursion_evidence']['unresolved_event']
    assert not e['recovery_confirmed']
    assert e['elapsed_s'] == pytest.approx(e['end_time_s']-e['start_time_s'])
    assert e['depth_kg'] > 0


@pytest.mark.private_reference
def test_corrected_sergio_workbook_and_original_samples():
    name = 'Full_Size_Sprayer_8500Kg_Diesel_UoL_DC_15kph_DriverPC_20pcGrad_FL-RL_Rough.xlsx'
    path = Path(os.environ.get('VSM_TEST_CORRECTED_PAYLOAD_WORKBOOK',
                              Path('outputs/payload_rate_audit_dec03/corrected') / name))
    require_private_reference_file(path, 'previously corrected private 15 kph workbook')
    book = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = book.worksheets[0]
        rows = sheet.iter_rows(min_row=3, max_row=3008, values_only=True)
        headers = next(rows)
        next(rows)
        cols = [headers.index(k) for k in ('Time', 'Distance', 'Rear Hitch Vertical Force')]
        t, d, f = np.array([[r[c] for c in cols] for r in rows]).T
        data = diesel_run(-f/9.81, d, t)
        data.values[:, data.channel_index('agrochemical_discharge_force')] = f
        agro = report(data)
        rate = agro.working_window['rate_kg_per_m']
        for cell, value, reference, half_digit in [
                ('C72', rate, -.381411436584, 5e-13), ('C73', rate*1000, -381.411436584, 5e-10),
                ('C77', agro.net_payload_change_per_m, -.363390585995, 5e-13)]:
            assert value == pytest.approx(book['Statistics'][cell].value, abs=1e-12, rel=0)
            assert value == pytest.approx(reference, abs=half_digit, rel=0)
        event = agro.working_window['excursion_evidence']['deepest_event']
        assert (event['start_time_s'], event['peak_time_s'], event['end_time_s']) == (2996, 2997, 2998)
    finally:
        book.close()


@pytest.mark.skipif(os.environ.get('VSM_TEST_NATIVE_EXCEL') != '1',
                    reason='Opt-in desktop Excel parity test requires Windows and installed Excel')
def test_desktop_excel_reclassifies_edited_inferred_mass_and_reason(tmp_path):
    # Begin with a rejected run, then edit the source without regenerating the workbook.
    # Exercise fixed-size Excel ranges in both directions, including a change of sign.
    progress = independent_events(8)
    rejected = progress.copy()
    rejected[-1] = rejected[-2]-.5
    book, _, cells = build_book(diesel_run(500+rejected), profile_for('diesel'))
    path = tmp_path/'parity.xlsx'
    save_report_workbook(book, path)
    row = cells[WORK_PER_M].row

    def metrics(data):
        result = report(data).working_window
        value = result.get('rate_kg_per_m', 'N/A')
        expected = {'C': value, 'E': 'inferred' if value != 'N/A' else 'unavailable'}
        if value == 'N/A':
            expected['G'] = result['reason']
        return {key: dict(type='f', value_cell=f'{key}{row}', cached_value=v) for key, v in expected.items()}

    mutations = []
    for sign in (-1, 1):
        for label, series in [('independent', progress), ('unclosed', rejected),
                              ('too large', np.where(np.arange(len(progress)) == 2, -2., progress))]:
            mass = 500 + sign*series
            edits = [dict(sheet='Metadata', cell=f'D{i}', value=float(-9.81*m)) for i, m in enumerate(mass, 5)]
            mutations.append(dict(name=f'{sign} {label}', metrics=metrics(diesel_run(mass)), edits=edits))
    clock_col = next(c.column_letter for c in book['Formula Support'][3]
                     if c.value == 'Observed payload input: track_time')
    for sign in (-1, 1):
        for depth, duration in [(2-1e-6, 2-1e-6), (2, 2), (2+1e-6, 2), (2, 2+1e-6)]:
            series = np.r_[[-3, 0, -depth], np.arange(1, len(progress)-2)]
            mass = 104.385 + sign*series
            time = np.arange(len(series), dtype=float)
            time[2:4] = [1.73, 1+duration]
            edits = [dict(sheet='Metadata', cell=f'D{i}', value=float(-9.81*m)) for i, m in enumerate(mass, 5)]
            edits += [dict(sheet='Formula Support', cell=f'{clock_col}{i+5}', value=time[i]) for i in (2, 3)]
            data = diesel_run(mass, distance=4*np.arange(len(series)), time=time)
            mutations.append(dict(name=f'{sign} {depth}kg {duration}s', metrics=metrics(data), edits=edits))
    for label, bad_time in [('missing clock', None), ('duplicate clock', 1.)]:
        invalid = {'C': 'N/A', 'E': 'unavailable',
                   'G': 'A continuous, strictly increasing simulation clock is required.'}
        mutations.append(dict(name=label, edits=[dict(sheet='Formula Support', cell=f'{clock_col}7', value=bad_time)],
                              metrics={k: dict(type='f', value_cell=f'{k}{row}', cached_value=v)
                                       for k, v in invalid.items()}))
    audit = tmp_path/'audit.json'
    audit.write_text(json.dumps([dict(case='parity', workbook=str(path),
                                      metrics=metrics(diesel_run(500+rejected)), mutations=mutations)]))
    subprocess.run(['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
                    'scripts/validate_agro_statistics_formulas_excel.ps1', '-AuditPath', str(audit)], check=True)

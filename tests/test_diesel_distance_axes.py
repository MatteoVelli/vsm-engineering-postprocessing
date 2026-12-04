"""Distance policy, numerical invariants and actual Excel/PowerPoint bindings."""
from dataclasses import replace
from pathlib import Path

import numpy as np
import pytest
from openpyxl import load_workbook
from openpyxl.utils.cell import range_to_tuple
from pptx import Presentation

from test_diesel_profile import PROFILE_PATH, _source
from vsm_postprocessing.diesel_plot_axes import (
    DISTANCE_AXIS, diesel_plot_axis, reporting_distance, resolve_diesel_plot_axes,
)
from vsm_postprocessing.errors import DataValidationError
from vsm_postprocessing.report_profile import load_reporting_profile


@pytest.mark.parametrize('title,time_based', [
    ('Engine Power', False), ('Speed Vs Time', True), ('Fuel Consumption Vs Distance', False),
    ('Fuel Consumption Vs Time', True), ('Remaining Agrochemical Mass Vs Time', True),
    ('Speed VS TIME', True), ('Fuel vs. time', True), ('Mass vs-time', True),
    ('Speed Vs - Time', True), ('Speed vS\u2011tImE', True),
    ('Speed versus Timesteps', False), ('Speed Vs Timer', False), ('Speed Vs Timezone', False),
    ('Speed Vs Runtime', False), ('Speed EVs Time', False), ('Engine Speed', False),
    ('Engine Power - Time Based', True), ('TIME BASED', True), ('time-based', True),
    ('Time - Based', True), ('tImE\u2011bAsEd', True), ('Time\u2013Based', True),
    ('Runtime Based', False), ('Time Basedness', False),
])
def test_title_policy_preserves_signals_and_title(title, time_based):
    original = load_reporting_profile(PROFILE_PATH).plots[0]
    original = replace(original, title=title, x='time_minutes',
                       series=tuple(replace(s, x='time_minutes') for s in original.series))
    actual = diesel_plot_axis(original)
    name = 'track_time' if time_based else DISTANCE_AXIS
    assert actual.x == name
    assert actual.x_label == ('Time [s]' if time_based else 'Distance [km]')
    assert actual.title == original.title
    assert actual.series == tuple(replace(s, x=name) for s in original.series)
    assert replace(actual, x=original.x, x_label=original.x_label, series=original.series) == original


def test_engineering_maps_keep_their_paired_rpm_sources():
    profile = load_reporting_profile('config/report_profiles/sergio_2026_10/full_size_sprayer_diesel.yaml')
    maps = [p for p in profile.plots if p.report_group == 'torque_maps']
    assert len(maps) == 2
    for plot in maps:
        assert diesel_plot_axis(plot) is plot
    # A line-based engineering relationship also remains an engineering chart.
    plot = replace(maps[0], report_group=None, render_mode='line')
    assert diesel_plot_axis(plot) is plot


@pytest.mark.parametrize('powertrain', ['electric', 'hybrid'])
def test_other_powertrains_are_unchanged_even_with_time_based_title(powertrain):
    profile = load_reporting_profile(f'config/report_profiles/sergio_2026_10/robosprayer_{powertrain}.yaml')
    channels, values = {}, {}
    assert resolve_diesel_plot_axes(profile, channels, values, 3) is profile
    assert channels == values == {}


def distance(time, counter, **kwargs):
    return reporting_distance(time, counter, **{'time_unit':'s', 'distance_unit':'m',
                                               'sample_count':len(time), **kwargs})


def test_nonuniform_samples_stationary_periods_and_interval_offset():
    # A travelled-distance counter grows during reverse as well as forward motion.
    # Sample speeds could be [0, 0, -3.6, -3.6, 0]; sign never subtracts travel.
    time = np.array([10., 11., 13., 17., 18.])
    counter = np.array([1200., 1200., 1201., 1205., 1205.5])
    saved = counter.copy()
    np.testing.assert_allclose(distance(time, counter), [0, 0, .001, .005, .0055])
    np.testing.assert_array_equal(counter, saved)
    np.testing.assert_array_equal(distance(time, np.full(5, 1200.)), np.zeros(5))
    np.testing.assert_allclose(distance(time[2:], counter[2:]), [0, .004, .0045])


@pytest.mark.parametrize('time,counter,options,message', [
    ([0, 1], None, {}, 'requires Track_Time'),
    ([0, 1], [0, 1], {'distance_unit':'km'}, r'Track_Distance \[m\]'),
    ([0, 1], [0, 1], {'time_unit':'min'}, r'Track_Time \[s\]'),
    ([0, 1], [0], {}, 'aligned'),
    ([0], [0], {}, 'aligned'),
    ([0, 1], [[0, 1]], {}, 'aligned'),
    ([0, 1], [0, float('nan')], {}, 'non-finite'),
    ([0, float('inf')], [0, 1], {}, 'non-finite'),
    ([1, 1], [0, 1], {}, 'strictly increasing'),
    ([1, 0], [0, 1], {}, 'strictly increasing'),
    ([0, 1], [10, 9], {}, 'nondecreasing'),
    ([0, 1], [-1, 0], {}, 'nonnegative'),
])
def test_invalid_distance_source_is_explicit(time, counter, options, message):
    with pytest.raises(DataValidationError, match=message):
        distance(time, counter, **options)


def test_native_excel_ranges_and_embedded_powerpoint_use_the_rendered_arrays(tmp_path, monkeypatch):
    from vsm_postprocessing import excel_report_engine as excel_engine, profile_plotting
    from vsm_postprocessing.profile_powerpoint_report_engine import build_profile_powerpoint_report

    profile = load_reporting_profile(PROFILE_PATH)
    profile = replace(profile, plots=tuple(
        replace(p, title=p.title + ' - TiMe-Based', x='time_minutes', x_label='Time [min]')
        if p.plot_id == 'diesel_engine_speed' else p for p in profile.plots))
    monkeypatch.setattr(excel_engine, 'load_reporting_profile', lambda _: profile)
    captured = {}
    render = profile_plotting._render_one_plot

    def capture(definition, defaults, destination, channels, values, count):
        captured[definition.plot_id] = (definition.x_label, values[definition.x_channel_id].copy())
        return render(definition, defaults, destination, channels, values, count)

    monkeypatch.setattr(profile_plotting, '_render_one_plot', capture)
    result = excel_engine.generate_profile_excel_report(_source(tmp_path, profile), PROFILE_PATH, tmp_path / 'report')
    book = load_workbook(result.report_path, data_only=True)
    sheet = book.worksheets[0]
    assert not sheet._images
    assert book['Chart Data'].sheet_state == 'hidden'
    plots = excel_engine._ordered_profile_plots(result.plotting_result.rendered_plots)
    assert len(plots) == len(sheet._charts)
    for chart, plot in zip(sheet._charts, plots):
        time_based = plot.plot_id in {
            'diesel_engine_speed', 'diesel_speed_vs_time_minutes',
            'diesel_fuel_vs_time_minutes', 'diesel_agrochemical_vs_time_minutes',
        }
        expected = [10, 11, 13] if time_based else [0, .001, .005]
        label = ''.join(r.t for p in chart.x_axis.title.tx.rich.p for r in p.r)
        assert label == ('Time [s]' if time_based else 'Distance [km]')
        assert captured[plot.plot_id][0] == label
        np.testing.assert_array_equal(captured[plot.plot_id][1], expected)
        for component in chart._charts:
            for series in component.series:
                name, (col, start, end_col, end) = range_to_tuple(series.xVal.numRef.f)
                assert (start, end, col == end_col) == (5, 7, True)
                np.testing.assert_array_equal([book[name].cell(row, col).value for row in range(start, end + 1)], expected)
                assert name == (sheet.title if time_based else 'Chart Data')
        if not time_based:
            assert chart.visible_cells_only is False
    # Original calculated channel retains its offset and numerical meaning.
    np.testing.assert_array_equal(result.plotting_result.values_by_semantic_name['distance_km'], [.1, .101, .105])
    book.close()
    ppt = build_profile_powerpoint_report(result, tmp_path / 'ppt')
    prs = Presentation(ppt.presentation_path)
    for slide, definition in zip(prs.slides, ppt.powerpoint_result.config.slides):
        pictures = [s.image.blob for s in slide.shapes if s.shape_type == 13]
        for plot_id in definition.plot_ids:
            plot = next(p for p in plots if p.plot_id == plot_id)
            assert Path(plot.png_file).read_bytes() in pictures


def test_all_three_vs_time_charts_use_seconds_in_excel_and_powerpoint(tmp_path, monkeypatch):
    from test_sergio_october_15 import csv_for, dataset_for, profile_path
    from vsm_postprocessing import excel_report_engine, profile_plotting
    from vsm_postprocessing.profile_powerpoint_report_engine import build_profile_powerpoint_report
    from vsm_postprocessing.report_selection import ProfileReportSelection

    times = np.array([10., 11., 13., 17.])
    data = dataset_for('diesel', times=times)
    data.values[:, data.channel_index('agrochemical_discharge_force')] = -9.80665 * np.array([100, 90, 80, 70])
    identifiers = ('diesel_speed_vs_time_minutes', 'diesel_fuel_vs_time_minutes',
                   'diesel_agrochemical_vs_time_minutes')
    selection = ProfileReportSelection(powerpoint_plots={
        'vehicle_operation': identifiers[:1], 'diesel_fuel_energy': identifiers[1:],
    })
    captured = {}
    render = profile_plotting._render_one_plot

    def capture(definition, defaults, destination, channels, values, count):
        if definition.plot_id in identifiers:
            assert definition.x_label == 'Time [s]'
            np.testing.assert_array_equal(values[definition.x_channel_id], times)
            captured[definition.plot_id] = definition.title
        return render(definition, defaults, destination, channels, values, count)

    monkeypatch.setattr(profile_plotting, '_render_one_plot', capture)
    result = excel_report_engine.generate_profile_excel_report(
        csv_for(data, tmp_path / 'source.csv'), profile_path('diesel'), tmp_path / 'excel', selection=selection)
    assert set(captured) == set(identifiers)
    book = load_workbook(result.report_path, data_only=True)
    try:
        charts = {''.join(r.t for p in chart.title.tx.rich.p for r in p.r): chart
                  for sheet in book for chart in sheet._charts}
        for title in captured.values():
            chart = charts[title]
            assert ''.join(r.t for p in chart.x_axis.title.tx.rich.p for r in p.r) == 'Time [s]'
            for series in chart.series:
                sheet, (col, start, _, end) = range_to_tuple(series.xVal.numRef.f)
                np.testing.assert_array_equal([book[sheet].cell(row, col).value
                                               for row in range(start, end + 1)], times)
    finally:
        book.close()
    ppt = build_profile_powerpoint_report(result, tmp_path / 'powerpoint')
    pictures = [shape.image.blob for slide in Presentation(ppt.presentation_path).slides
                for shape in slide.shapes if shape.shape_type == 13]
    # PowerPoint renders its own payload legend for the same time-series data.
    plots = {p.plot_id: p for p in ppt.powerpoint_result.plotting_result.rendered_plots}
    for identifier in identifiers:
        assert Path(plots[identifier].png_file).read_bytes() in pictures

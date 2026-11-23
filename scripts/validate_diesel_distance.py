"""Generate and audit Diesel reports, including actual renderer and Excel X/Y data.

Usage: python scripts/validate_diesel_distance.py SOURCE PROFILE OUTPUT_DIR
Does not create client packages, modify templates or update reference expectations.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
from pathlib import Path
from unittest.mock import patch

import numpy as np
from openpyxl import load_workbook
from openpyxl.utils.cell import range_to_tuple
from pptx import Presentation

from vsm_postprocessing import profile_plotting
from vsm_postprocessing.diesel_plot_axes import DISTANCE_AXIS
from vsm_postprocessing.report_profile import load_reporting_profile
from vsm_postprocessing.ui_config import generate_reporting_profile_engineering_report


def title(value):
    return ''.join(r.t for p in value.tx.rich.p for r in p.r)


def audit(source: Path, profile_path: Path, destination: Path):
    profile = load_reporting_profile(profile_path)
    if profile.metadata.powertrain != 'diesel':
        raise ValueError('Select a Diesel profile')
    captured = {}
    render = profile_plotting._render_one_plot

    def capture(definition, defaults, directory, channels, values, count):
        captured[definition.plot_id] = {
            'definition': definition,
            'pairs': [(values[s.x_channel_id or definition.x_channel_id].copy(),
                       values[s.channel_id].copy()) for s in definition.series],
        }
        return render(definition, defaults, directory, channels, values, count)

    with patch.object(profile_plotting, '_render_one_plot', capture):
        result = generate_reporting_profile_engineering_report(source, profile_path, destination)
    excel = result.excel_result
    values = excel.plotting_result.values_by_semantic_name
    expected_distance = (values['track_distance'] - values['track_distance'][0]) / 1000
    np.testing.assert_array_equal(values[DISTANCE_AXIS], expected_distance)
    assert expected_distance[0] == 0 and np.all(np.diff(expected_distance) >= 0)
    book = load_workbook(result.report_path, data_only=True)
    charts = {title(c.title):c for s in book for c in s._charts}

    def cells(reference):
        name, (col, first, last_col, last) = range_to_tuple(reference)
        assert col == last_col
        return np.array([book[name].cell(row, col).value for row in range(first, last + 1)])

    prs = Presentation(result.presentation_path)
    pictures = {hashlib.sha256(shape.image.blob).hexdigest()
                for slide in prs.slides for shape in slide.shapes if shape.shape_type == 13}
    configured_ppt = {pid for slide in result.powerpoint_result.powerpoint_result.config.slides
                      for pid in slide.plot_ids}
    rendered = {p.plot_id:p for p in excel.plotting_result.rendered_plots}
    unavailable = {p.definition.plot_id:p.reason for p in excel.plotting_result.unavailable_plots}
    rows = []
    for original in profile.plots:
        row = {'plot_id':original.plot_id, 'title':original.title}
        if original.plot_id not in captured:
            row.update(axis='unavailable', unit='', excel='not rendered',
                       powerpoint='not rendered', reason=unavailable[original.plot_id])
            rows.append(row)
            continue
        entry = captured[original.plot_id]
        definition = entry['definition']
        assert definition.title == original.title
        chart = charts[original.title]
        assert title(chart.x_axis.title) == definition.x_label
        # Excel groups primary then secondary series, while the renderer follows
        # configuration order. Match each Y source to its actual rendered pair.
        ordered = [pair for axis in ('primary', 'secondary')
                   for series, pair in zip(definition.series, entry['pairs']) if series.axis == axis]
        native = [s for component in chart._charts for s in component.series]
        assert len(native) == len(ordered)
        refs = []
        for series, (x, y) in zip(native, ordered):
            np.testing.assert_allclose(cells(series.xVal.numRef.f), x, rtol=2e-15, atol=1e-14)
            np.testing.assert_allclose(cells(series.yVal.numRef.f), y, rtol=2e-15, atol=1e-14)
            if definition.x_channel_id == DISTANCE_AXIS:
                np.testing.assert_array_equal(x, expected_distance)
            elif definition.x_channel_id == 'track_time':
                assert definition.x_label == 'Time [s]'
                np.testing.assert_array_equal(x, values['track_time'])
            refs.append(series.xVal.numRef.f)
        digest = hashlib.sha256(Path(rendered[original.plot_id].png_file).read_bytes()).hexdigest()
        in_ppt = digest in pictures
        if original.plot_id in configured_ppt:
            assert in_ppt, original.plot_id
        row.update(axis=definition.x_label, unit=excel.plotting_result.channels_by_semantic_name[definition.x_channel_id].unit,
                   excel='PASS', powerpoint='PASS (matching image)' if in_ppt else 'not in existing slide selection',
                   reason='engineering RPM relationship retained' if original.report_group == 'torque_maps' else '',
                   x_references='; '.join(dict.fromkeys(refs)))
        rows.append(row)
    book.close()
    time = values['track_time']
    speed = values['chassis_speed']
    speed_integral = float(np.sum((np.abs(speed[:-1]) + np.abs(speed[1:])) / 2 * np.diff(time)) / 3600)
    duration = float(time[-1] - time[0])
    inventory = {
        'status':'PASS', 'source':str(source.resolve()),
        'source_sha256':hashlib.sha256(source.read_bytes()).hexdigest(),
        'samples':excel.sample_count, 'duration_s':duration,
        'counter_distance_km':float(expected_distance[-1]),
        'independent_ground_speed_trapezoid_km':speed_integral,
        'relative_difference':float((expected_distance[-1] - speed_integral) / speed_integral),
        'mean_travel_speed_kph':float(expected_distance[-1] * 3600 / duration),
        'peak_abs_ground_speed_kph':float(np.max(np.abs(speed))),
        'distance_source':'(Track_Distance [m] - first Track_Distance in interval) / 1000',
        'workbook':str(result.report_path), 'presentation':str(result.presentation_path),
        'slides':len(prs.slides), 'graphs':rows,
    }
    destination.mkdir(parents=True, exist_ok=True)
    (destination/'distance_axis_validation.json').write_text(json.dumps(inventory, indent=2), encoding='utf-8')
    with (destination/'distance_axis_charts.csv').open('w', newline='', encoding='utf-8') as handle:
        writer = csv.DictWriter(handle, fieldnames=['plot_id','title','axis','unit','excel','powerpoint','reason','x_references'])
        writer.writeheader()
        writer.writerows(rows)
    print(json.dumps({k:v for k,v in inventory.items() if k != 'graphs'}, indent=2))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('profile', type=Path)
    parser.add_argument('output_dir', type=Path)
    args = parser.parse_args()
    audit(args.source, args.profile, args.output_dir)

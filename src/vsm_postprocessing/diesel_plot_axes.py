"""Diesel reporting axes shared by native Excel charts and PowerPoint plots."""
from __future__ import annotations

from dataclasses import replace
import re

import numpy as np

from .errors import DataValidationError


DISTANCE_AXIS = "reporting_distance_km"
_TEMPORAL_AXES = {"track_time", "time_minutes", "track_distance", "distance_km", DISTANCE_AXIS}
_TIME_BASED = re.compile(r"\btime[\s\-\u2010-\u2015]+based\b", re.IGNORECASE)
_VS_TIME = re.compile(r"\bvs\.?[\s\-\u2010-\u2015]+time\b", re.IGNORECASE)


def diesel_plot_axis(definition):
    """Resolve time/distance traces; retain engineering relationships such as RPM maps.

    Titles are preserved. Explicit 'Vs Time' and 'Time Based' phrases opt
    temporal charts into the original simulation timestamps in seconds.
    """
    if definition.report_group == "torque_maps" or definition.x not in _TEMPORAL_AXES:
        return definition
    if any(item.x is not None and item.x not in _TEMPORAL_AXES for item in definition.series):
        return definition
    time_based = bool(_TIME_BASED.search(definition.title) or _VS_TIME.search(definition.title))
    name, label = ("track_time", "Time [s]") if time_based else (DISTANCE_AXIS, "Distance [km]")
    return replace(definition, x=name, x_label=label,
                   series=tuple(replace(item, x=name) if item.x is not None else item
                                for item in definition.series))


def reporting_distance(time, distance, *, time_unit, distance_unit, sample_count):
    """Rebase the validated VSM cumulative travelled-distance counter to kilometres.

    No resampling, speed substitution or change to raw/calculated report channels.
    The counter already accumulates travel (including reverse); decreasing signed
    position/reset counters are invalid. Stationary intervals retain equal samples.
    """
    if time is None or distance is None:
        raise DataValidationError("Diesel distance axis requires Track_Time and cumulative Track_Distance")
    if time_unit != "s" or distance_unit != "m":
        raise DataValidationError("Diesel distance axis requires Track_Time [s] and Track_Distance [m]")
    time, distance = np.asarray(time, dtype=float), np.asarray(distance, dtype=float)
    if (time.ndim != 1 or distance.ndim != 1 or time.size != sample_count
            or distance.size != sample_count or sample_count < 2):
        raise DataValidationError("Diesel distance axis requires at least two aligned time/distance samples")
    if not np.isfinite(time).all() or not np.isfinite(distance).all():
        raise DataValidationError("Diesel distance axis contains non-finite Track_Time or Track_Distance")
    if np.any(np.diff(time) <= 0):
        raise DataValidationError("Diesel distance axis requires strictly increasing Track_Time")
    if np.any(distance < 0) or np.any(np.diff(distance) < 0):
        raise DataValidationError("Diesel cumulative Track_Distance must be nonnegative and nondecreasing; resets are unsupported")
    return (distance - distance[0]) / 1000.0


def resolve_diesel_plot_axes(profile, channels, values, sample_count):
    """Apply one policy before either report renderer consumes the definitions."""
    if profile.metadata.powertrain != "diesel":
        return profile
    plots = tuple(diesel_plot_axis(plot) for plot in profile.plots)
    if any(plot.x == DISTANCE_AXIS for plot in plots):
        time_channel, distance_channel = channels.get("track_time"), channels.get("track_distance")
        values[DISTANCE_AXIS] = reporting_distance(
            values.get("track_time"), values.get("track_distance"),
            time_unit=time_channel.unit if time_channel else None,
            distance_unit=distance_channel.unit if distance_channel else None,
            sample_count=sample_count,
        )
        channels[DISTANCE_AXIS] = replace(
            distance_channel, channel_id=DISTANCE_AXIS, unit="km", kind="reporting",
            display_name="Distance",
            provenance="(Track_Distance - first Track_Distance in reporting interval) / 1000; cumulative travelled distance [m] to [km]",
        )
    return replace(profile, plots=plots)

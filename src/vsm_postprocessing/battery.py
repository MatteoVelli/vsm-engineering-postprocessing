from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Sequence

import numpy as np

from .reporting_inputs import ReportingInputs

SOC_FRACTION_EPSILON = 1e-9
AUTONOMY_ID = 'battery_autonomy_85_h'
AUTONOMY_LABEL = 'Autonomy (not counting loading/unloading time) [hours]'
AUTONOMY_CHANNELS = ('electricsystem_battery_energy', 'electricsystem_battery_soc', 'track_time')
TIME_UNITS_PER_MINUTE = {'s': 60, 'min': 1}


@dataclass(frozen=True)
class BatteryAutonomy:
    hours: float | None
    reason: str
    inputs: ReportingInputs
    time_unit: str | None
    warning: str = ''

    @property
    def display(self):
        return 'N/A' if self.hours is None else f'{self.hours:.2f} h'

    @property
    def cycle_note(self):
        return {
            'unknown': 'Recorded cycle. Loading/unloading exclusion unverified.',
            'operating_only': 'Operating-only cycle (loading/unloading excluded).',
            'includes_loading_unloading': 'Cycle includes loading/unloading without an interval mapping.',
        }[self.inputs.battery_autonomy_cycle_scope]


def calculate_battery_autonomy(energy, soc, time, *, energy_unit, soc_unit, time_unit,
                               inputs: ReportingInputs, powertrain: str | None = None) -> BatteryAutonomy:
    """Extrapolate measured energy at 85% SOC using the Househam NQ4 equation."""
    def unavailable(reason):
        return BatteryAutonomy(None, reason, inputs, time_unit)

    if energy is None or soc is None or time is None:
        missing = [name for name, data in zip(('battery energy', 'SOC', 'time'), (energy, soc, time)) if data is None]
        return unavailable('Missing or unresolved channel: ' + ', '.join(missing))
    if energy_unit != 'kWh' or soc_unit != '%' or time_unit not in TIME_UNITS_PER_MINUTE:
        return unavailable(f'Expected kWh, % and s or min. Received {energy_unit}, {soc_unit}, {time_unit}.')
    if inputs.battery_autonomy_cycle_scope == 'includes_loading_unloading':
        return unavailable('Loading/unloading intervals cannot be separated from this cycle.')
    try:
        energy, soc, time = (np.asarray(v, dtype=float) for v in (energy, soc, time))
    except (TypeError, ValueError, OverflowError):
        return unavailable('Battery energy, SOC and timestamps must be numeric.')
    if energy.ndim != 1 or energy.shape != soc.shape or energy.shape != time.shape or len(energy) < 2:
        return unavailable('Need at least two aligned energy, SOC and time samples.')
    if not np.isfinite(time).all() or not np.all(time[1:] > time[:-1]):
        return unavailable('Timestamps must be finite and strictly increasing.')
    valid = np.flatnonzero(np.isfinite(energy))
    if valid.size < 2 or np.any(energy[valid] < 0):
        return unavailable('Need two finite energy samples and nonnegative stored energy.')
    first, last = valid[0], valid[-1]
    # SOC and elapsed time must describe exactly the same endpoints as energy.
    if not np.isfinite(soc[first]) or not 0 <= soc[first] <= 100:
        return unavailable('Initial SOC missing or invalid at the first valid energy sample.')
    if soc[first] != 85:
        return unavailable(f'Initial SOC {soc[first]:g}% with no validated energy model for 85% SOC.')
    depletion = float(energy[first]) - float(energy[last])
    if depletion <= 0:
        return unavailable('No positive net battery depletion over the cycle.')
    elapsed_min = (float(time[last]) - float(time[first])) / TIME_UNITS_PER_MINUTE[time_unit]
    denominator = depletion * 60 * inputs.battery_autonomy_correction_factor
    if denominator == 0 or not math.isfinite(denominator):
        return unavailable('Energy depletion and correction factor exceed the numerical range.')
    hours = (float(energy[first]) * elapsed_min) / denominator
    if not math.isfinite(hours) or hours <= 0:
        return unavailable('Autonomy is outside the positive finite numerical range.')
    warning = ''
    # Condition number of endpoint subtraction. A gain of 10**3 costs at
    # least three decimal digits of relative endpoint precision. This flags
    # sensitivity without assuming sensor accuracy or imposing an energy cutoff.
    if powertrain == 'hybrid' and (float(energy[first]) / depletion
                                   + float(energy[last]) / depletion >= 10**3):
        warning = 'High sensitivity to small changes in net battery depletion.'
    return BatteryAutonomy(hours, '', inputs, time_unit, warning)


def nominal_capacity_estimates_kwh(
    battery_energy_kwh: Sequence[float] | np.ndarray,
    battery_soc_percent: Sequence[float] | np.ndarray,
    *,
    soc_epsilon: float = SOC_FRACTION_EPSILON,
) -> np.ndarray:
    energy = np.asarray(battery_energy_kwh, dtype=np.float64)
    soc = np.asarray(battery_soc_percent, dtype=np.float64)
    if energy.shape != soc.shape:
        raise ValueError(f"Battery Energy and SOC must have identical shapes; got {energy.shape} and {soc.shape}")
    if energy.ndim != 1:
        raise ValueError("Battery capacity inference expects one-dimensional channels")
    soc_fraction = soc / 100.0
    valid = (np.isfinite(energy) & np.isfinite(soc_fraction) & (energy >= 0)
             & (soc_fraction > soc_epsilon) & (soc_fraction <= 1))
    if not valid.any():
        raise ValueError("Battery capacity inference found no finite nonnegative energy samples with SOC in (0, 100]")
    estimates = energy[valid] / soc_fraction[valid]
    estimates = estimates[np.isfinite(estimates)]
    if estimates.size == 0:
        raise ValueError("Battery capacity inference produced no finite capacity estimates")
    return estimates


def infer_nominal_battery_capacity_kwh(
    battery_energy_kwh: Sequence[float] | np.ndarray,
    battery_soc_percent: Sequence[float] | np.ndarray,
) -> float:
    # Legacy expression name: this is an energy-equivalent approximation,
    # not a measurement of the nominal battery specification.
    estimates = nominal_capacity_estimates_kwh(battery_energy_kwh, battery_soc_percent)
    value = float(np.median(estimates))
    if not math.isfinite(value):
        raise ValueError("Battery capacity inference produced a non-finite median")
    return value


def battery_capacity_reference(energy, soc, inputs):
    """Keep the declared nominal reference distinct from Energy/SOC estimates."""
    nominal = inputs.battery_nominal_capacity_kwh
    if energy is None and soc is None and nominal is None:
        return {}
    record = {
        'nominal_capacity_kwh': nominal,
        'nominal_capacity_status': inputs.battery_nominal_capacity_status,
        'nominal_capacity_provenance': inputs.battery_nominal_capacity_provenance,
        'reference_capacity_kwh': nominal,
        'reference_status': inputs.battery_nominal_capacity_status if nominal is not None else 'unavailable',
        'range_energy_fraction': 0.85,
        'range_policy': '85% of reference nominal energy / observed net stored-energy depletion per km',
        'limitations': 'Reference-energy extrapolation, not a validated usable SOC window; no reserve, cutoff or temperature law is assumed.',
    }
    if energy is not None and soc is not None:
        try:
            estimates = nominal_capacity_estimates_kwh(energy, soc)
        except ValueError as exc:
            record['inference_unavailable_reason'] = str(exc)
        else:
            median = float(np.median(estimates))
            record['energy_soc_equivalent_kwh'] = {
                'median': median, 'minimum': float(estimates.min()), 'maximum': float(estimates.max()),
                'max_deviation': float(np.max(np.abs(estimates-median))),
                'tolerance': max(0.1, abs(median)*0.01), 'valid_samples': len(estimates),
                'tolerance_basis': 'Legacy diagnostic heuristic: max(0.1 kWh, 1% of median); not a physical acceptance limit or KPI reliability criterion',
                'excluded_samples': len(energy)-len(estimates),
                'interpretation': 'Energy / SOC fraction; not an independently confirmed nominal capacity',
            }
            if nominal is None:
                record.update(reference_capacity_kwh=median, reference_status='inferred')
        if len(energy) and nominal is not None:
            record['initial_energy_minus_nominal_times_soc_kwh'] = float(energy[0]-nominal*soc[0]/100)
    return record


def max_charging_power_kw(battery_power_kw: Sequence[float] | np.ndarray) -> float:
    power = np.asarray(battery_power_kw, dtype=np.float64)
    finite = power[np.isfinite(power)]
    if finite.size == 0:
        raise ValueError("Battery charging-power statistic found no finite samples")
    return float(np.max(np.maximum(finite, 0.0)))

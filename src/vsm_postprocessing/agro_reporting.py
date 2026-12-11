"""Conservative agro reporting independent of the validated legacy KPI arrays."""
from dataclasses import asdict, dataclass, field, replace
import math
from typing import Any

import numpy as np

from .reporting_inputs import ReportingInputs
from .battery import AUTONOMY_ID, AUTONOMY_LABEL
from .agro_mass import discontinuity_evidence, has_discontinuity, mass_direction, mass_jump_warning, resolve_mass_values
from .diagnostics import Diagnostic


RATE_LABEL = 'Payload Loading/Unloading Rate'
NET_RATE_LABEL = 'Net ' + RATE_LABEL
NET_PER_KM = 'payload_net_mass_rate_kg_per_km'
WORK_PER_M = 'payload_working_mass_rate_kg_per_m'
WORK_PER_KM = 'payload_working_mass_rate_kg_per_km'
WORK_VOLUME = 'payload_working_volume_rate_L_per_m'
WORK_LABEL = 'Payload Loading/Unloading Rate'
WORK_DISTANCE_M = 1000
# Provisional bounds for a recovered hitch-force excursion, in equivalent kg
# and elapsed simulation seconds. See docs/PAYLOAD_WORKING_DIRECTION.md.
WORK_EXCURSION_KG = 2.0
WORK_RECOVERY_S = 2.0
# Comparison margins for binary force conversion and spreadsheet serialization.
# Neither is a deadband on consecutive increments.
WORK_ROUNDOFF_KG = 1e-9
WORK_ROUNDOFF_S = 1e-9
MIXED_WORK_REASON = 'Mixed payload changes do not identify a single working direction.'
EXCURSION_FAILURES = (
    'No preceding moving work interval.',
    'Opposite displacement exceeded the mass limit.',
    'Recovery was not observed within the time limit.',
    'Travel stopped during the reversal.',
    'A mass plateau interrupted the reversal.',
)
OPEN_EXCURSION = 'The run ended before the prior trend resumed.'
AMBIGUOUS_PROGRESS = 'Closely spaced opposing changes equalled or exceeded net working progress.'
DEPARTURE_PROGRESS = 'Working-window mass change does not resolve the opposing stationary change at departure.'
DEPARTURE_WORK_UNCONFIRMED = 'Moving mass change after departure recovery is insufficient to confirm the working direction.'
DEPARTURE_QUALIFICATION = 'Rate inferred from hitch force. The cause of the stationary change at departure is unverified.'
MIXED_NET_WARNING = 'Mixed tank filling and emptying (possible refill). The net kg/km rate includes cancellation.'
WORK_DEFINITION = ('Signed mass change divided by travelled metres in the first continuous loading or '
                   'unloading segment, up to 1,000 m. Interpolate mass at the distance limit. '
                   'Positive means loading and negative means unloading.')
PAYLOAD_CHANGE_LABEL = 'Net Payload Change'
PAYLOAD_CHANGE_DEFINITION = 'Final minus initial payload mass per distance travelled. Positive means gain and negative means loss.'
OBSERVED_NET_ID = 'payload_observed_net_decrease_kg_per_km'
OBSERVED_RISE_ID = 'payload_observed_rise_kg_per_km'
OBSERVED_FALL_ID = 'payload_observed_fall_kg_per_km'
THROUGHPUT_LABEL = 'Agro Volumetric Throughput'
SIGN_CONVENTION = 'Positive = unloading, negative = loading, zero = no net change.'


@dataclass(frozen=True)
class ReportingMetric:
    metric_id: str
    label: str
    value: float | None
    unit: str
    reason: str = ''
    source: str = ''
    definition: str = ''
    status: str = 'unavailable'
    interpretation_status: str = 'unconfirmed'
    quality_status: str = 'unavailable'
    provenance: str = ''


@dataclass(frozen=True)
class AgroReport:
    capacity: ReportingMetric
    rate: ReportingMetric
    trace: dict[str, Any]
    net_mass_rate: ReportingMetric | None = None
    mass_values: np.ndarray | None = field(default=None, repr=False, compare=False)
    observed_rates: tuple[ReportingMetric, ...] = ()

    @property
    def net_payload_change_per_m(self):
        travelled = self.trace.get('distance_travelled_m')
        if not travelled or travelled <= 0 or not (self.observed_rates or
                (self.net_mass_rate and self.net_mass_rate.value is not None)):
            return None
        return float((self.mass_values[-1] - self.mass_values[0]) / travelled)

    @property
    def net_rate_warning(self):
        if self.observed_rates:
            return ''
        net = self.net_mass_rate
        if net is None or net.value is not None:
            return ''
        if isinstance(net.reason, Diagnostic):
            return str(net.reason)
        return 'Net payload rate unavailable: ' + net.reason.replace('negative inferred contents', 'negative calculated mass')

    @property
    def working_window(self):
        return self.trace['working_payload_window']

    @property
    def mass_rate(self):
        return ReportingMetric('agro_mass_discharge_rate_kg_per_m', RATE_LABEL,
                               self.trace.get('mass_rate_kg_per_m'), 'kg/m',
                               reason='' if self.trace.get('mass_rate_kg_per_m') is not None else (
                                   self.trace.get('mass_rate_reason') or self.capacity.reason or self.rate.reason or 'Check the remaining-mass source and travelled distance'),
                               source=self.capacity.source,
                               interpretation_status=self.capacity.interpretation_status,
                               quality_status=self.capacity.quality_status, provenance=self.capacity.provenance,
                               definition='(Initial - final remaining mass) / travelled distance. ' + SIGN_CONVENTION,
                               status=self.capacity.status if self.trace.get('mass_rate_kg_per_m') is not None else 'unavailable')

    def to_dict(self):
        return {**({'observed_rates': [asdict(m) for m in self.observed_rates]} if self.observed_rates else {}),
                'capacity': asdict(self.capacity), 'rate': asdict(self.rate), 'trace': self.trace,
                'net_mass_rate': asdict(self.net_mass_rate) if self.net_mass_rate else None, 'mass_rate': asdict(self.mass_rate)}


def calculate_net_mass_discharge_rate(mass_kg, mass_unit, distance, distance_unit):
    """Sergio's net start-minus-end mass / final cumulative distance KPI.

    Inputs contain simulation samples only (the importer excludes summary rows).
    Mass is already in kg; profile math owns the force conversion and gravity.
    """
    definition = '(initial_agro_mass_kg - final_agro_mass_kg) / final_distance_km'
    metric = ReportingMetric('agro_discharge_rate_kg_per_km', NET_RATE_LABEL,
                             None, 'kg/km', definition=definition + '. ' + SIGN_CONVENTION)
    trace = {'definition': definition, 'warnings': []}

    def unavailable(reason):
        trace['warnings'].append(reason if isinstance(reason, Diagnostic) else RATE_LABEL + ' unavailable: ' + reason)
        return ReportingMetric(**{**asdict(metric), 'reason': reason}), trace

    if mass_kg is None:
        return unavailable('remaining agrochemical mass channel missing or invalid; check its force source and units')
    if distance is None:
        return unavailable('cumulative distance channel missing or invalid')
    if str(mass_unit).casefold() != 'kg' or distance_unit not in {'m', 'km'}:
        return unavailable('incompatible units: remaining mass must be kg and distance m or km')
    mass, d = np.asarray(mass_kg, dtype=float), np.asarray(distance, dtype=float)
    if mass.ndim != 1 or d.ndim != 1 or len(mass) != len(d) or len(d) < 2:
        return unavailable('at least two aligned simulation samples required')
    if not np.isfinite(mass).all() or not np.isfinite(d).all():
        return unavailable('nonfinite mass or distance samples; check endpoints and source data')
    if np.any(mass < 0):
        return unavailable('negative remaining agrochemical mass; verify source sign and load interpretation')
    if np.any(d < 0) or np.any(np.diff(d) < 0):
        return unavailable('negative or nonmonotonic cumulative distance')
    final_km = float(d[-1]) / (1000 if distance_unit == 'm' else 1)
    if d[-1] <= d[0] or final_km <= 0 or not math.isfinite(final_km):
        return unavailable('positive finite travelled distance required')
    if has_discontinuity(d):
        return unavailable('distance discontinuity: verify operating window')
    jump = discontinuity_evidence(mass)
    if jump is not None:
        i = jump['largest_step_start_index']
        trace['mass_discontinuity'] = {**jump, 'mass_unit': 'kg', 'distance_unit': distance_unit,
                                       'distance_at_largest_step': d[i:i+2].tolist()}
        return unavailable(mass_jump_warning(jump))
    if not np.isclose(d[0], 0, rtol=0, atol=1e-9):
        trace['warnings'].append('Cumulative distance does not start at zero; rate uses final cumulative distance as specified, not end-minus-start distance')
    direction = mass_direction(mass)
    if direction == 'mixed':
        trace['warnings'].append(MIXED_NET_WARNING)
        metric = replace(metric, label=metric.label + ' (mixed)')
    elif direction == 'charging':
        metric = replace(metric, label=metric.label + ' (filling)')
    discharged = float(mass[0]) - float(mass[-1])
    rate = discharged / final_km
    if not math.isfinite(rate):
        return unavailable('nonfinite net mass transfer rate')
    trace.update(initial_mass_kg=float(mass[0]), final_mass_kg=float(mass[-1]),
                 discharged_mass_kg=discharged, final_distance_km=final_km, sample_count=len(d), direction=direction)
    return ReportingMetric(**{**asdict(metric), 'value': rate, 'status': 'calculated',
                              'source': 'agrochemical_discharge [kg]; track_distance'}), trace


def calculate_agro_kpis(distance, distance_unit, *, inputs: ReportingInputs,
                        force_N=None, force_unit=None, volume_L=None, volume_unit=None,
                        flow=None, flow_unit=None, time_s=None, time_unit='s',
                        mass_kg=None, mass_unit=None, source_name=None, source_sha256=None):
    d = np.asarray(distance, dtype=float) if distance is not None else np.array([])
    trace = {'analysis_window': 'entire report sample window', 'sample_count': d.size,
             'density_kg_per_L': inputs.density_kg_per_L, 'density_provenance': inputs.density_provenance,
             'method': None, 'status': 'unavailable', 'warnings': [], 'gravity_m_per_s2': 9.81,
             'nominal_tank_capacity': 'not specified; not inferred from the observed maximum'}
    capacity = ReportingMetric('agro_capacity_observed_kg', 'Maximum Payload', None, 'kg',
                               'remaining-load source unavailable', definition='Observed maximum remaining payload mass; not nominal tank capacity')
    rate = ReportingMetric('agro_discharge_rate_L_per_m', RATE_LABEL, None, 'L/m',
                           definition='Volume transferred [L] / travelled distance [m].')
    if inputs.agro_volume_source or inputs.agro_flow_source:
        rate = replace(rate, label=THROUGHPUT_LABEL,
                       definition='Nonnegative volume recorded by the configured counter or flow / travelled distance. Direction comes from the source mapping and provenance.')

    def unavailable(reason):
        if reason not in trace['warnings']:
            trace['warnings'].append(reason)
        return AgroReport(capacity, ReportingMetric(**{**asdict(rate), 'reason': reason,
            'source': trace.get('source') or capacity.source, 'provenance': trace.get('source_provenance') or capacity.provenance,
            'interpretation_status': capacity.interpretation_status}), trace, mass_values=mass)

    # Resolve one explicitly mapped source, irrespective of machine identity.
    mass, mass_trace = resolve_mass_values(inputs, force=force_N, force_unit=force_unit,
                                           mass=mass_kg, mass_unit=mass_unit, source_name=source_name,
                                           source_sha256=source_sha256)
    trace['mass_source'] = mass_trace
    trace['physical_interpretation_provenance'] = mass_trace['physical_validation_provenance']
    trace['gravity_m_per_s2'] = mass_trace['gravity_m_per_s2']
    trace['warnings'].extend(mass_trace['warnings'])
    trace['capacity_method'] = mass_trace['formula']
    source = inputs.agro_mass_source or 'Explicit manual rear-hitch force mapping'
    trace['mass_source_name'] = source
    mass_problem = mass_trace.get('reason')
    if mass is not None:
        trace.update(initial_remaining_mass_kg=float(mass[0]), final_remaining_mass_kg=float(mass[-1]))
        kind = 'inferred' if mass_trace['policy'] == 'force_inference' else 'simulated'
        capacity = ReportingMetric(**{**asdict(capacity), 'value': float(np.max(mass)), 'reason': '',
            'label': 'Maximum Payload (' + kind + ')', 'status': kind, 'source': source,
            'interpretation_status': mass_trace['interpretation_status'],
            'quality_status': mass_trace['quality_status'], 'provenance': mass_trace['provenance'] or '',
            'definition': 'Observed maximum ' + kind + ' remaining mass; not nominal tank capacity; ' + mass_trace['assumption']})
        if np.any(mass < 0):
            mass_problem = 'nonphysical negative inferred contents; verify source model and operating phases'
    else:
        capacity = ReportingMetric(**{**asdict(capacity), 'reason': mass_problem or 'remaining mass unavailable',
            'source': source, 'interpretation_status': mass_trace['interpretation_status'],
            'provenance': mass_trace['provenance'] or ''})

    if distance_unit not in {'m', 'km'}:
        return unavailable('distance unit mismatch (m or km required)')
    if d.ndim != 1 or len(d) < 2 or not np.isfinite(d).all():
        return unavailable('nonfinite or insufficient distance data')
    with np.errstate(over='ignore', invalid='ignore'):
        d = d * (1000 if distance_unit == 'km' else 1)
    if not np.isfinite(d).all():
        return unavailable('nonfinite distance after conversion to meters')
    if np.any(np.diff(d) < 0) or np.any(d < 0):
        return unavailable('reversed/nonmonotonic or negative distance trace')
    travelled = float(d[-1]) - float(d[0])
    trace.update(distance_start_m=float(d[0]), distance_end_m=float(d[-1]), distance_travelled_m=travelled)
    if not np.isfinite(travelled) or travelled <= 0:
        return unavailable('positive finite travelled distance required')

    if has_discontinuity(d):
        return unavailable('distance discontinuity: verify operating window')
    if not mass_problem:
        if mass is None or len(mass) != len(d):
            mass_problem = 'remaining-mass channel missing or insufficient data'
        elif 'mass_discontinuity' in mass_trace:
            mass_problem = mass_jump_warning(mass_trace['mass_discontinuity'])
        elif mass_trace['direction'] == 'mixed':
            mass_problem = 'mixed filling and emptying (possible refill); per-direction rates require separate operating windows'
    if mass_problem:
        trace['mass_rate_reason'] = mass_problem
    else:
        discharged_mass = float(mass[0] - mass[-1])
        mass_rate = discharged_mass / travelled
        trace.update(initial_remaining_mass_kg=float(mass[0]), final_remaining_mass_kg=float(mass[-1]),
                     discharged_mass_kg=discharged_mass, mass_rate_kg_per_m=mass_rate if np.isfinite(mass_rate) else None)
    volume = None
    if inputs.agro_volume_source:
        trace['method'] = 'direct cumulative volume'
        trace['source'] = inputs.agro_volume_source
        trace['source_provenance'] = inputs.agro_volume_provenance
        if not inputs.agro_volume_provenance:
            return unavailable('direct volume source requires trusted provenance')
        if volume_L is None or volume_unit not in {'L', 'l'}:
            return unavailable('direct volume source missing or unit mismatch (L required)')
        v = np.asarray(volume_L, dtype=float)
        if v.shape != d.shape or not np.isfinite(v).all() or np.any(v < 0):
            return unavailable('nonfinite, negative or insufficient direct volume data')
        if np.any(np.diff(v) < 0) or has_discontinuity(v):
            return unavailable('cumulative volume reset/nonmonotonic trace or discontinuity; validated segmentation required')
        volume = float(v[-1] - v[0])
    elif inputs.agro_flow_source:
        trace.update(method='direct volumetric flow integration', source=inputs.agro_flow_source,
                     source_provenance=inputs.agro_flow_provenance)
        if not inputs.agro_flow_provenance or flow is None or flow_unit not in {'L/s', 'l/s', 'L/min', 'l/min', 'L/h', 'l/h'}:
            return unavailable('flow source requires trusted provenance and confirmed volumetric flow units')
        f = np.asarray(flow, dtype=float)
        t = np.asarray(time_s, dtype=float) if time_s is not None else np.array([])
        if time_unit != 's' or t.shape != d.shape or f.shape != d.shape or not np.isfinite(t).all() or not np.isfinite(f).all() or np.any(f < 0) or np.any(np.diff(t) <= 0):
            return unavailable('nonfinite/negative flow or invalid time window (strictly increasing seconds required)')
        if has_discontinuity(f):
            return unavailable('flow discontinuity: verify operating window')
        divisor = 60 if flow_unit.lower().endswith('/min') else 3600 if flow_unit.lower().endswith('/h') else 1
        volume = float(np.sum((f[1:] + f[:-1]) / 2 * np.diff(t)) / divisor)
    else:
        trace.update(method=mass_trace['policy'], source=source,
                     formula=mass_trace['formula'] + '; volume_L = (mass_first - mass_last) / density_kg_per_L')
        rate = replace(rate, definition='Mass rate [kg/m] / material density [kg/L]. ' + SIGN_CONVENTION)
        if mass_problem:
            return unavailable(mass_problem)
        if inputs.density_kg_per_L is None:
            return unavailable('Material density required (kg/L). Enter the value and its source in Advanced Configuration to calculate L/m.')
        volume = discharged_mass / inputs.density_kg_per_L
    if not np.isfinite(volume) or not np.isfinite(volume / travelled):
        return unavailable('nonfinite transfer volume or rate')
    trace.update(discharged_volume_L=volume, status='available')
    rate = ReportingMetric(**{**asdict(rate), 'value': volume / travelled, 'source': trace['source'],
                              'status': capacity.status if trace['method'] in {'force_inference', 'direct_mass'} else 'confirmed',
                              'interpretation_status': capacity.interpretation_status if trace['method'] in {'force_inference', 'direct_mass'} else 'configured_volume_source',
                              'quality_status': 'valid', 'provenance': trace.get('source_provenance') or capacity.provenance})
    return AgroReport(capacity, rate, trace, mass_values=mass)


def _working_clock_and_reset(time, unit, dataset):
    if (unit != 's' or time is None or time.shape != (dataset.quality.sample_count,)
            or not np.isfinite(time).all() or np.any(np.diff(time) <= 0) or has_discontinuity(time)):
        return 'A continuous, strictly increasing simulation clock is required.', None
    resets = [c for c in dataset.channels if c.source_name == 'Simulation_Reset']
    if len(resets) > 1 or any(np.any(dataset.values[:, dataset.channel_index(c.channel_id)] != 0) for c in resets):
        return 'The simulation reset signal is active, invalid or ambiguous.', None
    return '', resets[0].channel_id if resets else None


def _observed_cycle_rates(report, net_trace, clock_problem, reset_channel):
    """Describe the sampled signal across repeated jumps, without assigning an event cause."""
    jump = net_trace.get('mass_discontinuity')
    if not jump or report.trace['mass_source']['direction'] != 'mixed':
        return ()
    mass = report.mass_values
    steps = np.diff(mass)
    threshold = jump['threshold']
    # Two abrupt drops separated by a gradual rise (or the reverse). A drop
    # spanning several samples is one excursion until the trace recovers.
    for sign in (-1, 1):
        directed = sign * steps
        recovery = np.cumsum((directed < 0) & (directed >= -threshold))
        episodes = recovery[directed > threshold]
        if len(episodes) and episodes[-1] > episodes[0]:
            break
    else:
        return ()
    if clock_problem:
        return ()
    km = report.trace['distance_travelled_m'] / 1000
    if not math.isfinite(km) or km <= 0:
        return ()
    rise = float(steps[steps > 0].sum())
    fall = float(-steps[steps < 0].sum())
    net = float(mass[0] - mass[-1])
    if not all(math.isfinite(v / km) for v in (net, rise, fall)):
        return ()
    summary = (f"Observed rises {rise:,.2f} kg ({rise / km:,.2f} kg/km), "
               f"falls {fall:,.2f} kg ({fall / km:,.2f} kg/km) over {km:,.3f} km. "
               "Physical transfer is unverified.")
    report.trace['observed_payload'] = {
        'distance_km': km, 'net_decrease_kg': net, 'total_rise_kg': rise, 'total_fall_kg': fall,
        'reset_channel': reset_channel, 'summary': summary}
    report.trace['warnings'].append(Diagnostic(
        f'Net payload change {-net / km:+,.2f} kg/km (+ gain / - loss). ' + summary,
        code='observed_payload_change', severity='info', user_visible=False))
    items = (
        (OBSERVED_NET_ID, 'Observed Net Payload Change', net, 'Initial minus final mass. Positive = decrease, negative = increase.'),
        (OBSERVED_RISE_ID, 'Observed Payload Mass Rise', rise, 'Sum of positive sample-to-sample mass changes.'),
        (OBSERVED_FALL_ID, 'Observed Payload Mass Fall', fall, 'Sum of magnitudes of negative sample-to-sample mass changes.'))
    return tuple(replace(report.capacity, metric_id=key, label=label, unit='kg/km', value=value / km,
                         definition=definition + ' Per kilometre travelled in the entire window. '
                         'Sampled mass variation includes any signal noise or modelled resets.')
                 for key, label, value, definition in items)


@dataclass
class WorkingExcursions:
    states: np.ndarray  # 0 on trend, positive 1-based anchor, negative failure code
    last_recovery: np.ndarray  # 1-based sample, zero before the first recovery
    opposing_kg: np.ndarray  # running sum in the current group of excursions
    evidence: dict
    reason: str = ''


@dataclass(frozen=True)
class DepartureExcursion:
    start: int
    turn: int
    recovery: int
    depth_kg: float
    moving_progress_after_recovery_kg: float


def departure_landmarks(mass):
    """Zero-based first change, first turning point and first crossing of the initial mass."""
    steps = np.diff(mass)
    changes = np.flatnonzero(steps)
    if not changes.size:
        return -1, -1, -1
    start = int(changes[0])
    outward = np.sign(steps[start])
    turns = np.flatnonzero(outward * steps < 0)
    crossed = np.flatnonzero(outward * (mass[0] - mass) > WORK_ROUNDOFF_KG)
    return start, int(turns[0]) if turns.size else -1, int(crossed[0]) if crossed.size else -1


def departure_excursion(mass, distance, time, landmarks):
    """Identify a single short stationary displacement recovered during departure.

    Both legs must be resolved. A long stationary hold before the first
    change is immaterial. A hold inside either leg leaves its cause open.
    """
    start, turn, recovery = landmarks
    if recovery < 0 or turn < 0:
        return None
    steps = np.diff(mass)
    depth = abs(float(mass[turn] - mass[start]))
    if (distance[turn] != distance[0] or np.any(steps[start:turn] == 0)
            or depth > WORK_EXCURSION_KG + WORK_ROUNDOFF_KG
            or time[turn] - time[start] > WORK_RECOVERY_S + WORK_ROUNDOFF_S):
        return None
    if (time[recovery] - time[turn] > WORK_RECOVERY_S + WORK_ROUNDOFF_S
            or distance[recovery] <= distance[recovery-1]
            or np.any(np.sign(steps[start]) * steps[turn:recovery] >= 0)):
        return None
    before = distance[turn:recovery]
    if np.any((before > distance[0]) & (distance[turn+1:recovery+1] <= before)):
        return None
    moving = np.diff(distance[recovery:]) > 0
    progress = -np.sign(steps[start]) * steps[recovery:][moving].sum()
    return DepartureExcursion(start, turn, recovery, depth, float(progress))


def analyze_working_excursions(mass, distance, time, direction, departure=None):
    """Audit the validated samples in order. Never shift an open event's anchor."""
    steps = direction * np.diff(mass)
    states = np.zeros(len(mass), dtype=int)
    last_recovery = np.zeros_like(states)
    opposing = np.zeros(len(mass))
    result = WorkingExcursions(states, last_recovery, opposing, {
        'limit_kg': WORK_EXCURSION_KG, 'limit_s': WORK_RECOVERY_S, 'recovered': 0,
        'max_depth_kg': 0., 'max_observed_duration_s': 0.,
    })
    evidence = result.evidence
    recovery = 0
    group_kg = 0.
    if departure is not None:
        recovery = departure.recovery
        group_kg = departure.depth_kg
        opposing[:recovery+1] = np.cumsum(np.r_[0., np.maximum(-steps[:recovery], 0.)])
    anchors = recovery + np.flatnonzero(steps[recovery:] < 0)
    if not anchors.size and departure is None:
        return result
    for anchor in anchors:
        if anchor < recovery:
            continue
        # A full recovery horizon followed by further working progress separates
        # independent events. Closely spaced partial shifts keep the same budget.
        independent = (recovery > 0 and time[anchor]-time[recovery] >= WORK_RECOVERY_S-WORK_ROUNDOFF_S
                       and direction*(mass[anchor]-mass[recovery]) > WORK_ROUNDOFF_KG)
        opposing[recovery:anchor+1] = group_kg
        last_recovery[recovery:anchor+1] = recovery+1 if recovery else 0
        if independent:
            group_kg = 0.
        peak = anchor
        for i in range(anchor+1, len(mass)):
            depth = direction*(mass[anchor]-mass[i])
            if direction*(mass[peak]-mass[i]) > 0:
                peak = i
            elapsed = time[i]-time[anchor]
            group_kg += max(0., -steps[i-1])
            opposing[i] = group_kg
            last_recovery[i] = recovery+1 if recovery else 0
            if anchor == 0 or steps[anchor-1] <= 0 or distance[anchor] <= distance[anchor-1]:
                states[i] = -1
            elif depth > WORK_EXCURSION_KG + WORK_ROUNDOFF_KG:
                states[i] = -2
            elif elapsed > WORK_RECOVERY_S + WORK_ROUNDOFF_S:
                states[i] = -3
            elif distance[i] <= distance[i-1]:
                states[i] = -4
            elif steps[i-1] == 0:
                states[i] = -5
            elif depth < -WORK_ROUNDOFF_KG:
                recovery = i
                last_recovery[i] = i+1
                evidence['recovered'] += 1
            else:
                states[i] = anchor+1
                continue
            break
        # Keep bounded metadata even on very long runs. The support sheet retains
        # sample-level states, while the trace identifies the deepest and failed event.
        peak_depth = float(direction*(mass[anchor]-mass[peak]))
        event = dict(start_sample=int(anchor), start_time_s=float(time[anchor]), start_mass_kg=float(mass[anchor]),
                     peak_time_s=float(time[peak]), depth_kg=peak_depth, end_time_s=float(time[i]),
                     elapsed_s=float(elapsed), end_minus_start_kg=float(mass[i]-mass[anchor]),
                     recovery_confirmed=bool(i == recovery))
        if peak_depth >= evidence['max_depth_kg']:
            evidence.update(max_depth_kg=peak_depth, deepest_event=event)
        evidence['max_observed_duration_s'] = max(evidence['max_observed_duration_s'], float(elapsed))
        if i != recovery:
            code = states[i]
            result.reason = EXCURSION_FAILURES[-code-1] if code < 0 else OPEN_EXCURSION
            evidence['unresolved_event'] = event
            states[i:] = code
            last_recovery[i:] = last_recovery[i]
            opposing[i:] = group_kg
            break
    else:
        last_recovery[recovery:] = recovery+1
        opposing[recovery:] = group_kg
    evidence['largest_group_opposition_kg'] = float(opposing.max())
    if not result.reason and direction*(mass[-1]-mass[0]) <= opposing.max() + WORK_ROUNDOFF_KG:
        result.reason = AMBIGUOUS_PROGRESS
    return result


def working_excursion_states(mass, distance, time, direction):
    """Compatibility view: negative one denotes any rejected interval."""
    return np.maximum(analyze_working_excursions(mass, distance, time, direction).states, -1)


def working_step_flags(mass, distance, direction, excursions=None):
    # One flag per sample describes the outgoing interval. Unchanged stationary
    # samples are neutral; travelled plateaus and reversals end the segment.
    dm, dd = np.diff(mass), np.diff(distance)
    active = (direction * dm > 0) & (dd > 0)
    if excursions is not None:
        active |= excursions[1:] > 0
    return np.r_[np.where(active, 1, np.where((dm == 0) & (dd == 0), 0, -1)), -1]


def _working_payload_window(report, distance, unit, clock_problem, reset_channel, time):
    if report.net_payload_change_per_m is None:
        return {'reason': report.net_rate_warning or report.mass_rate.reason}
    mass = report.mass_values
    if clock_problem:
        return {'reason': clock_problem}

    distance = distance * (1000 if unit == 'km' else 1)
    steps = np.diff(mass)
    excursions = None
    departure = None
    details = {}
    if report.observed_rates:
        threshold = report.trace['net_mass_discharge']['mass_discontinuity']['threshold']
        jumps = steps[np.abs(steps) > threshold]
        if np.all(jumps < 0):
            direction = 1
        elif np.all(jumps > 0):
            direction = -1
        else:
            return {'reason': 'Abrupt changes in both directions obscure the working direction.'}
    elif np.all(steps >= 0):
        direction = 1
    elif np.all(steps <= 0):
        direction = -1
    else:
        direction = int(np.sign(steps[np.flatnonzero(steps)[0]]))
        if report.trace['mass_source']['policy'] != 'force_inference':
            return {'reason': MIXED_WORK_REASON}
        departure = departure_excursion(mass, distance, time, departure_landmarks(mass))
        if departure is not None:
            direction = -direction
        events = analyze_working_excursions(mass, distance, time, direction, departure)
        details = {'excursion_evidence': events.evidence, 'candidate_direction': direction,
                   'reset_channel': reset_channel}
        if departure is not None:
            details['departure_excursion'] = {
                **asdict(departure), 'start_time_s': float(time[departure.start]),
                'turn_time_s': float(time[departure.turn]), 'recovery_time_s': float(time[departure.recovery]),
                'stationary_change_kg': float(mass[departure.turn] - mass[departure.start]),
            }
        if events.reason:
            return {**details, 'reason': MIXED_WORK_REASON + ' ' + events.reason}
        excursions = events.states

    flags = working_step_flags(mass, distance, direction, excursions)
    active = np.flatnonzero(flags == 1)
    if not active.size:
        if not report.observed_rates and report.trace['mass_source']['policy'] == 'force_inference':
            details.update(candidate_direction=direction if np.any(steps) else 0, reset_channel=reset_channel)
        return {**details, 'reason': 'No moving loading or unloading segment was observed.'}
    start = int(active[0])
    stop = start + int(np.flatnonzero(flags[start:] == -1)[0])
    start_m = float(distance[start])
    end_m = min(start_m + WORK_DISTANCE_M, float(distance[stop]))
    span = end_m - start_m
    if span <= 0:
        return {'reason': 'Positive working distance is required.'}
    samples = distance[start:stop+1]
    lower = start + int(np.searchsorted(samples, end_m, side='right')) - 1
    end_mass = float(np.interp(end_m, samples, mass[start:stop+1]))
    delta = end_mass - float(mass[start])
    if departure is not None:
        if direction * delta <= departure.depth_kg + WORK_ROUNDOFF_KG:
            return {**details, 'reason': DEPARTURE_PROGRESS}
        # A crossing cannot corroborate itself. Later stationary transfers cannot
        # supply the directional advance needed to clear the existing group budget.
        crossing_gain = direction * (mass[departure.recovery] - mass[0])
        needed = max(0., events.evidence['largest_group_opposition_kg'] - crossing_gain)
        if departure.moving_progress_after_recovery_kg <= needed + WORK_ROUNDOFF_KG:
            return {**details, 'reason': DEPARTURE_WORK_UNCONFIRMED}
    if excursions is not None and direction * delta <= 0:
        return {**details, 'reason': 'Working endpoint mass does not support the observed direction.'}
    if excursions is not None:
        details['recovered_excursions'] = details['excursion_evidence']['recovered']
    return {**details, 'rate_kg_per_m': delta / span, 'direction': direction, 'start_sample': start,
            'segment_end_sample': stop, 'endpoint_lower_sample': lower, 'start_m': start_m,
            'end_m': end_m, 'distance_m': span, 'start_mass_kg': float(mass[start]),
            'end_mass_kg': end_mass, 'mass_change_kg': delta,
            'reset_channel': reset_channel, 'reason': ''}


def calculate_reporting_kpis(statistics_result, metadata):
    """Resolve exact raw channels; do not mistake the legacy mass channel for liters."""
    dataset = statistics_result.dataset
    resolved = statistics_result.resolution.resolved

    def semantic(name):
        item = resolved.get(name)
        if item is None:
            return None, None
        return dataset.values[:, dataset.channel_index(item.channel.channel_id)], item.effective_unit

    def direct(source):
        if 'fuel' in source.casefold():
            return None, None  # Fuel consumption is never an agrochemical volume source.
        matches = [c for c in dataset.channels if c.source_name == source]
        if len(matches) != 1:
            return None, None
        c = matches[0]
        return dataset.values[:, dataset.channel_index(c.channel_id)], c.unit

    inputs = metadata.reporting_inputs
    d, du = semantic('track_distance')
    t, tu = semantic('track_time')
    source = inputs.agro_mass_source
    source_item = resolved.get(source) if source else None
    if source_item is not None:
        selected, selected_unit = semantic(source)
    else:
        selected, selected_unit = direct(source) if source else (None, None)
    inferred = inputs.agro_mass_source_policy == 'force_inference'
    v, vu = direct(inputs.agro_volume_source) if inputs.agro_volume_source else (None, None)
    f, f_unit = direct(inputs.agro_flow_source) if inputs.agro_flow_source else (None, None)
    report = calculate_agro_kpis(d, du, inputs=inputs,
        force_N=selected if inferred else None, force_unit=selected_unit if inferred else None,
        mass_kg=None if inferred else selected, mass_unit=None if inferred else selected_unit,
        volume_L=v, volume_unit=vu, flow=f, flow_unit=f_unit, time_s=t, time_unit=tu,
        source_name=source_item.channel.source_name if source_item else source,
        source_sha256=dataset.quality.source_sha256)
    # The legacy kg/km KPI uses the final distance counter, including on mixed runs.
    metric, net_trace = calculate_net_mass_discharge_rate(report.mass_values, 'kg', d, du)
    mass_trace = report.trace['mass_source']
    metric = ReportingMetric(**{**asdict(metric), 'source': report.capacity.source,
        'status': report.capacity.status if metric.value is not None else 'unavailable',
        'interpretation_status': report.capacity.interpretation_status,
        'quality_status': report.capacity.quality_status if metric.value is not None else 'unavailable',
        'provenance': report.capacity.provenance,
        'definition': metric.definition + ' Opposing transfers cancel. ' + mass_trace['assumption']})
    if metric.value is None and report.mass_values is None:
        metric = ReportingMetric(**{**asdict(metric), 'reason': report.capacity.reason})
    net_trace.update(mass_expression=mass_trace['formula'], source=report.capacity.source,
                     interpretation_status=mass_trace['interpretation_status'], provenance=mass_trace['provenance'])
    unconfirmed = inferred and mass_trace['interpretation_status'] != 'user_confirmed'
    resolved_source_name = source_item.channel.source_name if source_item else source
    net_trace['warnings'].append(Diagnostic(mass_trace['assumption']
        + f'; source: {resolved_source_name} [{selected_unit}]; formula: {mass_trace["formula"]}',
        code='force_interpretation_unconfirmed' if unconfirmed else 'simulation_mass_interpretation',
        severity='info', user_visible=False))
    clock_problem, reset_channel = _working_clock_and_reset(t, tu, dataset)
    observed = _observed_cycle_rates(report, net_trace, clock_problem, reset_channel)
    report = AgroReport(report.capacity, report.rate, report.trace, metric, report.mass_values, observed)
    report.trace['net_mass_discharge'] = net_trace
    window = _working_payload_window(report, d, du, clock_problem, reset_channel, t)
    report.trace['working_payload_window'] = window
    if 'rate_kg_per_m' in window and (window.get('recovered_excursions') or window.get('departure_excursion')):
        # Preserve strict legacy values but qualify their sign-based diagnostics.
        old_reason = report.mass_rate.reason
        qualifier = ('a recovered stationary change at departure.' if window.get('departure_excursion')
                     else 'a recovered reversal.')
        strict_reason = Diagnostic('Full-route transfer rates require monotonic mass. The inferred mass has '
                                   + qualifier, code='payload_raw_mass_reversal',
                                   severity='info', user_visible=False)
        report.trace['mass_rate_reason'] = strict_reason
        if report.rate.reason == old_reason:
            report = replace(report, rate=replace(report.rate, reason=strict_reason))
        report.trace['warnings'] = [strict_reason if w == old_reason else w for w in report.trace['warnings']]
        net_trace['warnings'] = [Diagnostic('The full-route net rate includes opposing sample increments.',
                                            code='payload_net_cancellation', severity='info', user_visible=False)
                                 if w == MIXED_NET_WARNING else w for w in net_trace['warnings']]
    if 'rate_kg_per_m' in window:
        departure = window.get('departure_excursion')
        qualification = (f" At departure, the inferred mass recovered a stationary change of "
                         f"{departure['depth_kg']:.6g} kg. Its physical cause is unverified."
                         if departure else '')
        report.trace['warnings'].append(Diagnostic(
            f"{WORK_LABEL}: {1000 * window['rate_kg_per_m']:+,.2f} kg/km "
            f"over the first {window['distance_m']:,.2f} working metres." + qualification,
            code='payload_working_rate', severity='info'))
    elif report.net_payload_change_per_m is not None:
        report.trace['warnings'].append(Diagnostic(
            f"{WORK_LABEL} unavailable: {window['reason']}", code='payload_working_rate_unavailable'))
    report.trace['warnings'].extend(w for w in net_trace['warnings'] if w not in report.trace['warnings'])
    matches = ([source_item.channel] if source_item else [c for c in dataset.channels if c.source_name == source])
    report.trace['mass_source'].update(
        raw_header=matches[0].source_name if len(matches) == 1 else source,
        raw_unit=matches[0].unit if len(matches) == 1 else None,
        effective_unit=selected_unit,
        raw_channel_id=matches[0].channel_id if len(matches) == 1 else None,
        resolution='resolved' if selected is not None else 'missing, ambiguous or unit-incompatible')
    report.trace['analysis_window'] = {'first_sample': 0, 'last_sample': dataset.quality.sample_count - 1,
                                      'time_start': dataset.quality.time_start, 'time_end': dataset.quality.time_end,
                                      'time_unit': dataset.quality.time_unit, 'selection': 'entire report source window'}
    report.trace['distance_source'] = resolved['track_distance'].channel.source_name if 'track_distance' in resolved else None
    legacy = statistics_result.profile.math_by_semantic_name().get('agrochemical_discharge')
    if legacy:
        report.trace['preserved_legacy_mass_expression'] = legacy.expression
    force_resolved = resolved.get('agrochemical_discharge_force')
    report.trace['force_source'] = ({
        'raw_header': force_resolved.channel.source_name,
        'raw_unit': force_resolved.channel.unit,
        'effective_unit': force_resolved.effective_unit,
        'semantic_mapping': force_resolved.definition.semantic_name,
        'physical_interpretation_supported': mass_trace['interpretation_status'] == 'user_confirmed',
        'interpretation_provenance': mass_trace['physical_validation_provenance'],
    } if force_resolved else None)
    for key, source in (('direct_volume', inputs.agro_volume_source), ('direct_flow', inputs.agro_flow_source)):
        if source:
            matches = [c for c in dataset.channels if c.source_name == source]
            report.trace[key + '_resolution'] = {
                'raw_header': source, 'matches': len(matches),
                'raw_unit': matches[0].unit if len(matches) == 1 else None,
                'status': 'resolved' if len(matches) == 1 else 'ambiguous' if matches else 'missing',
            }
    return report


def reporting_metric_rows(result, metadata):
    """One display registry for both renderers; legacy numeric metrics stay intact."""
    rows = []
    inputs = metadata.reporting_inputs
    if result.profile.metadata.powertrain in {'electric', 'hybrid'} or inputs.battery_mass_kg is not None:
        rows.append({'metric_id': 'battery_mass_kg', 'label': 'Battery Pack Mass', 'ppt_label': 'BATTERY PACK MASS',
                     'value': inputs.battery_mass_kg, 'unit': 'kg', 'display': inputs.battery_card_display,
                     'status': inputs.battery_mass_status, 'reason': 'Battery pack mass not specified' if inputs.battery_mass_kg is None else '',
                     'source': inputs.battery_mass_provenance or 'Not specified', 'definition': 'Reporting metadata only; no vehicle/energy recalculation'})
    if result.reporting_agro is not None:
        metrics = (result.reporting_agro.capacity, result.reporting_agro.rate, result.reporting_agro.mass_rate,
                   result.reporting_agro.net_mass_rate, *result.reporting_agro.observed_rates)
        for metric in metrics:
            if metric is None:
                continue
            display = 'N/A'
            if metric.value is not None:
                display = (f'{metric.value:,.2f} {metric.unit}' if metric is result.reporting_agro.capacity
                           else f'{metric.value:.2f} {metric.unit}' if metric.unit == 'kg/km'
                           else f'{metric.value:.6g} {metric.unit}')
            ppt_label = metric.label.upper().removesuffix(' (INFERRED)')
            if metric is result.reporting_agro.net_mass_rate and metric.value is not None:
                # Leave room for the direction qualifier on the existing KPI card.
                if result.reporting_agro.trace['net_mass_discharge']['direction'] in {'charging', 'mixed'}:
                    ppt_label = ppt_label.replace('LOADING/UNLOADING RATE', 'RATE', 1)
            rows.append({**asdict(metric), 'ppt_label': ppt_label,
                         'display': display,
                         'number_format': ('#,##0.00' if metric is result.reporting_agro.capacity or metric.unit == 'kg/km' else _rate_number_format(metric.value)),
                         'status': metric.status})
    autonomy = result.battery_autonomy
    if autonomy is not None:
        definition = ('Initial stored energy at 85% SOC × elapsed minutes / '
                      '(net depletion in kWh × 60 × correction factor). '
                      f'Factor {autonomy.inputs.battery_autonomy_correction_factor:g} follows Househam NQ4. '
                      'Its physical interpretation is unspecified. ' + autonomy.cycle_note)
        if result.profile.metadata.powertrain == 'hybrid':
            definition += ' Hybrid net depletion includes generator operation. Full-vehicle endurance is undetermined.'
        rows.append({'metric_id': AUTONOMY_ID, 'label': AUTONOMY_LABEL, 'ppt_label': 'Battery Autonomy (85% Initial SOC)',
                     'unit': 'h', 'value': autonomy.hours, 'display': autonomy.display, 'number_format': '0.00',
                     'status': 'unavailable' if autonomy.hours is None else 'extrapolated',
                     'source': 'Battery Energy, paired initial SOC and elapsed Track Time',
                     'definition': definition, 'reason': autonomy.reason, 'warning': autonomy.warning})
    return rows


def presentation_reporting_rows(result, metadata):
    rows = reporting_metric_rows(result, metadata)
    agro = result.reporting_agro
    if agro is not None:
        rate = agro.working_window.get('rate_kg_per_m')
        value = rate * 1000 if rate is not None else None
        display = 'N/A' if value is None else '0.00 kg/km' if value == 0 else f'{value:+.2f} kg/km'
        rows.append(dict(metric_id=WORK_PER_KM, label=WORK_LABEL, ppt_label=WORK_LABEL.upper(),
                         value=value, unit='kg/km', display=display, source=agro.capacity.source,
                         definition=WORK_DEFINITION, status=agro.capacity.status if value is not None else 'unavailable',
                         reason=agro.working_window['reason']))
    return rows


def _rate_number_format(value):
    """Excel precision corresponding to the shared six-significant-digit display."""
    if value is None:
        return 'General'
    if 'e' in f'{value:.6g}':
        return '0.00000E+00'
    places = max(0, 5 - math.floor(math.log10(abs(value)))) if value else 5
    return '0' + ('.' + '0' * places if places else '')

"""Live Statistics agro values; Python reporting remains the numerical reference."""
import math

import numpy as np
from openpyxl.utils import get_column_letter, quote_sheetname

from .agro_reporting import (NET_PER_KM, NET_RATE_LABEL, OBSERVED_FALL_ID, OBSERVED_NET_ID,
                             OBSERVED_RISE_ID, PAYLOAD_CHANGE_DEFINITION, PAYLOAD_CHANGE_LABEL,
                             WORK_DEFINITION, WORK_DISTANCE_M, WORK_LABEL, WORK_PER_KM,
                             WORK_PER_M, WORK_VOLUME, WORK_EXCURSION_KG, WORK_RECOVERY_S,
                             WORK_ROUNDOFF_KG, WORK_ROUNDOFF_S, AMBIGUOUS_PROGRESS,
                             MIXED_WORK_REASON, OPEN_EXCURSION, EXCURSION_FAILURES,
                             DEPARTURE_PROGRESS, DEPARTURE_WORK_UNCONFIRMED, departure_excursion, departure_landmarks,
                             reporting_metric_rows, analyze_working_excursions, working_step_flags)
from .excel_formulas import write_formula


MAX_PAYLOAD = 'payload_max_observed_kg'
NET_PER_M = 'payload_net_mass_rate_kg_per_m'
RISE_PER_M = 'payload_mass_increase_kg_per_m'
FALL_PER_M = 'payload_mass_decrease_kg_per_m'
NET_VOLUME = 'payload_net_volume_rate_L_per_m'
THROUGHPUT = 'payload_volumetric_throughput_L_per_m'
DENSITY_REQUIRED = 'Material density required (kg/L).'


def excel_reporting_rows(result, metadata):
    """Keep legacy dependencies addressable and expose one six-row payload block."""
    rows = reporting_metric_rows(result, metadata)
    agro = result.reporting_agro
    if agro is None:
        return rows
    legacy = {m.metric_id for m in (agro.capacity, agro.mass_rate, agro.net_mass_rate,
                                    agro.rate, *agro.observed_rates) if m is not None}
    for row in rows:
        if row['metric_id'] in legacy:
            row['compatibility_only'] = True

    mass = agro.mass_values
    travelled = agro.trace.get('distance_travelled_m')
    net = agro.net_payload_change_per_m
    rise = fall = None
    if net is not None:
        steps = np.diff(mass)
        rise = float(steps[steps > 0].sum() / travelled)
        fall = float(steps[steps < 0].sum() / travelled)
    reason = agro.net_mass_rate.reason if agro.net_mass_rate else agro.mass_rate.reason
    definition = 'Across the full travelled distance (end minus start distance). '
    observation = ' Physical transfer is unverified.' if agro.observed_rates else ''
    public = []

    def add(key, label, value, unit, metric, explanation, unavailable='', fmt='+#,##0.000000;-#,##0.000000;0.000000'):
        public.append(dict(metric_id=key, label=label, value=value, unit=unit,
                           source=metric.source, status=metric.status if value is not None else 'unavailable',
                           definition=explanation + (observation if key != MAX_PAYLOAD and key != THROUGHPUT else ''),
                           reason=unavailable if value is None else '', number_format=fmt))

    add(MAX_PAYLOAD, agro.capacity.label, agro.capacity.value, 'kg', agro.capacity,
        agro.capacity.definition, agro.capacity.reason, '#,##0.00')
    window = agro.working_window
    rate = window.get('rate_kg_per_m')
    detail = WORK_DEFINITION
    if rate is not None:
        detail += f" At export: {window['start_m']:.3f} to {window['end_m']:.3f} m on the distance counter."
    if window.get('departure_excursion'):
        detail += (f" At export, a stationary opposing change of {window['departure_excursion']['depth_kg']:.6g} kg "
                   "recovered during departure. Its physical cause is unverified.")
    if window.get('recovered_excursions'):
        ev = window['excursion_evidence']
        detail += (f" Recovered excursions at export: {window['recovered_excursions']}. "
                   f"Maximum displacement {ev['max_depth_kg']:.6g} kg, "
                   f"longest observed recovery {ev['max_observed_duration_s']:.6g} s.")
    add(WORK_PER_M, WORK_LABEL, rate, 'kg/m', agro.capacity, detail, window['reason'])
    add(WORK_PER_KM, WORK_LABEL, None if rate is None else rate * 1000, 'kg/km', agro.capacity,
        detail, window['reason'], '+#,##0.00;-#,##0.00;0.00')
    add(RISE_PER_M, 'Payload Mass Increase per Route Metre', rise, 'kg/m', agro.capacity,
        definition + 'Sum of positive sample changes in the mapped payload mass.', reason)
    add(FALL_PER_M, 'Payload Mass Decrease per Route Metre', fall, 'kg/m', agro.capacity,
        definition + 'Sum of negative sample changes in the mapped payload mass.', reason)
    inputs = metadata.reporting_inputs
    if inputs.agro_volume_source or inputs.agro_flow_source:
        add(THROUGHPUT, 'Payload Volumetric Throughput', agro.rate.value, 'L/m', agro.rate,
            agro.rate.definition, agro.rate.reason, '#,##0.000000')
    else:
        density = inputs.density_kg_per_L
        volume = rate / density if rate is not None and density is not None else None
        add(WORK_VOLUME, 'Payload Working Volume Rate', volume, 'L/m', agro.capacity,
            'Signed working mass rate divided by specified material density [kg/L].',
            window['reason'] if rate is None else DENSITY_REQUIRED)
    # Keep the former full-route rows addressable under their original IDs.
    visible_count = len(public)
    add(NET_PER_M, PAYLOAD_CHANGE_LABEL, net, 'kg/m', agro.capacity, PAYLOAD_CHANGE_DEFINITION, reason)
    add(NET_PER_KM, PAYLOAD_CHANGE_LABEL, None if net is None else 1000 * net, 'kg/km', agro.capacity,
        PAYLOAD_CHANGE_DEFINITION + ' The kg/m value is multiplied by 1,000.', reason, '+#,##0.00;-#,##0.00;0.00')
    if not (inputs.agro_volume_source or inputs.agro_flow_source):
        volume = net / density if net is not None and density is not None else None
        add(NET_VOLUME, 'Net Payload Volume Rate', volume, 'L/m', agro.capacity,
            'Signed net mass rate [kg/m] divided by the specified material density [kg/L].',
            reason if net is None else DENSITY_REQUIRED)
    for row in public[visible_count:]:
        row['compatibility_only'] = True
    last = max(i for i, row in enumerate(rows) if row.get('compatibility_only'))
    return rows[:last+1] + public + rows[last+1:]


def write_agro_statistics_formulas(workbook, result, metadata, report_channels=()):
    agro = result.reporting_agro
    if agro is None:
        return
    metrics = tuple(m for m in (agro.capacity, agro.rate, agro.mass_rate, agro.net_mass_rate, *agro.observed_rates) if m is not None)
    formulas = {metric.metric_id: '="N/A"' for metric in metrics}
    support = _Support(workbook['Formula Support'], result.dataset.quality.sample_count)

    def source_values(name):
        item = result.resolution.resolved.get(name)
        channel = item.channel if item else next(c for c in result.dataset.channels if c.source_name == name)
        return result.dataset.values[:, result.dataset.channel_index(channel.channel_id)]

    first_row = len(result.statistics) + len(result.kpis) + 8
    rows = excel_reporting_rows(result, metadata)
    positions = {item['metric_id']: row for row, item in enumerate(rows, first_row)}
    net_cell = f'C{positions[NET_PER_M]}'
    work_cell = f'C{positions[WORK_PER_M]}'
    for key in (WORK_PER_M, WORK_PER_KM, WORK_VOLUME, MAX_PAYLOAD, NET_PER_M, NET_PER_KM, RISE_PER_M, FALL_PER_M, NET_VOLUME, THROUGHPUT):
        formulas[key] = '="N/A"'
    formulas[WORK_PER_KM] = f'=IF(ISNUMBER({work_cell}),{work_cell}*1000,"N/A")'
    formulas[MAX_PAYLOAD] = f'=C{positions[agro.capacity.metric_id]}'
    formulas[NET_PER_KM] = f'=IF(ISNUMBER({net_cell}),{net_cell}*1000,"N/A")'
    formulas[THROUGHPUT] = f'=C{positions[agro.rate.metric_id]}'
    mass_guard = None
    direction_suffix = None
    work_diagnostic = None
    binding = getattr(workbook, '_report_agro_source', {})
    if agro.mass_values is not None:
        mass = support.extent(binding['mass'])
        raw = support.extent(binding['raw'])
        minimum_max = '>0' if agro.trace['mass_source']['policy'] == 'force_inference' else '>=0'
        mass_guard = f'{support.complete(raw)},{support.complete(mass)},MAX({mass}){minimum_max}'
        formulas[agro.capacity.metric_id] = support.checked(mass_guard, f'MAX({mass})')

    d_item = result.resolution.resolved.get('track_distance')
    if d_item is not None and d_item.effective_unit in {'m', 'km'} and support.end >= 6:
        distance_values = source_values('track_distance')
        scale = 1000 if d_item.effective_unit == 'km' else 1
        if agro.mass_values is not None:
            source_distance = support.extent(binding['distance'])
            distance = support.vector('Agro travelled-distance input [m]', distance_values * scale,
                lambda row: f'IF(ISNUMBER({support.at(source_distance, row)}),{support.at(source_distance, row)}*{scale},"N/A")')
        else:
            # Direct volume/flow can remain valid without a mass source.
            distance = support.vector('Agro cumulative distance [m]: ' + d_item.channel.source_name,
                                      distance_values * scale)
        travelled = f'({support.at(distance, support.end)}-{support.at(distance, 5)})'
        distance_guard = (f'{support.complete(distance)},MIN({distance})>=0,{travelled}>0,'
                          f'{support.monotonic(distance)},{support.no_jump(distance, distance_values * scale)}')
        if mass_guard is not None:
            absolute_steps = support.nonzero_steps(mass, agro.mass_values)
            mass_steps = support.jump_guard(absolute_steps)
            increasing = support.monotonic(mass)
            decreasing = support.monotonic(mass, decreasing=True)
            single_direction = f'OR({decreasing},{increasing})'
            rate_guard = f'{mass_guard},MIN({mass})>=0,{distance_guard},{mass_steps}'
            lost_mass = f'({support.at(mass, 5)}-{support.at(mass, support.end)})'
            # The net kg/km KPI deliberately uses the final counter rather than
            # travelled distance, and permits intermediate refills with warnings.
            if agro.net_mass_rate is not None:
                final_distance = support.at(distance, support.end)
                formulas[agro.net_mass_rate.metric_id] = support.checked(rate_guard, f'{lost_mass}/({final_distance}/1000)')
                direction_suffix = f'IF({decreasing},"",IF({increasing}," (filling)"," (mixed)"))'
            public_guard = rate_guard
            after, before = support.adjacent(mass)
            rise = f'SUMPRODUCT(--({after}>{before}),({after}-{before}))'
            fall = f'SUMPRODUCT(--({after}<{before}),({before}-{after}))'
            window = agro.working_window
            eligible = 'rate_kg_per_m' in window or 'candidate_direction' in window
            if agro.observed_rates or eligible:
                columns = {c.channel_id: i for i, c in enumerate(report_channels, 1)}
                def sample_extent(name, values):
                    if name in columns:
                        return support.extent((workbook.worksheets[0], columns[name]))
                    return support.vector('Observed payload input: ' + name, values)

                time_values = source_values('track_time')
                times = sample_extent('track_time', time_values)
                clock_guard = (f'{support.complete(times)},{support.monotonic(times, strict=True)},'
                               f'{support.no_jump(times, time_values)}')
                guard = f'{mass_guard},MIN({mass})>=0,{distance_guard},{clock_guard}'
                reset_id = (window if eligible else agro.trace['observed_payload'])['reset_channel']
                if reset_id:
                    values = result.dataset.values[:, result.dataset.channel_index(reset_id)]
                    reset = sample_extent(reset_id, values)
                    guard += f',{support.complete(reset)},MIN({reset})=0,MAX({reset})=0'
                if eligible:
                    excursions = states = None
                    departure_depth = None
                    direction = window.get('direction', window.get('candidate_direction'))
                    live_direction = direction
                    if agro.observed_rates:
                        work_guard = guard + ',' + _recurring_event_guard(support, mass, agro, absolute_steps)
                    elif agro.trace['mass_source']['policy'] == 'force_inference':
                        metres = distance_values * scale
                        live_direction, departure_end, departure_depth, moving_gain, departure = _departure_formulas(
                            support, mass, distance, times, agro.mass_values, metres, time_values)
                        events = analyze_working_excursions(agro.mass_values, metres, time_values, direction, departure)
                        states = events.states
                        excursions, opposition = _excursion_columns(support, mass, distance, times,
                                                                     live_direction, events, departure_end)
                        last = support.at(excursions, support.end)
                        progress = f'(-{live_direction}*{lost_mass})'
                        ambiguous = (f'AND(MAX({opposition})>0,'
                                     f'{progress}<=MAX({opposition})+{WORK_ROUNDOFF_KG})')
                        work_guard = f'{guard},{mass_steps},{last}=0,NOT({ambiguous})'
                        crossing_gain = f'{live_direction}*(INDEX({mass},MAX(1,{departure_end}))-{support.at(mass, 5)})'
                        needed = f'MAX(0,MAX({opposition})-({crossing_gain}))'
                        unconfirmed = f'AND({departure_end}>0,{moving_gain}<={needed}+{WORK_ROUNDOFF_KG})'
                        work_guard += f',NOT({unconfirmed})'
                        reasons = ','.join(f'"{msg}"' for msg in EXCURSION_FAILURES)
                        explanation = (f'IF({last}<0,CHOOSE(-{last},{reasons}),'
                                       f'IF({last}>0,"{OPEN_EXCURSION}","{AMBIGUOUS_PROGRESS}"))')
                        snapshot = support.parameter(next(row['definition'] for row in rows if row['metric_id'] == WORK_PER_M),
                                                     'Working-window definition and evidence at export')
                    else:
                        work_guard = f'{guard},{mass_steps},{single_direction}'
                    formulas[WORK_PER_M], flags, change = _working_formula(support, mass, distance, agro.mass_values,
                                                                   distance_values * scale, window, work_guard,
                                                                   excursions, states, direction, live_direction, departure_depth)
                    if excursions:
                        work_diagnostic = (f'IF(NOT(AND({clock_guard})),"A continuous, strictly increasing simulation clock is required.",'
                                           f'IF(NOT(AND({guard},{mass_steps})),"Check mass, distance and reset inputs.",'
                                           f'IF(OR({last}<>0,{ambiguous}),"{MIXED_WORK_REASON} "&{explanation},'
                                           f'IF(COUNTIF({flags},1)=0,"No moving loading or unloading segment was observed.",'
                                           f'IF(AND({departure_end}>0,{live_direction}*{change}<={departure_depth}+{WORK_ROUNDOFF_KG}),'
                                           f'"{DEPARTURE_PROGRESS}",IF({unconfirmed},"{DEPARTURE_WORK_UNCONFIRMED}",'
                                           f'"Working endpoint mass does not support the observed direction."))))))')
            if agro.observed_rates:
                public_guard = guard
                for key, amount in ((OBSERVED_NET_ID, lost_mass), (OBSERVED_RISE_ID, rise), (OBSERVED_FALL_ID, fall)):
                    formulas[key] = support.checked(guard, f'{amount}/({travelled}/1000)')
            for key, amount in ((NET_PER_M, '-' + lost_mass), (RISE_PER_M, rise), (FALL_PER_M, '-' + fall)):
                formulas[key] = support.checked(public_guard, f'{amount}/{travelled}')
            diagnostic_guard = f'{rate_guard},{single_direction}'
            formulas[agro.mass_rate.metric_id] = support.checked(diagnostic_guard, f'{lost_mass}/{travelled}')
            if not metadata.reporting_inputs.agro_volume_source and not metadata.reporting_inputs.agro_flow_source:
                density = support.parameter(metadata.reporting_inputs.density_kg_per_L,
                    'Agro density [kg/L]; ' + (metadata.reporting_inputs.density_provenance or 'not supplied'))
                formulas[WORK_VOLUME] = support.checked(
                    f'ISNUMBER({work_cell}),ISNUMBER({density}),{density}>0', f'{work_cell}/{density}')
                formulas[NET_VOLUME] = support.checked(
                    f'ISNUMBER({net_cell}),ISNUMBER({density}),{density}>0', f'{net_cell}/{density}')
                formulas[agro.rate.metric_id] = support.checked(
                    f'{diagnostic_guard},ISNUMBER({density}),{density}>0',
                    f'{lost_mass}/({density}*{travelled})')

        # Preserve existing explicitly selected volumetric modes. They must never
        # silently switch to mass/density when their configured source is invalid.
        if agro.rate.value is not None and agro.trace['method'] in {
                'direct cumulative volume', 'direct volumetric flow integration'}:
            inputs = metadata.reporting_inputs
            name = inputs.agro_volume_source or inputs.agro_flow_source
            values = source_values(name)
            volume_source = support.vector('Agro configured volume/flow: ' + name, values)
            guard = f'{distance_guard},{support.complete(volume_source)},MIN({volume_source})>=0'
            guard += ',' + support.no_jump(volume_source, values)
            if inputs.agro_volume_source:
                guard += ',' + support.monotonic(volume_source)
                volume = f'({support.at(volume_source, support.end)}-{support.at(volume_source, 5)})'
            else:
                times = support.vector('Agro flow time [s]', source_values('track_time'))
                guard += f',{support.complete(times)},{support.monotonic(times, strict=True)}'
                next_f, previous_f = support.adjacent(volume_source)
                next_t, previous_t = support.adjacent(times)
                unit = agro.trace['direct_flow_resolution']['raw_unit'].lower()
                divisor = 60 if unit.endswith('/min') else 3600 if unit.endswith('/h') else 1
                volume = f'SUMPRODUCT(({next_f}+{previous_f})/2,({next_t}-{previous_t}))/{divisor}'
            formulas[agro.rate.metric_id] = support.checked(guard, f'({volume})/{travelled}')

    for row, item in enumerate(rows, first_row):
        if item['metric_id'] in formulas:
            key = item['metric_id']
            write_formula(workbook['Statistics'].cell(row, 3), formulas[key],
                          item['value'] if item['value'] is not None else 'N/A')
            if work_diagnostic and key in (WORK_PER_M, WORK_PER_KM, WORK_VOLUME):
                sheet = workbook['Statistics']
                write_formula(sheet.cell(row, 5), f'=IF(ISNUMBER(C{row}),"{agro.capacity.status}","unavailable")',
                              item['status'])
                # The distance and event evidence in the definition describe the
                # export. The current availability/rejection follows live inputs.
                note = f'IF(ISNUMBER(C{row}),{snapshot},{work_diagnostic})'
                if key == WORK_VOLUME:
                    work_note = f'G{positions[WORK_PER_M]}'
                    note = (f'IF(ISNUMBER(C{row}),"{item["definition"]}",'
                            f'IF(ISNUMBER({work_cell}),"{DENSITY_REQUIRED}",{work_note}))')
                write_formula(sheet.cell(row, 7), f'=IFERROR({note},"Check working-rate inputs.")',
                              item['definition'] if item['value'] is not None else item['reason'])
            if agro.net_mass_rate and key == agro.net_mass_rate.metric_id and direction_suffix is not None:
                write_formula(workbook['Statistics'].cell(row, 2),
                              f'="{NET_RATE_LABEL}"&IF(ISNUMBER(C{row}),{direction_suffix},"")',
                              agro.net_mass_rate.label)


def _recurring_event_guard(support, mass, agro, absolute_steps):
    # Recheck the observed-cycle classification when a workbook input is edited.
    direction = agro.working_window['direction']
    threshold = agro.trace['net_mass_discharge']['mass_discontinuity']['threshold']
    cutoff = support.scalar('Abrupt payload change threshold [kg]', f'20*MEDIAN({absolute_steps})', threshold)
    dm = direction * np.diff(agro.mass_values)
    codes = np.r_[np.where(np.abs(dm) > threshold, 2*np.sign(dm), np.sign(dm)), 0]

    def event_code(row):
        if row == support.end:
            return '0'
        step = f'({support.at(mass, row+1)}-{support.at(mass, row)})'
        return f'{direction}*SIGN({step})*IF(ABS({step})>{cutoff},2,1)'

    events = support.vector('Cycle steps: +1 working, -2 abrupt opposite event', codes, event_code)
    first = int(np.flatnonzero(codes == -2)[0])
    recovery = first + int(np.flatnonzero(codes[first:] == 1)[0])
    first_ref = support.scalar('First abrupt opposite event', f'MATCH(-2,{events},0)', first+1)
    last = f'INDEX({events},ROWS({events}))'
    recovery_ref = support.scalar('First gradual recovery after event',
                                  f'{first_ref}+MATCH(1,INDEX({events},{first_ref}):{last},0)-1', recovery+1)
    return (f'COUNT({absolute_steps})>=5,COUNTIF({events},2)=0,'
            f'COUNTIF(INDEX({events},{recovery_ref}):{last},-2)>0')


def _departure_formulas(support, mass, distance, times, values, metres, seconds):
    """Re-evaluate the stationary outward leg and its observed recovery on source edits."""
    landmarks = departure_landmarks(values)
    departure = departure_excursion(values, metres, seconds, landmarks)
    start_i, turn_i, cross_i = landmarks
    signs = np.sign(np.diff(values, prepend=values[0]))
    steps = support.vector('Observed payload step sign (incoming interval)', signs,
        lambda r: '0' if r == 5 else f'SIGN({support.at(mass, r)}-{support.at(mass, r-1)})')
    start = support.scalar('Start of first payload change (1-based, 0 if absent)',
        f'IFERROR(MATCH(TRUE,INDEX({steps}<>0,0),0)-1,0)', start_i+1)
    raw_sign = int(signs[start_i+1])
    outward = support.scalar('First observed payload direction', f'INDEX({steps},{start}+1)', raw_sign)
    turn = support.scalar('First payload turning point (1-based, 0 if absent)',
        f'IFERROR(MATCH(-{outward},{steps},0)-1,0)', turn_i+1)
    initial = support.at(mass, 5)
    cross = support.scalar('First observed crossing of initial mass (1-based, 0 if absent)',
        f'IFERROR(MATCH(TRUE,INDEX({outward}*({initial}-{mass})>{WORK_ROUNDOFF_KG},0),0),0)', cross_i+1)
    depth = f'ABS(INDEX({mass},{turn})-{initial})'
    outward_steps = f'INDEX({steps},{start}+1):INDEX({steps},{turn})'
    return_steps = f'INDEX({steps},{turn}+1):INDEX({steps},{cross})'
    before = f'INDEX({distance},{turn}):INDEX({distance},{cross}-1)'
    after = f'INDEX({distance},{turn}+1):INDEX({distance},{cross})'
    guards = (f'INDEX({distance},{turn})={support.at(distance, 5)},'
              f'COUNTIF({outward_steps},{outward})={turn}-{start},{depth}<={WORK_EXCURSION_KG}+{WORK_ROUNDOFF_KG},'
              f'INDEX({times},{turn})-INDEX({times},{start})<={WORK_RECOVERY_S}+{WORK_ROUNDOFF_S},'
              f'INDEX({times},{cross})-INDEX({times},{turn})<={WORK_RECOVERY_S}+{WORK_ROUNDOFF_S},'
              f'INDEX({distance},{cross})>INDEX({distance},{cross}-1),'
              f'COUNTIF({return_steps},-{outward})={cross}-{turn},'
              f'SUMPRODUCT(--(({before})>{support.at(distance, 5)}),--(({after})<=({before})))=0')
    end = support.scalar('Confirmed departure recovery sample (0 if absent)',
        f'IFERROR(IF(AND({start}>0,{turn}>{start},{cross}>{turn}),IF(AND({guards}),{cross},0),0),0)',
        departure.recovery+1 if departure else 0)
    accepted_depth = support.scalar('Recovered stationary change at departure [kg]',
        f'IF({end}>0,{depth},0)', departure.depth_kg if departure else 0.)
    direction = support.scalar('Inferred working direction',
        f'IF({end}>0,-{outward},{outward})', -raw_sign if departure else raw_sign)
    mass_after, mass_before = support.adjacent(mass)
    dist_after, dist_before = support.adjacent(distance)
    # The incoming interval ends strictly after the 1-based crossing sample.
    after_cross = f'ROW({mass_after})-ROW({support.at(mass, 5)})+1>{end}'
    moving_gain = support.scalar('Directional mass progress during travel after departure recovery [kg]',
        f'IF({end}>0,{direction}*SUMPRODUCT(--({after_cross}),--(({dist_after})>({dist_before})),'
        f'(({mass_after})-({mass_before}))),0)', departure.moving_progress_after_recovery_kg if departure else 0.)
    return direction, end, accepted_depth, moving_gain, departure


def _excursion_columns(support, mass, distance, times, direction, events, departure_end):
    """Excel counterpart of analyze_working_excursions, one forward pass per column."""
    column = get_column_letter(support.column)

    def formula(row):
        if row == 5:
            return '0'
        previous = f'{column}{row-1}'
        current_mass = support.at(mass, row)
        step = f'{direction}*({current_mass}-{support.at(mass, row-1)})'
        anchor = f'IF({previous}>0,{previous},{row-5})'
        depth = f'{direction}*(INDEX({mass},{anchor})-{current_mass})'
        elapsed = f'{support.at(times, row)}-INDEX({times},{anchor})'
        moving = f'{support.at(distance, row)}>{support.at(distance, row-1)}'
        prior_work = 'FALSE' if row == 6 else (
            f'AND({direction}*({support.at(mass, row-1)}-{support.at(mass, row-2)})>0,'
            f'{support.at(distance, row-1)}>{support.at(distance, row-2)})')
        return (f'IF({row-4}<={departure_end},0,IF({previous}<0,{previous},IF(AND({previous}=0,{step}>=0),0,'
                f'IF(NOT(OR({previous}>0,{prior_work})),-1,'
                f'IF({depth}>{WORK_EXCURSION_KG}+{WORK_ROUNDOFF_KG},-2,'
                f'IF({elapsed}>{WORK_RECOVERY_S}+{WORK_ROUNDOFF_S},-3,'
                f'IF(NOT({moving}),-4,IF({step}=0,-5,IF({depth}<-{WORK_ROUNDOFF_KG},0,{anchor})))))))))')

    states = support.vector('Working excursion: 0 on trend, positive anchor sample, negative rejection code',
                            events.states, formula)
    closed = get_column_letter(support.column)
    support.vector('Last confirmed recovery sample (1-based)', events.last_recovery,
                   lambda r: '0' if r == 5 else
                   f'IF(OR({r-4}={departure_end},AND({column}{r-1}>0,{column}{r}=0)),{r-4},{closed}{r-1})')
    group = get_column_letter(support.column)

    def opposing(r):
        if r == 5:
            return '0'
        prev = r-1
        ref = f'MAX(1,{closed}{prev})'
        before = support.at(mass, prev)
        dm = f'{direction}*({support.at(mass, r)}-{before})'
        separated = (f'AND({column}{prev}=0,{dm}<0,{closed}{prev}>0,'
                     f'{support.at(times, prev)}-INDEX({times},{ref})>={WORK_RECOVERY_S}-{WORK_ROUNDOFF_S},'
                     f'{direction}*({before}-INDEX({mass},{ref}))>{WORK_ROUNDOFF_KG})')
        return f'IF({column}{prev}<0,{group}{prev},MAX(0,-({dm}))+IF({separated},0,{group}{prev}))'

    opposition = support.vector('Opposing mass in current group of excursions [kg]', events.opposing_kg, opposing)
    return states, opposition


def _working_formula(support, mass, distance, mass_values, metres, window, guard, excursions, states,
                     direction, live_direction, departure_depth):
    flags = working_step_flags(mass_values, metres, direction, states)

    def flag_formula(row):
        if row == support.end:
            return '-1'
        dm = f'({support.at(mass, row+1)}-{support.at(mass, row)})'
        dd = f'({support.at(distance, row+1)}-{support.at(distance, row)})'
        active = f'AND({live_direction}*{dm}>0,{dd}>0)'
        if excursions:
            active = f'OR({active},{support.at(excursions, row+1)}>0)'
        return f'IF({active},1,IF(AND({dm}=0,{dd}=0),0,-1))'

    steps = support.vector('Working interval: 1 active, 0 stationary hold, -1 boundary', flags, flag_formula)
    def cached_index(key):
        return window[key]+1 if key in window else 'N/A'

    start = support.scalar('First working sample (1-based)', f'MATCH(1,{steps},0)', cached_index('start_sample'))
    remaining = f'INDEX({steps},{start}):INDEX({steps},ROWS({steps}))'
    stop = support.scalar('End sample of first working segment', f'{start}+MATCH(-1,{remaining},0)-1',
                  cached_index('segment_end_sample'))
    origin = f'INDEX({distance},{start})'
    target = support.scalar('Working endpoint on distance counter [m]',
                    f'MIN({origin}+{WORK_DISTANCE_M},INDEX({distance},{stop}))', window.get('end_m', 'N/A'))
    segment = f'INDEX({distance},{start}):INDEX({distance},{stop})'
    lower = support.scalar('Last sample at or below endpoint', f'{start}+MATCH({target},{segment},1)-1',
                   cached_index('endpoint_lower_sample'))
    x0, y0 = f'INDEX({distance},{lower})', f'INDEX({mass},{lower})'
    x1, y1 = f'INDEX({distance},{lower}+1)', f'INDEX({mass},{lower}+1)'
    endpoint = support.scalar('Working endpoint payload [kg]',
                      f'IF({target}={x0},{y0},{y0}+({target}-{x0})*({y1}-{y0})/({x1}-{x0}))',
                      window.get('end_mass_kg', 'N/A'))
    change = f'({endpoint}-INDEX({mass},{start}))'
    if excursions:
        guard += f',OR(COUNTIF({excursions},">0")=0,{live_direction}*{change}>0)'
        guard += f',OR({departure_depth}=0,{live_direction}*{change}>{departure_depth}+{WORK_ROUNDOFF_KG})'
    return support.checked(f'{guard},{target}>{origin}', f'{change}/({target}-{origin})'), steps, change


class _Support:
    """Append auditable helpers without moving existing data or parameter cells."""
    def __init__(self, sheet, sample_count):
        self.sheet = sheet
        self.end = sample_count + 4
        self.column = sheet.max_column + 1
        self.parameter_row = max(sheet.max_row, self.end) + 2

    def vector(self, label, values, formula=None):
        column = self.column
        self.column += 1
        self.sheet.cell(3, column, label)
        for row, value in enumerate(values, 5):
            cached = float(value) if math.isfinite(float(value)) else 'N/A'
            cell = self.sheet.cell(row, column)
            if formula:
                write_formula(cell, '=' + formula(row), cached)
            else:
                cell.value = cached
        letter = get_column_letter(column)
        return f'{quote_sheetname(self.sheet.title)}!${letter}$5:${letter}${self.end}'

    def extent(self, location):
        sheet, column = location
        letter = get_column_letter(column)
        return f'{quote_sheetname(sheet.title)}!{letter}5:{letter}{self.end}'

    def parameter(self, value, description):
        row = self.parameter_row
        self.parameter_row += 1
        self.sheet.cell(row, 1, description)
        self.sheet.cell(row, 2, value)
        return f'{quote_sheetname(self.sheet.title)}!$B${row}'

    def scalar(self, label, formula, cached):
        row = self.parameter_row
        reference = self.parameter(None, label)
        write_formula(self.sheet.cell(row, 2), f'=IFERROR({formula},"N/A")', cached)
        return reference

    @staticmethod
    def at(extent, row):
        return f'INDEX({extent},{row - 4})'

    def adjacent(self, extent):
        return f'{self.at(extent, 6)}:{self.at(extent, self.end)}', f'{self.at(extent, 5)}:{self.at(extent, self.end-1)}'

    @staticmethod
    def complete(extent):
        return f'COUNT({extent})=ROWS({extent})'

    def monotonic(self, extent, decreasing=False, strict=False):
        following, previous = self.adjacent(extent)
        violation = '>' if decreasing else '<=' if strict else '<'
        return f'SUMPRODUCT(--(({following}){violation}({previous})))=0'

    def nonzero_steps(self, extent, values):
        # MEDIAN ignores text blanks. Only nonzero absolute steps participate,
        # exactly like has_discontinuity(), without array-entered formulas.
        column = self.column
        self.column += 1
        self.sheet.cell(3, column, 'Agro nonzero absolute steps: ' + extent)
        for row, delta in enumerate(np.abs(np.diff(values)), 6):
            step = f'ABS({self.at(extent, row)}-{self.at(extent, row-1)})'
            formula = f'=IFERROR(IF({step}>0,{step},""),"N/A")'
            cached = float(delta) if math.isfinite(float(delta)) and delta > 0 else '' if delta == 0 else 'N/A'
            write_formula(self.sheet.cell(row, column), formula, cached)
        letter = get_column_letter(column)
        return f'{quote_sheetname(self.sheet.title)}!${letter}$6:${letter}${self.end}'

    def no_jump(self, extent, values):
        return self.jump_guard(self.nonzero_steps(extent, values))

    @staticmethod
    def jump_guard(steps):
        return f'IF(COUNT({steps})>=5,MAX({steps})<=20*MEDIAN({steps}),TRUE)'

    @staticmethod
    def checked(guard, body):
        return f'=IFERROR(IF(AND({guard}),{body},"N/A"),"N/A")'

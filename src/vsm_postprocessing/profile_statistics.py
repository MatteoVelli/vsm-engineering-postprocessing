from __future__ import annotations

import math
from dataclasses import dataclass, field, replace
from typing import Any, Mapping

import numpy as np

from .battery import AUTONOMY_CHANNELS, BatteryAutonomy, battery_capacity_reference, calculate_battery_autonomy
from .diagnostics import Diagnostic
from .reporting_inputs import ReportingInputs
from .errors import MathChannelError, StatisticsError
from .math_engine import _compile_expression, _evaluate_node, _topological_order
from .models import ChannelInfo, ImportedDataset
from .profile_math import ProfileMathResult, calculate_profile_math_channels
from .report_profile import (
    KPIDefinition,
    ProfileResolutionResult,
    ReportingProfile,
    StatisticDefinition,
    resolve_profile,
)
from .statistics_engine import compute_statistic
from .agro_reporting import AgroReport


@dataclass(frozen=True)
class ProfileStatisticResult:
    definition: StatisticDefinition
    target_channel: str
    channel_display_name: str
    channel_unit: str | None
    channel_kind: str
    value: float
    sample_count: int
    used_sample_count: int
    omitted_sample_count: int


@dataclass(frozen=True)
class ProfileKPIResult:
    definition: KPIDefinition
    value: float


@dataclass(frozen=True)
class UnavailableProfileStatistic:
    definition: StatisticDefinition
    reason: str


@dataclass(frozen=True)
class UnavailableProfileKPI:
    definition: KPIDefinition
    missing_dependencies: tuple[str, ...]
    unavailable_dependencies: tuple[str, ...] = ()
    reason: str = ''


@dataclass(frozen=True)
class CanonicalReportMetric:
    metric_id: str
    excel_label: str
    powerpoint_label: str
    value: float
    unit: str | None
    source_channel: str
    source_name: str | None
    source_kind: str
    statistic: str
    calculation: str
    placement_group: str
    notes: str | None = None
    sample_count: int = 0
    used_sample_count: int = 0
    omitted_sample_count: int = 0
    nan_policy: str = "error"


@dataclass
class ProfileStatisticsResult:
    dataset: ImportedDataset
    profile: ReportingProfile
    resolution: ProfileResolutionResult
    math_result: ProfileMathResult
    statistics: list[ProfileStatisticResult]
    kpis: list[ProfileKPIResult]
    unavailable_statistics: list[UnavailableProfileStatistic] = field(default_factory=list)
    unavailable_kpis: list[UnavailableProfileKPI] = field(default_factory=list)
    kpi_calculation_order: list[str] = field(default_factory=list)
    diagnostics: list[str] = field(default_factory=list)
    reporting_agro: AgroReport | None = None
    battery_capacity: dict[str, Any] = field(default_factory=dict)
    battery_autonomy: BatteryAutonomy | None = None

    @property
    def configured_statistic_count(self) -> int:
        return len(self.profile.statistics)

    @property
    def configured_kpi_count(self) -> int:
        return len(self.profile.kpis)

    @property
    def calculated_statistic_count(self) -> int:
        return len(self.statistics)

    @property
    def calculated_kpi_count(self) -> int:
        return len(self.kpis)

    @property
    def unavailable_required_statistics(self) -> list[UnavailableProfileStatistic]:
        return [item for item in self.unavailable_statistics if item.definition.required]

    @property
    def unavailable_optional_statistics(self) -> list[UnavailableProfileStatistic]:
        return [item for item in self.unavailable_statistics if not item.definition.required]

    @property
    def unavailable_required_kpis(self) -> list[UnavailableProfileKPI]:
        return [item for item in self.unavailable_kpis if item.definition.required]

    @property
    def unavailable_optional_kpis(self) -> list[UnavailableProfileKPI]:
        return [item for item in self.unavailable_kpis if not item.definition.required]

    @property
    def is_complete(self) -> bool:
        return not self.unavailable_required_statistics and not self.unavailable_required_kpis

    @property
    def canonical_metrics(self) -> list[CanonicalReportMetric]:
        return build_canonical_report_metrics(self)


_POWERPOINT_LABEL_OVERRIDES = {
    "edu_mech_power_rr_max": "RR EDU MAX POWER",
    "wheel_power_rr_max": "RR WHEEL MAX POWER",
    "time_minutes_last": "DRIVE CYCLE TIME",
    "distance_km_last": "DISTANCE",
    "chassis_speed_max": "MAX SPEED",
    "battery_soc_first": "INITIAL BATTERY SOC",
    "battery_soc_last": "FINAL BATTERY SOC",
    "battery_capacity_used": "BATTERY CAPACITY USED",
    "battery_energy_consumption_wh_per_km": "ENERGY CONSUMPTION",
    "range_85_battery_km": "RANGE @ 85%",
    "max_battery_discharge_power": "MAX BATT POWER",
    "battery_power_rms": "BATT POWER RMS",
    "battery_heatflow_rms": "HEATFLOW RMS",
    "battery_heatflow_max": "MAX HEATFLOW",
    "energy_released_last": "ENERGY RELEASED",
    "energy_recuperated_last": "ENERGY RECOVERED",
    "auxiliary_energy_accumulated_max": "AUX ENERGY",
    "total_auxiliary_power_max": "MAX AUX POWER",
    "tyre_total_energy_accumulated_last": "TYRE TOTAL ENERGY",
    "edu_mech_power_rl_max": "EDU MAX POWER",
    "total_edu_mech_power_max": "MAX TOTAL EDU MECH POWER",
    "wheel_power_total_max": "WHEEL MAX POWER",
    "edu_speed_rl_max": "EDU MAX SPEED",
    "edu_torque_rl_max": "EDU MAX TORQUE",
    "engine_fuel_consumption_last": "FUEL CONSUMPTION",
    "engine_power_required_max": "MAX ENG POWER",
    "engine_speed_max": "MAX ENG SPEED",
    "engine_torque_max": "MAX ENG TORQUE",
    "engine_energy_delivered_sum": "ENGINE ENERGY",
    "generator_power_1_max": "MAX GEN POWER",
    "agrochemical_discharge_max": "LEGACY MASS MAX",
    "road_gradient_max": "MAX GRADIENT",
    "road_gradient_min": "MIN GRADIENT",
    "road_gradient_range": "GRADIENT RANGE",
    "road_height_max": "MAX HEIGHT",
    "road_height_min": "MIN HEIGHT",
    "road_height_range": "HEIGHT RANGE",
    "steer_fl_max": "MAX STEER FL",
    "steer_fr_max": "MAX STEER FR",
    "steer_rl_max": "MAX STEER RL",
    "steer_rr_max": "MAX STEER RR",
    "steer_abs_max": "MAX ABS STEER",
}


def build_canonical_report_metrics(result: ProfileStatisticsResult) -> list[CanonicalReportMetric]:
    """Return final report metrics with one shared Excel/PPT meaning and source trace."""

    metrics: list[CanonicalReportMetric] = []
    raw_by_name = result.profile.raw_by_semantic_name()
    math_by_name = result.profile.math_by_semantic_name()

    for item in result.statistics:
        definition = item.definition
        source_definition = raw_by_name.get(definition.target) or math_by_name.get(definition.target)
        source_name = source_definition.source_name if source_definition is not None else item.channel_display_name
        excel_label = definition.display_name or item.channel_display_name
        if definition.statistic_id == 'agrochemical_discharge_max':
            excel_label = 'Legacy profile inferred mass maximum'
        metrics.append(
            CanonicalReportMetric(
                metric_id=definition.statistic_id,
                excel_label=excel_label,
                powerpoint_label=_powerpoint_label(definition.statistic_id, excel_label),
                value=item.value,
                unit=item.channel_unit or definition.unit,
                source_channel=definition.target,
                source_name=source_name,
                source_kind=item.channel_kind,
                statistic=definition.operation.upper(),
                calculation=f"{definition.operation.upper()}({definition.target})",
                placement_group=definition.placement_group or "profile",
                notes=definition.notes,
                sample_count=item.sample_count,
                used_sample_count=item.used_sample_count,
                omitted_sample_count=item.omitted_sample_count,
                nan_policy=definition.nan_policy,
            )
        )

    for item in result.kpis:
        definition = item.definition
        excel_label = _client_kpi_label(definition.kpi_id, definition.display_name)
        metrics.append(
            CanonicalReportMetric(
                metric_id=definition.kpi_id,
                excel_label=excel_label,
                powerpoint_label=_powerpoint_label(definition.kpi_id, excel_label),
                value=item.value,
                unit=definition.unit,
                source_channel=definition.kpi_id,
                source_name=None,
                source_kind="KPI",
                statistic="KPI",
                calculation=definition.expression,
                placement_group=definition.placement_group or "profile",
                notes=definition.notes,
                sample_count=result.dataset.quality.sample_count,
                used_sample_count=result.dataset.quality.sample_count,
                omitted_sample_count=0,
            )
        )
    return metrics


def _powerpoint_label(metric_id: str, excel_label: str) -> str:
    return _POWERPOINT_LABEL_OVERRIDES.get(metric_id, excel_label.split("[", 1)[0].strip().upper())


def _client_kpi_label(kpi_id: str, display_name: str | None) -> str:
    if kpi_id == "range_85_battery_km":
        return "Range for 85% Battery"
    return display_name or kpi_id.replace("_", " ").title()


def calculate_profile_statistics(
    dataset: ImportedDataset,
    profile: ReportingProfile,
    resolution: ProfileResolutionResult | None = None,
    math_result: ProfileMathResult | None = None,
    constants: Mapping[str, float] | None = None,
    *,
    reporting_inputs: ReportingInputs | None = None,
) -> ProfileStatisticsResult:
    if resolution is None:
        resolution = resolve_profile(dataset, profile)
    if math_result is None:
        math_result = calculate_profile_math_channels(dataset, profile, resolution)

    values_by_name, channels_by_name = _build_semantic_channel_maps(dataset, resolution, math_result)
    time_values = values_by_name.get("track_time")
    statistics: list[ProfileStatisticResult] = []
    unavailable_statistics: list[UnavailableProfileStatistic] = []

    for definition in profile.statistics:
        if definition.target not in values_by_name:
            unavailable_statistics.append(
                UnavailableProfileStatistic(definition=definition, reason=f"target unavailable: {definition.target}")
            )
            continue
        channel = channels_by_name[definition.target]
        value, used_count, omitted_count = compute_statistic(
            values_by_name[definition.target],
            definition.operation,
            definition.nan_policy,
            time_values=time_values,
        )
        statistics.append(
            ProfileStatisticResult(
                definition=definition,
                target_channel=definition.target,
                channel_display_name=definition.display_name or channel.display_name,
                channel_unit=definition.unit or channel.unit,
                channel_kind=channel.kind,
                value=value,
                sample_count=dataset.quality.sample_count,
                used_sample_count=used_count,
                omitted_sample_count=omitted_count,
            )
        )

    if reporting_inputs is None:
        from .report_metadata import resolve_report_metadata
        reporting_inputs = resolve_report_metadata(dataset.source_path, profile).reporting_inputs
    configuration = next((c for c in profile.metadata.machine_configurations
                          if c['configuration_id'] == reporting_inputs.machine_configuration_id), {})
    if configuration.get('source_sha256') and dataset.quality.source_sha256 != configuration['source_sha256']:
        raise StatisticsError('Simulation-scoped battery confirmation does not match the imported source SHA-256; reload the source.')
    capacity = battery_capacity_reference(values_by_name.get('electricsystem_battery_energy'),
                                         values_by_name.get('electricsystem_battery_soc'), reporting_inputs)
    diagnostics = _profile_diagnostics(values_by_name, capacity)
    if profile.metadata.excel_template:
        diagnostics = [*resolution.diagnostics, *diagnostics]
    effective_profile = profile
    if capacity:
        definitions = []
        for definition in profile.kpis:
            if definition.kpi_id == 'battery_capacity_100':
                notes = ('Nominal reference: ' + capacity['reference_status'] + '. '
                         + (capacity['nominal_capacity_provenance'] or 'Median Energy/SOC energy-equivalent approximation; not a confirmed specification.'))
                definition = replace(definition, notes=notes)
                if reporting_inputs.battery_nominal_capacity_kwh is not None:
                    definition = replace(definition, expression=repr(float(reporting_inputs.battery_nominal_capacity_kwh)), dependencies=())
            elif definition.kpi_id in {'usable_battery_capacity_85', 'range_85_battery_km'}:
                definition = replace(definition, notes=capacity['range_policy'] + '; reference status: '
                                     + capacity['reference_status'] + '. ' + capacity['limitations'])
            definitions.append(definition)
        effective_profile = replace(profile, kpis=tuple(definitions))
    kpis, unavailable_kpis, kpi_order = _calculate_kpis(effective_profile, statistics, constants or {}, values_by_name)
    diagnostics.extend(Diagnostic(item.reason, code='battery_range_unavailable')
                       for item in unavailable_kpis if item.reason)

    autonomy = None
    if profile.metadata.powertrain in {'electric', 'hybrid'}:
        energy, soc, time = AUTONOMY_CHANNELS
        units = {name: channel.unit for name, channel in channels_by_name.items()}
        autonomy = calculate_battery_autonomy(
            values_by_name.get(energy), values_by_name.get(soc), values_by_name.get(time),
            energy_unit=units.get(energy), soc_unit=units.get(soc), time_unit=units.get(time),
            inputs=reporting_inputs, powertrain=profile.metadata.powertrain)
        if autonomy.reason:
            diagnostics.append(Diagnostic('Battery autonomy unavailable: ' + autonomy.reason,
                                          code='battery_autonomy_unavailable'))
        if autonomy.warning:
            diagnostics.append(Diagnostic(autonomy.warning, code='battery_autonomy_high_sensitivity'))

    return ProfileStatisticsResult(
        dataset=dataset,
        profile=profile,
        resolution=resolution,
        math_result=math_result,
        statistics=statistics,
        kpis=kpis,
        unavailable_statistics=unavailable_statistics,
        unavailable_kpis=unavailable_kpis,
        kpi_calculation_order=kpi_order,
        diagnostics=diagnostics,
        battery_capacity=capacity,
        battery_autonomy=autonomy,
    )


def _build_semantic_channel_maps(
    dataset: ImportedDataset,
    resolution: ProfileResolutionResult,
    math_result: ProfileMathResult,
) -> tuple[dict[str, np.ndarray], dict[str, ChannelInfo]]:
    values: dict[str, np.ndarray] = {}
    channels: dict[str, ChannelInfo] = {}
    for semantic_name, resolved in resolution.resolved.items():
        index = dataset.channel_index(resolved.channel.channel_id)
        values[semantic_name] = np.asarray(dataset.values[:, index], dtype=np.float64)
        channels[semantic_name] = resolved.engineering_channel
    calculated_by_name = {channel.channel_id.rsplit("__math__", 1)[-1]: channel for channel in math_result.calculated_channels}
    for semantic_name, series in math_result.values_by_semantic_name.items():
        values[semantic_name] = series
        channels[semantic_name] = calculated_by_name[semantic_name]
    return values, channels


def _calculate_kpis(
    profile: ReportingProfile,
    statistics: list[ProfileStatisticResult],
    constants: Mapping[str, float],
    channel_values: Mapping[str, np.ndarray] | None = None,
) -> tuple[list[ProfileKPIResult], list[UnavailableProfileKPI], list[str]]:
    definitions_by_id = {definition.kpi_id: definition for definition in profile.kpis}
    statistic_values = {item.definition.statistic_id: item.value for item in statistics}
    channel_values = channel_values or {}
    allowed_names = set(statistic_values) | set(definitions_by_id) | set(constants) | set(channel_values)
    compiled = {}
    unknown: dict[str, list[str]] = {}

    for definition in profile.kpis:
        expression = _compile_expression(definition.expression, context=f"profile KPI '{definition.kpi_id}'")
        compiled[definition.kpi_id] = expression
        missing = sorted(set(expression.dependencies) - allowed_names)
        if missing:
            unknown[definition.kpi_id] = missing

    if unknown:
        required_unknown = [
            f"{kpi_id}: {', '.join(missing)}"
            for kpi_id, missing in unknown.items()
            if definitions_by_id[kpi_id].required
        ]
        if required_unknown:
            raise StatisticsError("Profile KPIs reference unknown required dependencies: " + "; ".join(required_unknown))

    order = _topological_order([definition.kpi_id for definition in profile.kpis], compiled)
    context: dict[str, Any] = {**channel_values, **statistic_values, **constants}
    values: dict[str, float] = {}
    unavailable_by_id: dict[str, UnavailableProfileKPI] = {}
    executed_order: list[str] = []

    for kpi_id in order:
        definition = definitions_by_id[kpi_id]
        expression = compiled[kpi_id]
        missing_dependencies = tuple(
            dependency
            for dependency in expression.dependencies
            if dependency not in context and dependency not in definitions_by_id
        )
        unavailable_dependencies = tuple(
            dependency for dependency in expression.dependencies if dependency in unavailable_by_id
        )
        if missing_dependencies or unavailable_dependencies:
            unavailable_by_id[kpi_id] = UnavailableProfileKPI(
                definition=definition,
                missing_dependencies=missing_dependencies,
                unavailable_dependencies=unavailable_dependencies,
            )
            continue
        try:
            with np.errstate(all="ignore"):
                raw_value = _evaluate_node(expression.tree.body, context)
        except ZeroDivisionError:
            # A charge-sustaining Electric cycle has no finite distance range.
            # Keep the report available so its autonomy diagnostic can be shown.
            if (kpi_id != 'range_85_battery_km' or profile.metadata.powertrain != 'electric'
                    or context.get('battery_energy_consumption_wh_per_km') != 0):
                raise
            unavailable_by_id[kpi_id] = UnavailableProfileKPI(
                replace(definition, required=False), (),
                reason='Battery distance range unavailable: observed net consumption is zero.')
            continue
        except (MathChannelError, ValueError) as exc:
            raise StatisticsError(f"Profile KPI '{kpi_id}' could not be evaluated: {exc}") from exc
        array = np.asarray(raw_value, dtype=np.float64)
        if array.ndim != 0:
            raise StatisticsError(f"Profile KPI '{kpi_id}' produced shape {array.shape}; expected a scalar")
        value = float(array)
        if not math.isfinite(value):
            raise StatisticsError(f"Profile KPI '{kpi_id}' produced a non-finite value")
        values[kpi_id] = value
        context[kpi_id] = value
        executed_order.append(kpi_id)

    for kpi_id, missing in unknown.items():
        if kpi_id not in unavailable_by_id:
            unavailable_by_id[kpi_id] = UnavailableProfileKPI(
                definition=definitions_by_id[kpi_id],
                missing_dependencies=tuple(missing),
            )

    results = [ProfileKPIResult(definition=definition, value=values[definition.kpi_id]) for definition in profile.kpis if definition.kpi_id in values]
    unavailable = [unavailable_by_id[definition.kpi_id] for definition in profile.kpis if definition.kpi_id in unavailable_by_id]
    return results, unavailable, executed_order


def _profile_diagnostics(values_by_name: Mapping[str, np.ndarray], capacity: Mapping[str, Any]) -> list[str]:
    """Warn on invalid inputs; retain unvalidated ratio comparisons as provenance."""
    energy = values_by_name.get("electricsystem_battery_energy")
    soc = values_by_name.get("electricsystem_battery_soc")
    messages = []
    if energy is not None and soc is not None:
        invalid = (~np.isfinite(energy) | ~np.isfinite(soc) | (energy < 0) | (soc < 0) | (soc > 100)
                   | ((soc == 0) & (energy > 0)) | ((energy == 0) & (soc > 0)))
        if np.any(invalid):
            messages.append(Diagnostic(f'Battery source data require review: {int(invalid.sum())} non-finite or physically inconsistent Energy/SOC pairs; raw values are preserved.', code='battery_source_data'))
    if capacity.get('inference_unavailable_reason'):
        messages.append(Diagnostic('Battery Energy/SOC energy-equivalent estimate unavailable: '
                                  + capacity['inference_unavailable_reason'], code='battery_energy_soc_unavailable'))
    estimate = capacity.get('energy_soc_equivalent_kwh')
    if estimate and estimate['max_deviation'] > estimate['tolerance']:
        messages.append(Diagnostic(
            'Battery Energy/SOC energy-equivalent estimates vary: '
            f"median={estimate['median']:.6g} kWh, max deviation={estimate['max_deviation']:.6g} kWh, tolerance={estimate['tolerance']:.6g} kWh. "
            'This ratio is not a confirmed nominal specification. The tolerance is a diagnostic heuristic, not a validated physical acceptance limit or KPI reliability criterion; the cause is not established and no temperature law is applied.',
            code='battery_energy_soc_variation', severity='info', user_visible=False))
    nominal = capacity.get('nominal_capacity_kwh')
    if nominal is not None:
        messages.append(Diagnostic(f"Battery range reference: {capacity['reference_status']} nominal {nominal:.6g} kWh; "
                                  + capacity['limitations'] + ' Source: ' + capacity['nominal_capacity_provenance'],
                                  code='battery_capacity_reference', severity='info', user_visible=False))
        if energy is not None and soc is not None and len(energy) and np.isfinite(energy[0]) and 0 < soc[0] <= 100:
            if abs(energy[0]/(soc[0]/100)-nominal) > max(0.1, nominal*0.01):
                messages.append(Diagnostic('Initial Battery Energy/SOC reference differs from the declared nominal capacity beyond the legacy max(0.1 kWh, 1%) diagnostic heuristic; this comparison is not a validated physical acceptance limit or KPI reliability criterion.',
                    code='battery_initial_reference_mismatch', severity='info', user_visible=False))
    return messages

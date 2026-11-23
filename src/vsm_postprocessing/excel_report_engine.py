from __future__ import annotations

import ast
import json
import math
import shutil
import textwrap
from datetime import datetime, timezone
from dataclasses import asdict, replace
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Mapping

import numpy as np
import yaml
from openpyxl import Workbook, load_workbook
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.comments import Comment
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import quote_sheetname

from .errors import ConfigurationError, ExcelReportError
from .diesel_plot_axes import DISTANCE_AXIS
from .motor_performance import MotorPerformanceCurve
from .continuous_torque_reporting import ContinuousTorqueInputs, ContinuousTorqueAssessment, assess_continuous_torque
from .diagnostics import Diagnostic, diagnostic_records
from .battery import AUTONOMY_ID, AUTONOMY_LABEL
from .excel_formulas import (FORMULA_OPERATIONS, profile_arithmetic_formula, profile_temporal_formula,
                             save_report_workbook, statistic_formula, write_formula)
from .importer import ImportOptions, load_data_file
from .models import ChannelInfo
from .plotting_engine import PlottingResult, load_plotting_config, render_plots, _axis_label, _automatic_y_label
from .profile_math import DEFAULT_PROFILE_MATH_CONSTANTS, ProfileMathResult, calculate_profile_math_channels
from .profile_plotting import ProfilePlottingResult, render_profile_plots, _prepare_plot_definition
from .profile_statistics import ProfileStatisticsResult, build_canonical_report_metrics, calculate_profile_statistics
from .report_metadata import ReportMetadata, resolve_report_metadata
from .agro_reporting import calculate_reporting_kpis, reporting_metric_rows
from .agro_excel_formulas import write_agro_statistics_formulas
from .report_profile import ProfileResolutionResult, ReportingProfile, load_reporting_profile, resolve_profile
from .report_selection import ProfileReportSelection, select_profile
from .statistics_engine import StatisticResult, StatisticsResult, calculate_statistics, compute_statistic
from .utils import source_report_filename, protect_source_path, client_display_filename, normalize_display_unit, normalized_name, sha256_file
from .version import __version__

_ALLOWED_BOTTOM_OPERATIONS = ("max", "min", "last", "sum", "rms", "time_weighted_rms", "first")


@dataclass(frozen=True)
class ExcelReportConfig:
    version: int
    title: str
    subtitle: str | None
    report_sheet: str
    metadata_sheet: str
    channel_ids: tuple[str, ...]
    channel_metadata: Mapping[str, Mapping[str, str]]
    top_rms_statistic_ids: tuple[str, ...]
    kpi_statistic_ids: tuple[str, ...]
    bottom_operations: tuple[str, ...]
    bottom_summary_statistic_ids: tuple[str, ...]
    layout_profile: str
    plot_placement: str
    blank_separator_columns: int
    channel_width: int
    header_row_height: int
    unit_row_height: int
    plot_ids: tuple[str, ...]
    plot_columns: int
    plot_width_px: int
    plot_height_px: int
    native_chart_ids: tuple[str, ...]
    chart_layout: Mapping[str, Mapping[str, Any]]
    rms_merges: Mapping[str, str]
    output_filename: str
    keep_plot_assets: bool


@dataclass
class ExcelReportResult:
    report_path: Path
    manifest_path: Path
    summary_path: Path
    plot_assets_dir: Path
    config_path: Path
    config: ExcelReportConfig
    statistics_result: StatisticsResult
    plotting_result: PlottingResult
    report_channels: list[ChannelInfo]

    @property
    def sample_count(self) -> int:
        return self.statistics_result.sample_count

    @property
    def channel_count(self) -> int:
        return len(self.report_channels)

    @property
    def statistic_count(self) -> int:
        return self.statistics_result.statistic_count

    @property
    def plot_count(self) -> int:
        return self.plotting_result.plot_count

    @property
    def configured_plot_count(self) -> int:
        return self.plotting_result.plot_count

    @property
    def native_excel_chart_count(self) -> int:
        return len(self.config.native_chart_ids) + len(self.config.plot_ids)

    @property
    def embedded_plot_image_count(self) -> int:
        return 0


@dataclass
class ProfileExcelReportResult:
    report_path: Path
    manifest_path: Path
    summary_path: Path
    plot_assets_dir: Path
    dataset: Any
    profile: ReportingProfile
    resolution: ProfileResolutionResult
    math_result: ProfileMathResult
    statistics_result: ProfileStatisticsResult
    plotting_result: ProfilePlottingResult
    report_channels: list[ChannelInfo]
    template_comparison: list[dict[str, str]]
    report_metadata: ReportMetadata
    selection: ProfileReportSelection | None = None
    workbook_structure: dict[str, Any] | None = None
    motor_performance: MotorPerformanceCurve | None = None
    continuous_torque_assessment: ContinuousTorqueAssessment | None = None

    @property
    def sample_count(self) -> int:
        return self.dataset.quality.sample_count

    @property
    def source_raw_channel_count(self) -> int:
        return self.dataset.quality.raw_channel_count

    @property
    def report_channel_count(self) -> int:
        return len(self.report_channels)

    @property
    def vsm_count(self) -> int:
        return _report_channel_type_counts(self.report_channels)["VSM"]

    @property
    def avl_count(self) -> int:
        return _report_channel_type_counts(self.report_channels)["AVL"]

    @property
    def math_count(self) -> int:
        return _report_channel_type_counts(self.report_channels)["MATH"]

    @property
    def statistic_count(self) -> int:
        return self.statistics_result.calculated_statistic_count

    @property
    def kpi_count(self) -> int:
        return self.statistics_result.calculated_kpi_count

    @property
    def plot_count(self) -> int:
        return self.plotting_result.rendered_plot_count


def load_excel_report_config(path: str | Path) -> ExcelReportConfig:
    config_path = Path(path).expanduser().resolve()
    if not config_path.exists():
        raise ConfigurationError(f"Excel-report configuration does not exist: {config_path}")
    if not config_path.is_file():
        raise ConfigurationError(f"Excel-report configuration is not a file: {config_path}")

    try:
        raw = yaml.safe_load(config_path.read_text(encoding="utf-8"))
    except UnicodeDecodeError as exc:
        raise ConfigurationError(f"Excel-report configuration must be UTF-8: {config_path}") from exc
    except yaml.YAMLError as exc:
        raise ConfigurationError(f"Invalid YAML in Excel-report configuration '{config_path}': {exc}") from exc

    if not isinstance(raw, dict):
        raise ConfigurationError("Excel-report configuration root must be a YAML mapping")
    _reject_unknown_keys(
        raw,
        {"version", "report", "channels", "channel_metadata", "statistics", "layout", "plots", "output"},
        "root",
    )

    version = raw.get("version")
    if version != 1:
        raise ConfigurationError("Excel-report configuration 'version' must be 1")

    report_raw = raw.get("report", {})
    if not isinstance(report_raw, dict):
        raise ConfigurationError("report must be a YAML mapping")
    _reject_unknown_keys(report_raw, {"title", "subtitle", "report_sheet", "metadata_sheet"}, "report")
    title = _nonempty_string(report_raw.get("title", "VSM Engineering Report"), "report.title")
    subtitle = _optional_string(report_raw.get("subtitle"), "report.subtitle")
    report_sheet = _sheet_name(report_raw.get("report_sheet", "Report"), "report.report_sheet")
    metadata_sheet = _sheet_name(report_raw.get("metadata_sheet", "Metadata"), "report.metadata_sheet")
    if report_sheet == metadata_sheet:
        raise ConfigurationError("report.report_sheet and report.metadata_sheet must be different")

    channels_raw = raw.get("channels")
    if not isinstance(channels_raw, list) or not channels_raw:
        raise ConfigurationError("channels must be a non-empty YAML list of channel_id values")
    channel_ids = tuple(_nonempty_string(value, "channels[]") for value in channels_raw)
    duplicates = _duplicates(channel_ids)
    if duplicates:
        raise ConfigurationError("channels contains duplicate channel IDs: " + ", ".join(duplicates))
    channel_metadata = _load_channel_metadata(raw.get("channel_metadata", {}), channel_ids)

    statistics_raw = raw.get("statistics", {})
    if not isinstance(statistics_raw, dict):
        raise ConfigurationError("statistics must be a YAML mapping")
    _reject_unknown_keys(
        statistics_raw,
        {"top_rms", "kpis", "bottom_operations", "bottom_summary"},
        "statistics",
    )
    top_rms = _string_list(statistics_raw.get("top_rms", []), "statistics.top_rms")
    kpis = _string_list(statistics_raw.get("kpis", []), "statistics.kpis")
    bottom_raw = statistics_raw.get("bottom_operations", [op for op in _ALLOWED_BOTTOM_OPERATIONS if op != "first"])
    bottom_operations = _string_list(bottom_raw, "statistics.bottom_operations")
    invalid_ops = sorted(set(bottom_operations) - set(_ALLOWED_BOTTOM_OPERATIONS))
    if invalid_ops:
        raise ConfigurationError(
            "statistics.bottom_operations contains unsupported operations: " + ", ".join(invalid_ops)
        )
    if len(set(bottom_operations)) != len(bottom_operations):
        raise ConfigurationError("statistics.bottom_operations contains duplicates")
    bottom_summary = _string_list(statistics_raw.get("bottom_summary", []), "statistics.bottom_summary")

    layout_raw = raw.get("layout", {})
    if not isinstance(layout_raw, dict):
        raise ConfigurationError("layout must be a YAML mapping")
    _reject_unknown_keys(
        layout_raw,
        {
            "profile",
            "plot_placement",
            "blank_separator_columns",
            "channel_width",
            "header_row_height",
            "unit_row_height",
            "rms_merges",
        },
        "layout",
    )
    layout_profile = _choice(
        layout_raw.get("profile", "engineering"),
        "layout.profile",
        {"engineering", "sergio_reference"},
    )
    default_plot_placement = "kpi_panel" if layout_profile == "sergio_reference" else "below_data"
    plot_placement = _choice(
        layout_raw.get("plot_placement", default_plot_placement),
        "layout.plot_placement",
        {"below_data", "kpi_panel"},
    )
    blank_separator_columns = _positive_int(
        layout_raw.get("blank_separator_columns", 1),
        "layout.blank_separator_columns",
        minimum=1,
        maximum=4,
    )
    channel_width = _positive_int(layout_raw.get("channel_width", 12), "layout.channel_width", minimum=7, maximum=30)
    header_row_height = _positive_int(
        layout_raw.get("header_row_height", 106 if layout_profile == "sergio_reference" else 44),
        "layout.header_row_height",
        minimum=24,
        maximum=180,
    )
    unit_row_height = _positive_int(
        layout_raw.get("unit_row_height", 16 if layout_profile == "sergio_reference" else 26),
        "layout.unit_row_height",
        minimum=12,
        maximum=60,
    )
    rms_merges = _load_string_mapping(layout_raw.get("rms_merges", {}), "layout.rms_merges")

    plots_raw = raw.get("plots", {})
    if not isinstance(plots_raw, dict):
        raise ConfigurationError("plots must be a YAML mapping")
    _reject_unknown_keys(plots_raw, {"include", "native_charts", "chart_layout", "columns", "width_px", "height_px"}, "plots")
    plot_ids = _string_list(plots_raw.get("include", []), "plots.include")
    native_chart_ids = _string_list(plots_raw.get("native_charts", []), "plots.native_charts")
    chart_layout = _load_chart_layout(plots_raw.get("chart_layout", {}))
    plot_columns = _positive_int(plots_raw.get("columns", 2), "plots.columns", maximum=4)
    plot_width_px = _positive_int(plots_raw.get("width_px", 720), "plots.width_px", minimum=240, maximum=1600)
    plot_height_px = _positive_int(plots_raw.get("height_px", 360), "plots.height_px", minimum=160, maximum=1000)

    output_raw = raw.get("output", {})
    if not isinstance(output_raw, dict):
        raise ConfigurationError("output must be a YAML mapping")
    _reject_unknown_keys(output_raw, {"filename", "keep_plot_assets"}, "output")
    output_filename = _plain_xlsx_filename(output_raw.get("filename", "vsm_engineering_report.xlsx"), "output.filename")
    keep_plot_assets = output_raw.get("keep_plot_assets", True)
    if not isinstance(keep_plot_assets, bool):
        raise ConfigurationError("output.keep_plot_assets must be true or false")

    return ExcelReportConfig(
        version=version,
        title=title,
        subtitle=subtitle,
        report_sheet=report_sheet,
        metadata_sheet=metadata_sheet,
        channel_ids=channel_ids,
        channel_metadata=channel_metadata,
        top_rms_statistic_ids=top_rms,
        kpi_statistic_ids=kpis,
        bottom_operations=bottom_operations,
        bottom_summary_statistic_ids=bottom_summary,
        layout_profile=layout_profile,
        plot_placement=plot_placement,
        blank_separator_columns=blank_separator_columns,
        channel_width=channel_width,
        header_row_height=header_row_height,
        unit_row_height=unit_row_height,
        plot_ids=plot_ids,
        plot_columns=plot_columns,
        plot_width_px=plot_width_px,
        plot_height_px=plot_height_px,
        native_chart_ids=native_chart_ids,
        chart_layout=chart_layout,
        rms_merges=rms_merges,
        output_filename=output_filename,
        keep_plot_assets=keep_plot_assets,
    )


def generate_excel_report(
    input_file: str | Path,
    report_config_file: str | Path,
    statistics_config_file: str | Path,
    plotting_config_file: str | Path,
    output_dir: str | Path,
    import_options: ImportOptions | None = None,
    math_config_file: str | Path | None = None,
    *,
    precomputed_statistics_result: StatisticsResult | None = None,
    precomputed_plotting_result: PlottingResult | None = None,
) -> ExcelReportResult:
    """Generate a deterministic Excel engineering report from the validated processing layers."""

    config_path = Path(report_config_file).expanduser().resolve()
    config = load_excel_report_config(config_path)
    destination = Path(output_dir).expanduser().resolve()
    destination.mkdir(parents=True, exist_ok=True)
    generated_plot_assets = precomputed_plotting_result is None
    plot_assets_dir = destination / "plot_assets"

    if precomputed_statistics_result is None:
        statistics_result = calculate_statistics(
            input_file,
            statistics_config_file,
            import_options,
            math_config_file=math_config_file,
        )
    else:
        statistics_result = precomputed_statistics_result

    if precomputed_plotting_result is None:
        plot_assets_dir.mkdir(parents=True, exist_ok=True)
        plotting_result = render_plots(
            input_file,
            plotting_config_file,
            plot_assets_dir,
            import_options,
            math_config_file=math_config_file,
        )
    else:
        plotting_result = precomputed_plotting_result
        if plotting_result.rendered_plots:
            plot_assets_dir = Path(plotting_result.rendered_plots[0].output_file).expanduser().resolve().parent
        else:
            plot_assets_dir.mkdir(parents=True, exist_ok=True)

    channels_by_id = statistics_result.channels_by_id
    values_by_id = statistics_result.values_by_id
    missing_channels = [channel_id for channel_id in config.channel_ids if channel_id not in channels_by_id]
    if missing_channels:
        raise ExcelReportError("Configured report channel IDs were not found: " + ", ".join(missing_channels))
    report_channels = [_apply_channel_metadata(channels_by_id[channel_id], config.channel_metadata.get(channel_id)) for channel_id in config.channel_ids]

    statistics_by_id = {item.statistic_id: item for item in statistics_result.statistics}
    missing_statistics = sorted(
        set(config.top_rms_statistic_ids + config.kpi_statistic_ids + config.bottom_summary_statistic_ids) - set(statistics_by_id)
    )
    if missing_statistics:
        raise ExcelReportError(
            "Configured report statistic IDs were not found in the statistics result: "
            + ", ".join(missing_statistics)
        )

    if config.layout_profile == "sergio_reference" and config.native_chart_ids:
        invisible_rms = [
            statistic_id
            for statistic_id in config.top_rms_statistic_ids
            if statistics_by_id[statistic_id].channel_id not in config.channel_ids
        ]
        invisible_bottom = [
            statistic_id
            for statistic_id in config.bottom_summary_statistic_ids
            if statistics_by_id[statistic_id].channel_id not in config.channel_ids
        ]
        if invisible_rms:
            raise ExcelReportError(
                "Sergio-reference RMS statistics must target exported report channels: "
                + ", ".join(invisible_rms)
            )
        if invisible_bottom:
            raise ExcelReportError(
                "Sergio-reference bottom statistics must target exported report channels: "
                + ", ".join(invisible_bottom)
            )

    plots_by_id = {item.plot_id: item for item in plotting_result.rendered_plots}
    missing_plots = sorted(set(config.plot_ids) - set(plots_by_id))
    if missing_plots:
        raise ExcelReportError(
            "Configured report plot IDs were not found in the plotting result: " + ", ".join(missing_plots)
        )
    plotting_config = load_plotting_config(plotting_config_file)
    native_chart_definitions = {
        definition.plot_id: _native_plot_definition(definition, plotting_result.channels_by_id)
        for definition in plotting_config.plots
        if definition.plot_id in config.native_chart_ids + config.plot_ids
    }
    missing_native_charts = sorted(set(config.native_chart_ids) - set(native_chart_definitions))
    if missing_native_charts:
        raise ExcelReportError(
            "Configured native Excel chart IDs were not found in the plotting configuration: "
            + ", ".join(missing_native_charts)
        )

    report_path = protect_source_path(destination / source_report_filename(input_file, ".xlsx"), input_file)
    manifest_path = destination / "excel_report_manifest.json"
    summary_path = destination / "excel_report_summary.txt"

    _write_workbook(
        report_path,
        config,
        input_file=Path(input_file).expanduser().resolve(),
        report_config_file=config_path,
        math_config_file=Path(math_config_file).expanduser().resolve() if math_config_file else None,
        statistics_config_file=Path(statistics_config_file).expanduser().resolve(),
        plotting_config_file=Path(plotting_config_file).expanduser().resolve(),
        statistics_result=statistics_result,
        report_channels=report_channels,
        values_by_id=values_by_id,
        statistics_by_id=statistics_by_id,
        plots_by_id=plots_by_id,
        native_chart_definitions=native_chart_definitions,
    )

    result = ExcelReportResult(
        report_path=report_path,
        manifest_path=manifest_path,
        summary_path=summary_path,
        plot_assets_dir=plot_assets_dir,
        config_path=config_path,
        config=config,
        statistics_result=statistics_result,
        plotting_result=plotting_result,
        report_channels=report_channels,
    )
    manifest_path.write_text(json.dumps(_manifest(result, statistics_config_file, plotting_config_file, math_config_file), indent=2), encoding="utf-8")
    summary_path.write_text(_summary(result), encoding="utf-8")

    if not config.keep_plot_assets and generated_plot_assets:
        shutil.rmtree(plot_assets_dir, ignore_errors=True)

    return result


def generate_profile_excel_report(
    input_file: str | Path,
    profile_file: str | Path,
    output_dir: str | Path,
    import_options: ImportOptions | None = None,
    *,
    output_filename: str | None = None,
    report_type: str | None = None,
    template_file: str | Path | None = None,
    report_metadata: ReportMetadata | None = None,
    machine_name_override: str | None = None,
    selection: ProfileReportSelection | None = None,
    reporting_inputs: Mapping[str, Any] | None = None,
    motor_performance: MotorPerformanceCurve | None = None,
    continuous_torque_inputs: ContinuousTorqueInputs | None = None,
) -> ProfileExcelReportResult:
    """Generate a profile-driven engineering workbook.

    This adapter uses the validated profile processing layers as numerical
    authority and writes semantic raw/math report channels, statistics, KPIs,
    and editable native charts into one workbook.
    """

    source_path = Path(input_file).expanduser().resolve()
    profile_path = Path(profile_file).expanduser().resolve()
    profile = select_profile(load_reporting_profile(profile_path), selection)
    if motor_performance is not None:
        if not isinstance(motor_performance, MotorPerformanceCurve):
            raise ConfigurationError('Motor performance must be a validated shared motor curve.')
        maps = {'torque_map_powertrain', 'torque_map_wheels'}
        if profile.metadata.powertrain not in {'electric', 'hybrid'}:
            raise ConfigurationError('Motor performance overlays require Electric or Hybrid Torque Maps.')
        if selection is not None and selection.plots is not None and not maps <= set(selection.plots):
            raise ConfigurationError('Select both Torque Maps charts before including motor performance curves.')
        if not maps <= set(profile.plots_by_id()):
            raise ConfigurationError('Motor performance overlays require both Torque Maps in the reporting profile.')
    report_metadata = report_metadata or resolve_report_metadata(
        source_path,
        profile,
        machine_name_override=machine_name_override,
        reporting_inputs=reporting_inputs,
    )
    if continuous_torque_inputs is not None and profile.metadata.powertrain not in {'electric', 'hybrid'}:
        raise ConfigurationError('Continuous motor assessment requires an Electric or Hybrid profile.')
    options = import_options or ImportOptions(strict=not bool(profile.metadata.excel_template))
    dataset = load_data_file(source_path, options)
    if not dataset.quality.time_is_strictly_increasing or dataset.quality.time_channel_id is None:
        raise ExcelReportError("Time must be finite and strictly increasing; duplicate or reversed timestamps are unsupported")
    resolution = resolve_profile(dataset, profile)
    if not resolution.is_valid:
        missing = [f"{item.definition.source_name} ({item.definition.report_name}) [{item.definition.channel_type}]"
                   for item in resolution.missing_required]
        ambiguous = [item.definition.semantic_name for item in resolution.ambiguous]
        mismatches = [item.definition.semantic_name for item in resolution.unit_mismatches]
        raise ExcelReportError(
            "Profile raw channels are not fully resolved: "
            f"required source/VSM channels missing={missing}; ambiguous={ambiguous}; unit_mismatches={mismatches}; "
            f"optional source channels missing={[item.definition.source_name for item in resolution.missing_optional]}. "
            "Calculated MATH channels are generated by the application, not requested from the source CSV."
        )

    math_result = calculate_profile_math_channels(dataset, profile, resolution)
    if math_result.unavailable_required:
        raise ExcelReportError(
            "Required calculated MATH channels are unavailable (check their source dependencies; do not add MATH channels to the CSV): "
            + ", ".join(item.definition.semantic_name for item in math_result.unavailable_required)
        )

    statistics_result = calculate_profile_statistics(dataset, profile, resolution, math_result,
                                                     reporting_inputs=report_metadata.reporting_inputs)
    statistics_result.reporting_agro = calculate_reporting_kpis(statistics_result, report_metadata)
    statistics_result.diagnostics.extend(statistics_result.reporting_agro.trace['warnings'])
    statistics_result.diagnostics.extend(report_metadata.warnings)
    if report_metadata.reporting_inputs.battery_mass_kg is None and profile.metadata.powertrain in {'electric', 'hybrid'}:
        statistics_result.diagnostics.append(Diagnostic('Battery pack mass not specified; enter Battery pack mass (kg) to include it in the report',
            code='optional_battery_mass_missing', severity='info', user_visible=False))
    if not statistics_result.is_complete:
        missing_stats = [item.definition.statistic_id for item in statistics_result.unavailable_required_statistics]
        missing_kpis = [item.definition.kpi_id for item in statistics_result.unavailable_required_kpis]
        raise ExcelReportError(
            "Required profile statistics/KPIs are unavailable: "
            f"statistics={missing_stats}; kpis={missing_kpis}"
        )

    destination = Path(output_dir).expanduser().resolve()
    destination.mkdir(parents=True, exist_ok=True)
    plot_assets_dir = destination / "profile_plot_assets"
    plotting_result = render_profile_plots(dataset, profile, plot_assets_dir, resolution, math_result,
                                           reporting_agro=statistics_result.reporting_agro)
    required_channels = {
        channel.semantic_name for channel in (*profile.raw_channels, *profile.math_channels) if channel.required
    }
    required_unavailable_plots = [
        item for item in plotting_result.unavailable_plots if item.missing_semantic_names
        and required_channels.intersection(item.missing_semantic_names)
    ]
    if required_unavailable_plots:
        raise ExcelReportError(
            "Profile plots are unavailable: "
            + ", ".join(item.definition.plot_id for item in required_unavailable_plots)
        )

    channels_by_name = plotting_result.channels_by_semantic_name
    report_channels = _profile_report_channels(
        profile,
        channels_by_name,
        template_file=_profile_template_file(profile, template_file),
        strict_template=selection is None,
    )
    if selection is not None and selection.export_channels is not None:
        selected = set(selection.export_channels) | {"track_time"}
        report_channels = [channel for channel in report_channels if channel.channel_id in selected]
    comparison = _profile_template_comparison_rows(profile, dataset, report_channels, statistics_result, plotting_result)
    report_path = protect_source_path(destination / _profile_output_filename(profile, output_filename, report_metadata), source_path)
    manifest_path = destination / "profile_excel_report_manifest.json"
    summary_path = destination / "profile_excel_report_summary.txt"
    report_type = report_type or (profile.metadata.powertrain or profile.profile_id)

    continuous_assessment = assess_continuous_torque(dataset, profile, continuous_torque_inputs, resolution) if continuous_torque_inputs is not None else None
    workbook_structure = _write_profile_workbook(
        report_path,
        source_path=source_path,
        profile_path=profile_path,
        report_type=report_type,
        report_metadata=report_metadata,
        profile=profile,
        dataset=dataset,
        resolution=resolution,
        math_result=math_result,
        statistics_result=statistics_result,
        plotting_result=plotting_result,
        report_channels=report_channels,
        values_by_name=plotting_result.values_by_semantic_name,
        template_comparison=comparison,
        excel_plot_ids=selection.plots if selection is not None else None,
        bottom_operations=selection.bottom_operations if selection is not None else None,
        motor_performance=motor_performance,
        continuous_torque_assessment=continuous_assessment,
    )

    capability = workbook_structure.get('motor_capability')
    if capability and capability['status'] == 'omitted':
        statistics_result.diagnostics.append(Diagnostic(capability['warning'], code='motor_capability_omitted'))

    result = ProfileExcelReportResult(
        report_path=report_path,
        manifest_path=manifest_path,
        summary_path=summary_path,
        plot_assets_dir=plot_assets_dir,
        dataset=dataset,
        profile=profile,
        resolution=resolution,
        math_result=math_result,
        statistics_result=statistics_result,
        plotting_result=plotting_result,
        report_channels=report_channels,
        template_comparison=comparison,
        report_metadata=report_metadata,
        selection=selection,
        workbook_structure=workbook_structure,
        motor_performance=motor_performance,
        continuous_torque_assessment=continuous_assessment,
    )
    manifest_path.write_text(
        json.dumps(_profile_manifest(result, source_path, profile_path, report_type), indent=2),
        encoding="utf-8",
    )
    summary_path.write_text(_profile_summary(result), encoding="utf-8")
    return result


def _profile_output_filename(
    profile: ReportingProfile,
    output_filename: str | None,
    report_metadata: ReportMetadata | None = None,
) -> str:
    if output_filename is not None:
        return _plain_xlsx_filename(output_filename, "output_filename")
    source = report_metadata.source_filename if report_metadata is not None else profile.profile_id
    return source_report_filename(source, ".xlsx")


def _profile_template_file(profile: ReportingProfile, template_file: str | Path | None) -> Path | None:
    if template_file is None and profile.metadata.excel_template:
        candidate = Path(profile.metadata.excel_template).resolve()
        return candidate if candidate.is_file() else None
    if template_file is not None:
        path = Path(template_file).expanduser().resolve()
        if not path.exists():
            raise ExcelReportError(f"Profile Excel template file does not exist: {path}")
        return path
    template_by_profile = {
        "full_size_sprayer_diesel": "reference_files/Diesel Template.xlsx",
        "robosprayer_electric": "reference_files/Robo_Sprayer_Electrification_Tamplate_Electric_05.xlsx",
        "robosprayer_hybrid": "reference_files/Robo_Sprayer_Electrification_Tamplate_Hybrid_06.xlsx",
    }
    template = template_by_profile.get(profile.profile_id)
    if template is None:
        return None
    candidate = Path(template).resolve()
    return candidate if candidate.exists() else None


def _profile_report_channels(
    profile: ReportingProfile,
    channels_by_name: Mapping[str, ChannelInfo],
    *,
    template_file: Path | None = None,
    strict_template: bool = True,
) -> list[ChannelInfo]:
    if template_file is not None and profile.metadata.powertrain != "diesel":
        return _profile_report_channels_from_template(profile, channels_by_name, template_file, strict=strict_template)

    channels: list[ChannelInfo] = []
    for definition in profile.raw_channels:
        if not definition.for_report:
            continue
        if definition.semantic_name not in channels_by_name:
            if not definition.required:
                continue
            raise ExcelReportError(f"Resolved raw profile channel is unavailable: {definition.semantic_name}")
        channel = channels_by_name[definition.semantic_name]
        channels.append(
            replace(
                channel,
                channel_id=definition.semantic_name,
                source_name=definition.source_name,
                display_name=definition.report_name,
                unit=normalize_display_unit(definition.unit),
                kind=definition.channel_type.lower(),
            )
        )
    for definition in profile.math_channels:
        if definition.semantic_name not in channels_by_name:
            if not definition.required:
                continue
            raise ExcelReportError(f"Calculated profile MATH channel is unavailable: {definition.semantic_name}")
        channel = channels_by_name[definition.semantic_name]
        kind = channel.kind if channel.kind.lower() in {"vsm", "avl"} else "math"
        channels.append(
            replace(
                channel,
                channel_id=definition.semantic_name,
                source_name=definition.source_name,
                display_name=definition.report_name,
                unit=normalize_display_unit(definition.unit),
                kind=kind,
            )
        )
    return channels


def _profile_report_channels_from_template(
    profile: ReportingProfile,
    channels_by_name: Mapping[str, ChannelInfo],
    template_file: Path,
    *,
    strict: bool = True,
) -> list[ChannelInfo]:
    raw_by_name = profile.raw_by_semantic_name()
    math_by_name = profile.math_by_semantic_name()
    definitions: dict[str, Any] = {**raw_by_name, **math_by_name}
    definitions_by_exact_key: dict[tuple[str, str, str], list[str]] = {}
    definitions_by_key: dict[tuple[str, str], list[str]] = {}
    definitions_by_report_key: dict[tuple[str, str], list[str]] = {}
    definitions_by_alias_key: dict[tuple[str, str], list[str]] = {}
    for semantic_name, definition in definitions.items():
        channel_type = definition.channel_type.upper()
        definitions_by_exact_key.setdefault(
            (_template_channel_name(definition.source_name), _template_channel_name(definition.report_name), channel_type),
            [],
        ).append(semantic_name)
        definitions_by_key.setdefault((_template_channel_name(definition.source_name), channel_type), []).append(semantic_name)
        definitions_by_report_key.setdefault((_template_channel_name(definition.report_name), channel_type), []).append(semantic_name)
        for alias in getattr(definition, 'aliases', ()):
            definitions_by_alias_key.setdefault((_template_channel_name(alias), channel_type), []).append(semantic_name)

    channels: list[ChannelInfo] = []
    seen: set[str] = set()
    missing: list[str] = []
    # Historical selection tables contain additive tyre-total channels. Sergio
    # confirms rolling resistance already includes the soil components. Match
    # retired identities independently of template order and column positions.
    retired_tyre_channels = {
        _template_channel_name(name) for name in (
            "Tyre Total Resistance Power", "Tyre Total Resistance Energy [kWh]",
            "Tyre Total Resistance Energy [Wh]", "Tyre Total Resistance Energy Accumulated",
        )
    }
    for entry in _template_channel_order_entries(template_file):
        channel_type = entry["channel_type"].upper()
        if (channel_type == "MATH"
                and _template_channel_name(entry["source_name"]) in retired_tyre_channels
                and _template_channel_name(entry["report_name"]) in retired_tyre_channels):
            continue
        semantic_name = _consume_template_match(
            definitions_by_exact_key.get(
                (_template_channel_name(entry["source_name"]), _template_channel_name(entry["report_name"]), channel_type),
                [],
            ),
            seen,
        )
        if semantic_name is None:
            semantic_name = _consume_template_match(
                definitions_by_key.get((_template_channel_name(entry["source_name"]), channel_type), []),
                seen,
            )
        if semantic_name is None:
            semantic_name = _consume_template_match(
                definitions_by_report_key.get((_template_channel_name(entry["report_name"]), channel_type), []),
                seen,
            )
        if semantic_name is None:
            semantic_name = _consume_template_match(
                definitions_by_alias_key.get((_template_channel_name(entry['source_name']), channel_type), []), seen)
        if semantic_name is None:
            missing.append(f"{entry['source_name']} / {entry['report_name']} [{channel_type}]")
            continue
        seen.add(semantic_name)
        definition = definitions[semantic_name]
        if not getattr(definition, "for_report", True):
            continue
        if semantic_name not in channels_by_name:
            if getattr(definition, "required", True):
                raise ExcelReportError(f"Required profile channel from template is unavailable: {semantic_name}")
            continue
        channel = channels_by_name[semantic_name]
        kind = channel.kind if channel.kind.lower() in {"vsm", "avl"} else (
            "math" if channel_type == "MATH" else definition.channel_type.lower()
        )
        channels.append(
            replace(
                channel,
                channel_id=semantic_name,
                source_name=definition.source_name,
                display_name=definition.report_name,
                unit=normalize_display_unit(definition.unit),
                kind=kind,
            )
        )

    # Electric_05 omits Road Height from its selection; retain it when supplied.
    if "track_height" in channels_by_name and "track_height" not in seen:
        definition = raw_by_name["track_height"]
        channels.append(replace(channels_by_name["track_height"], channel_id="track_height",
                                display_name=definition.report_name, kind=definition.channel_type.lower()))
        seen.add("track_height")

    expected = {
        semantic_name
        for semantic_name, definition in definitions.items()
        if getattr(definition, "for_report", True) and (getattr(definition, "required", True) or semantic_name in channels_by_name)
    }
    omitted = sorted(expected - seen)
    if strict and (missing or omitted):
        raise ExcelReportError(
            "Sergio template channel order does not match the active profile: "
            f"missing_template_matches={missing[:10]}; omitted_profile_channels={omitted[:10]}"
        )
    return _move_channel_after(channels, "track_height", "track_gradient")


def _template_channel_name(value: str) -> str:
    # Older Hybrid labels omit energy units; both templates misspell Accumulated.
    return normalized_name(value.replace("Accomulated", "Accumulated").split(" [")[0])


def _consume_template_match(candidates: list[str], seen: set[str]) -> str | None:
    for semantic_name in candidates:
        if semantic_name not in seen:
            return semantic_name
    return None


def _move_channel_after(channels: list[ChannelInfo], channel_id: str, predecessor_id: str) -> list[ChannelInfo]:
    positions = {channel.channel_id: index for index, channel in enumerate(channels)}
    channel_index = positions.get(channel_id)
    predecessor_index = positions.get(predecessor_id)
    if channel_index is None or predecessor_index is None or channel_index == predecessor_index + 1:
        return channels
    channel = channels.pop(channel_index)
    if channel_index < predecessor_index:
        predecessor_index -= 1
    channels.insert(predecessor_index + 1, channel)
    return channels


def _template_channel_order_entries(template_file: Path) -> list[dict[str, str]]:
    workbook = load_workbook(template_file, read_only=True, data_only=True)
    try:
        sheet = next(
            worksheet
            for worksheet in workbook.worksheets
            if worksheet.cell(2, 2).value == "VSM Name"
            and worksheet.cell(2, 3).value == "Astauto Name"
            and worksheet.cell(2, 4).value == "Channel Type"
        )
    except StopIteration as exc:
        raise ExcelReportError(f"Template workbook has no channel selection sheet: {template_file}") from exc

    entries: list[dict[str, str]] = []
    for row, (source_name, report_name, channel_type, for_plot) in enumerate(
        sheet.iter_rows(min_row=3, min_col=2, max_col=5, values_only=True), start=3
    ):
        if source_name is None and report_name is None and channel_type is None:
            continue
        if not isinstance(source_name, str) or not isinstance(report_name, str) or not isinstance(channel_type, str):
            raise ExcelReportError(f"Invalid template channel-selection row {row} in {template_file}")
        entries.append(
            {
                "source_name": source_name.strip(),
                "report_name": report_name.strip(),
                "channel_type": channel_type.strip(),
                "for_plot": "yes" if for_plot else "",
            }
        )
    workbook.close()
    return entries


def _write_profile_workbook(
    output_path: Path,
    *,
    source_path: Path,
    profile_path: Path,
    report_type: str,
    report_metadata: ReportMetadata,
    profile: ReportingProfile,
    dataset: Any,
    resolution: ProfileResolutionResult,
    math_result: ProfileMathResult,
    statistics_result: ProfileStatisticsResult,
    plotting_result: ProfilePlottingResult,
    report_channels: list[ChannelInfo],
    values_by_name: Mapping[str, Any],
    template_comparison: list[dict[str, str]],
    excel_plot_ids: tuple[str, ...] | None = None,
    bottom_operations: tuple[str, ...] | None = None,
    motor_performance: MotorPerformanceCurve | None = None,
    continuous_torque_assessment: ContinuousTorqueAssessment | None = None,
) -> dict[str, Any]:
    workbook = Workbook()
    report = workbook.active
    report.title = _profile_sheet_name(profile, report_metadata)
    mapping_sheet = workbook.create_sheet("Rename From VSM to Astauto")
    metadata_sheet = workbook.create_sheet("Metadata")
    metadata_sheet.sheet_state = "hidden"
    _bind_agro_excel_sources(workbook, statistics_result, report, report_channels)

    thin = Side(style="thin", color="B7C9D6")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    title_fill = PatternFill("solid", fgColor="143642")
    vsm_fill = PatternFill("solid", fgColor="1F4E78")
    avl_fill = PatternFill("solid", fgColor="375623")
    math_fill = PatternFill("solid", fgColor="C65911")
    label_fill = PatternFill("solid", fgColor="D9EAF7")
    plot_header_fill = PatternFill("solid", fgColor="1F4E78")
    kpi_fill = PatternFill("solid", fgColor="548235")
    white_bold = Font(color="FFFFFF", bold=True)

    _write_profile_report_sheet(
        report,
        profile=profile,
        report_metadata=report_metadata,
        source_path=source_path,
        report_type=report_type,
        statistics_result=statistics_result,
        plotting_result=plotting_result,
        report_channels=report_channels,
        values_by_name=values_by_name,
        border=border,
        title_fill=title_fill,
        vsm_fill=vsm_fill,
        avl_fill=avl_fill,
        math_fill=math_fill,
        label_fill=label_fill,
        plot_header_fill=plot_header_fill,
        kpi_fill=kpi_fill,
        white_bold=white_bold,
        excel_plot_ids=excel_plot_ids,
        bottom_operations=bottom_operations,
    )
    _write_profile_channel_mapping_sheet(
        mapping_sheet,
        profile=profile,
        resolution=resolution,
        report_metadata=report_metadata,
        report_channels=report_channels,
        border=border,
        label_fill=label_fill,
        white_bold=white_bold,
    )
    _write_profile_metadata_sheet(
        metadata_sheet,
        source_path=source_path,
        profile_path=profile_path,
        profile=profile,
        report_metadata=report_metadata,
        report_type=report_type,
        dataset=dataset,
        resolution=resolution,
        math_result=math_result,
        statistics_result=statistics_result,
        plotting_result=plotting_result,
        report_channels=report_channels,
        border=border,
        label_fill=label_fill,
        white_bold=white_bold,
    )

    statistics_sheet = workbook.create_sheet("Statistics")
    autonomy_cell = _write_profile_statistics_sheet(
        statistics_sheet, statistics_result,
        report_metadata=report_metadata,
        border=border, label_fill=label_fill, kpi_fill=kpi_fill, white_bold=white_bold,
    )
    if profile.metadata.excel_template:
        columns = {channel.channel_id: i for i, channel in enumerate(report_channels, 1)}
        for row, item in enumerate(statistics_result.statistics, 2):
            if item.target_channel not in columns:
                continue
            letter = get_column_letter(columns[item.target_channel])
            extent = f"{quote_sheetname(report.title)}!{letter}5:{letter}{dataset.quality.sample_count+4}"
            formula = statistic_formula(item.definition.operation, extent, item.definition.nan_policy)
            if formula:
                write_formula(statistics_sheet.cell(row, 5), formula, item.value)
    if profile.metadata.powertrain == "diesel":
        for column, width in (("A", 42), ("B", 42), ("D", 42)):
            statistics_sheet.column_dimensions[column].width = width
        for row in statistics_sheet:
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    from .profile_kpi_formulas import write_profile_kpi_formulas
    compiler = write_profile_kpi_formulas(workbook, report, statistics_result, report_channels)
    write_agro_statistics_formulas(workbook, statistics_result, report_metadata)
    if autonomy_cell is not None:
        compiler.write_autonomy(autonomy_cell)
    _write_torque_maps_sheet(workbook, plotting_result, excel_plot_ids)

    motor_record = None
    if motor_performance is not None:
        from .motor_performance_excel import write_motor_performance
        motor_record = write_motor_performance(workbook, motor_performance)
        # The visible live table owns the points; keep this metadata cell small
        # even when a user supplies thousands of rows. The manifest retains all inputs.
        metadata_sheet.append(('Motor performance capability inputs', json.dumps({
            key: value for key, value in motor_record.items()
            if key not in {'motor_speed_rpm', 'motor_peak_torque_nm'}})))

    continuous_record = None
    if continuous_torque_assessment is not None:
        from .continuous_torque_excel import write_continuous_torque
        table = write_continuous_torque(workbook, continuous_torque_assessment, motor_performance, excel_plot_ids)
        continuous_record = {**continuous_torque_assessment.summary(), 'excel_table': table}
        compact = {key: continuous_record[key] for key in ('duration_s', 'origin', 'manual_provenance', 'excel_editing_note')}
        compact['excel_table'] = table
        if continuous_torque_assessment.analysis:
            compact['motors'] = [{k:v for k,v in m.summary().items() if k != 'episodes'} for m in continuous_torque_assessment.analysis.motors]
        metadata_sheet.append(('Continuous torque assessment', json.dumps(compact)))

    from .motor_duty_excel import write_motor_duty_summary
    motor_duty = write_motor_duty_summary(workbook, dataset, profile, continuous_torque_assessment, motor_performance)

    capability = None
    if profile.metadata.powertrain in {'electric', 'hybrid'}:
        from .motor_capability_excel import write_motor_capability
        capability = write_motor_capability(workbook, motor_performance, continuous_torque_assessment)
        metadata_sheet.append(('Motor torque and power', json.dumps(capability)))

    structure = {
        'visible_sheet_names': [s.title for s in workbook if s.sheet_state == 'visible'],
        'hidden_sheet_names': [s.title for s in workbook if s.sheet_state != 'visible'],
        'agro_source': {key: {'sheet': location[0].title, 'column': get_column_letter(location[1])}
                        for key, location in getattr(workbook, '_report_agro_source', {}).items()
                        if key != 'reason'},
        'agro_source_note': getattr(workbook, '_report_agro_source', {}).get('reason', 'Source unavailable'),
        **({'motor_performance_curve': motor_record} if motor_record is not None else {}),
        **({'continuous_torque_assessment': continuous_record} if continuous_record is not None else {}),
        **({'motor_duty_summary': motor_duty} if motor_duty is not None else {}),
        **({'motor_capability': capability} if capability is not None else {}),
    }
    for cells in metadata_sheet:
        if cells[0].value in {'Visible sheets', 'Hidden sheets'}:
            key = 'visible_sheet_names' if cells[0].value == 'Visible sheets' else 'hidden_sheet_names'
            cells[1].value = ', '.join(structure[key])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    save_report_workbook(workbook, output_path)
    return structure


def _write_torque_maps_sheet(workbook, result, selected_ids=None):
    """Keep native XY sources independent of the main report's export selection."""
    definitions = [p for p in result.profile.plots if p.report_group == "torque_maps"]
    if not definitions or (selected_ids is not None and not any(p.plot_id in selected_ids for p in definitions)):
        return
    sheet = workbook.create_sheet("Torque Maps")
    sheet.sheet_view.showGridLines = False
    sheet.sheet_view.zoomScale = 80
    sheet.merge_cells("A1:Z1")
    sheet["A1"] = "Torque\u2013Speed Operating Maps"
    sheet["A1"].font = Font(name="Calibri", size=22, bold=True, color="FFFFFF")
    sheet["A1"].fill = PatternFill("solid", fgColor="17365D")
    sheet.row_dimensions[1].height = 34
    sheet.merge_cells("A2:Z2")
    sheet["A2"] = "Scenario: " + result.dataset.source_path.name
    sheet.merge_cells("A3:Z3")
    sheet["A3"] = (f"Source rows {result.dataset.quality.data_start_row}\u2013{result.dataset.quality.data_end_row}; "
                    "all signed paired samples retained. No capability curves or drivetrain conversions.")
    for row in (2, 3):
        sheet.cell(row, 1).alignment = Alignment(wrap_text=True, vertical="center")
        sheet.row_dimensions[row].height = 30
    for col in range(1, max(27, sum(len(p.series) for p in definitions) * 6 + 1)):
        sheet.column_dimensions[get_column_letter(col)].width = 12
    for row in (35, 36, 37):
        sheet.row_dimensions[row].height = 45
    series_col = 1
    for panel, plot_id in enumerate(("torque_map_powertrain", "torque_map_wheels")):
        definition = next((p for p in definitions if p.plot_id == plot_id), None)
        if definition is None:
            continue
        chosen = selected_ids is None or plot_id in selected_ids
        prepared = _prepare_plot_definition(definition, result.channels_by_semantic_name,
                                            result.values_by_semantic_name, result.sample_count)
        available = chosen and isinstance(prepared, tuple)
        columns = {}
        diagnostics = result.series_diagnostics.get(plot_id, ())
        for item in definition.series:
            x_name = item.x or definition.x
            state = next((s for s in diagnostics if s["y"] == item.semantic_name), {})
            x, y = result.values_by_semantic_name.get(x_name), result.values_by_semantic_name.get(item.semantic_name)
            label = item.label or item.component or item.semantic_name
            x_channel, y_channel = result.channels_by_semantic_name.get(x_name), result.channels_by_semantic_name.get(item.semantic_name)
            for row, text in ((34, label), (35, "RPM source: " + (x_channel.source_name if x_channel else x_name)),
                              (36, "Torque source: " + (y_channel.source_name if y_channel else item.semantic_name)),
                              (37, "Location: " + (item.measurement_location or "unspecified")),
                              (38, state.get("status", "unavailable") + ": " + state.get("reason", "source unavailable"))):
                sheet.merge_cells(start_row=row, start_column=series_col, end_row=row, end_column=series_col+4)
                cell = sheet.cell(row, series_col, text)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                if row == 34:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="17365D")
                if row == 38:
                    sheet.row_dimensions[row].height = max(sheet.row_dimensions[row].height or 15, 45)
            for offset, title in enumerate(("Source row", "Sample index", "Time [s]", "Speed [rpm]", "Torque [Nm]")):
                cell = sheet.cell(39, series_col+offset, title)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="305E85")
            # Unavailable pairs have no fabricated chart data. Inactive zero pairs
            # retain their source table and are explicitly excluded from the map.
            if state.get("included") or state.get("status") == "inactive":
                times = result.values_by_semantic_name.get("track_time")
                for offset, (rpm, torque) in enumerate(zip(x, y)):
                    source_row = result.dataset.quality.data_start_row + offset
                    values = (source_row, source_row-(result.dataset.quality.unit_row or result.dataset.quality.header_row)-1,
                              float(times[offset]) if times is not None else None, float(rpm), float(torque))
                    for j, value in enumerate(values):
                        sheet.cell(40+offset, series_col+j, value).number_format = "0" if j < 2 else "0.000000"
                # Every component gets distinct native X and Y ranges, even if
                # two components happen to have identical arrays in this scenario.
                columns[x_name] = series_col+3
                columns[item.semantic_name] = series_col+4
            series_col += 6
        if available:
            native, _ = prepared
            chart = _build_native_scatter_chart(native, report_sheet=sheet, channel_column_by_id=columns,
                data_start_row=40, data_end_row=39+result.sample_count, chart_index=500+panel)
        else:
            reason = "Not selected" if not chosen else prepared.reason
            chart = _make_scatter_shell(definition.title + " - Unavailable", x_title=definition.x_label,
                y_title=definition.primary_y_label, x_axis_id=105001+panel*10, y_axis_id=105002+panel*10, y_position="l")
            chart.scatterStyle = "marker"
            chart.legend = None
            # Retain editable XY source slots using genuinely blank cells.
            # No marker, simulated point or numeric value is introduced.
            placeholder = Series(Reference(sheet, min_col=2, min_row=32, max_row=32),
                                 Reference(sheet, min_col=1, min_row=32, max_row=32),
                                 title="Unavailable - no validated operating points")
            placeholder.marker.symbol = "none"
            placeholder.graphicalProperties.line.noFill = True
            chart.series.append(placeholder)
            chart.display_blanks = "gap"
            sheet.merge_cells(start_row=28, start_column=1+panel*13, end_row=31, end_column=12+panel*13)
            sheet.cell(28, 1+panel*13, reason).alignment = Alignment(wrap_text=True, vertical="top")
        chart.width, chart.height = 23, 10.5
        _apply_profile_chart_layout(chart)
        # Preserve the baseline's automatic numeric axes and marker sizes.
        # Added manufacturer series can extend beyond the simulation cloud.
        for axis in (chart.x_axis, chart.y_axis):
            axis.scaling.min = axis.scaling.max = axis.majorUnit = None
        if available:
            for series in chart.series:
                series.marker.size = 3
        sheet.add_chart(chart, "A6" if panel == 0 else "N6")
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
    sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 0
    sheet.print_options.horizontalCentered = True
    sheet.print_title_rows = "1:3"


def _bind_agro_excel_sources(workbook, result, report=None, report_channels=()):
    """Reuse report channels; put missing dependencies in existing Metadata columns."""
    agro = result.reporting_agro
    if agro is None or agro.mass_values is None:
        return
    trace = agro.trace['mass_source']
    columns = {c.channel_id: i for i, c in enumerate(report_channels, 1)}
    selected = next(((name, item) for name, item in result.resolution.resolved.items()
                     if item.channel.channel_id == trace.get('raw_channel_id') and name in columns), None)
    raw_location = (report, columns[selected[0]]) if report is not None and selected else None
    distance_location = (report, columns['track_distance']) if report is not None and 'track_distance' in columns else None
    mass_location = None
    if raw_location and trace['policy'] == 'direct_mass':
        mass_location = raw_location
    elif raw_location and 'agrochemical_discharge' in columns:
        definition = result.profile.math_by_semantic_name().get('agrochemical_discharge')
        # Formula identity and source identity both matter: equal samples alone
        # cannot establish that a different mass channel is interchangeable.
        if definition and definition.expression and definition.dependencies == (selected[0],):
            expected = [f'-1 * {selected[0]} / 9.81', f'-{selected[0]} / 9.81', f'{selected[0]} / -9.81']
            expression = ast.dump(ast.parse(definition.expression, mode='eval'))
            if (expression in {ast.dump(ast.parse(e, mode='eval')) for e in expected}
                    and np.array_equal(result.math_result.values_by_semantic_name.get('agrochemical_discharge'), agro.mass_values)):
                mass_location = (report, columns['agrochemical_discharge'])
    if mass_location and distance_location:
        workbook._report_agro_source = {'raw': raw_location, 'mass': mass_location, 'distance': distance_location,
            'reason': 'Existing main-report source and canonical mass channels; no duplicate worksheet'}
        return
    # Respect independent exports and preserve legacy Diesel 9.80665 MATH values.
    # The reporting convention remains 9.81; never reuse an incompatible column.
    # Metadata already exists in every report. Reserve only its unused D:F
    # columns; A:B keep the original metadata layout. No auxiliary sheet or
    # visible report column is created, and independent export choices stand.
    source_sheet = workbook['Metadata']
    source_sheet.cell(3, 4, 'Configured raw mass source')
    source_sheet.cell(3, 5, 'Reporting remaining mass [kg]')
    source_sheet.cell(3, 6, 'Cumulative distance')
    source_sheet.cell(1, 4, str(trace.get('raw_header')) + ' | ' + trace['policy'] + ' | ' + trace['assumption'])
    source_sheet.cell(2, 4, trace['provenance'])
    for row in (1, 2):
        source_sheet.merge_cells(start_row=row, start_column=4, end_row=row, end_column=6)
        source_sheet.cell(row, 4).alignment = Alignment(wrap_text=True, vertical='top')
    source_sheet.cell(4, 4, trace.get('effective_unit'))
    source_sheet.cell(4, 5, 'kg')
    raw_id = trace.get('raw_channel_id')
    raw = result.dataset.values[:, result.dataset.channel_index(raw_id)] if raw_id else None
    d_item = result.resolution.resolved.get('track_distance')
    if d_item:
        source_sheet.cell(4, 6, d_item.effective_unit)
    distances_data = result.dataset.values[:, result.dataset.channel_index(d_item.channel.channel_id)] if d_item else None
    for index, value in enumerate(agro.mass_values, 5):
        if raw is not None and raw_location is None:
            source_sheet.cell(index, 4, float(raw[index - 5]))
        if mass_location is None:
            raw_sheet, raw_column = raw_location or (source_sheet, 4)
            reference = f'{quote_sheetname(raw_sheet.title)}!{get_column_letter(raw_column)}{index}'
            expression = f'=-{reference}/9.81' if trace['policy'] == 'force_inference' else f'={reference}'
            write_formula(source_sheet.cell(index, 5), expression, float(value))
        if distances_data is not None and distance_location is None:
            d_value = float(distances_data[index - 5])
            if math.isfinite(d_value):
                source_sheet.cell(index, 6, d_value)
    for col in ('D', 'E', 'F'):
        source_sheet.column_dimensions[col].hidden = True
    workbook._report_agro_source = {'raw': raw_location or (source_sheet, 4),
        'mass': mass_location or (source_sheet, 5), 'distance': distance_location or (source_sheet, 6),
        'reason': 'Existing Metadata helper columns: selected dependencies are unexported or legacy MATH uses a different source/gravity'}


def _write_profile_report_sheet(
    sheet: Any,
    *,
    profile: ReportingProfile,
    report_metadata: ReportMetadata,
    source_path: Path,
    report_type: str,
    statistics_result: ProfileStatisticsResult,
    plotting_result: ProfilePlottingResult,
    report_channels: list[ChannelInfo],
    values_by_name: Mapping[str, Any],
    border: Border,
    title_fill: PatternFill,
    vsm_fill: PatternFill,
    avl_fill: PatternFill,
    math_fill: PatternFill,
    label_fill: PatternFill,
    plot_header_fill: PatternFill,
    kpi_fill: PatternFill,
    white_bold: Font,
    excel_plot_ids: tuple[str, ...] | None = None,
    bottom_operations: tuple[str, ...] | None = None,
) -> None:
    channel_count = len(report_channels)
    sample_count = statistics_result.dataset.quality.sample_count
    data_start_row = _PROFILE_DATA_START_ROW
    data_end_row = data_start_row + sample_count - 1
    channel_columns = {channel.channel_id: index for index, channel in enumerate(report_channels, start=1)}
    math_definitions = profile.math_by_semantic_name()
    math_formulas = {}
    for channel in report_channels:
        if channel.kind.lower() != "math":
            continue
        definition = math_definitions[channel.channel_id]
        formula = profile_arithmetic_formula(definition.expression, channel_columns, DEFAULT_PROFILE_MATH_CONSTANTS)
        if formula and all(np.isfinite(values_by_name[name]).all() for name in definition.dependencies):
            math_formulas[channel.channel_id] = formula

    summary_start_col = channel_count + 2

    title = sheet.cell(1, 1, report_metadata.report_title)
    title.fill = title_fill
    title.font = Font(color="FFFFFF", bold=True, size=13)
    title.border = border
    sheet.cell(2, 1, f"{client_display_filename(source_path)} | {sample_count} samples | {report_type}").border = border

    rms_results = _write_profile_rms_blocks(
        sheet,
        statistics_result,
        channel_columns,
        title_fill=title_fill,
        border=border,
        white_bold=white_bold,
    )

    for col_index, channel in enumerate(report_channels, start=1):
        channel_type = channel.kind.upper()
        fill = math_fill if channel_type == "MATH" else avl_fill if channel_type == "AVL" else vsm_fill
        name_cell = sheet.cell(3, col_index, _main_report_header(channel.display_name, channel.unit))
        unit_cell = sheet.cell(4, col_index, channel.unit or "-")
        if channel.kind.lower() == "math":
            definition = math_definitions[channel.channel_id]
            temporal = profile.metadata.excel_template and profile_temporal_formula(
                definition.expression, channel_columns, data_start_row, data_start_row, col_index)
            mode = ("Live Excel calculation; select a data cell to inspect its formula."
                    if channel.channel_id in math_formulas or temporal else
                    "Python-calculated values retained for integration/cumulative or unsupported expressions.")
            unit_suffix = f" [{channel.unit or '-'}]"
            note_title = channel.display_name if channel.display_name.endswith(unit_suffix) else channel.display_name + unit_suffix
            text = (f"{note_title}\n"
                    f"{_profile_equation_text(definition, channel.kind)}\n{mode}")
            name_cell.comment = Comment(text, "Astauto")
            name_cell.comment.width = 640
            name_cell.comment.height = max(160, 18 * sum(max(1, len(textwrap.wrap(line, 80))) for line in text.splitlines()))
        for cell in (name_cell, unit_cell):
            cell.fill = fill
            cell.font = white_bold
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_index, channel in enumerate(report_channels, start=1):
        values = np.asarray(values_by_name[channel.channel_id], dtype=np.float64)
        if values.size != sample_count:
            raise ExcelReportError(
                f"Profile channel '{channel.channel_id}' has {values.size} samples; expected {sample_count}"
            )
        number_format = _number_format(channel.unit)
        for row_offset, raw_value in enumerate(values):
            cell = sheet.cell(data_start_row + row_offset, col_index, float(raw_value))
            if channel.channel_id in math_formulas:
                write_formula(cell, math_formulas[channel.channel_id].format(row=cell.row), float(raw_value))
            elif profile.metadata.excel_template and channel.kind.lower() == "math":
                formula = profile_temporal_formula(math_definitions[channel.channel_id].expression,
                                                   channel_columns, cell.row, data_start_row, col_index)
                if formula:
                    write_formula(cell, formula, float(raw_value))
            cell.number_format = number_format

    operation_rows = _bottom_statistic_rows(statistics_result)
    bottom_style = {"fill": label_fill, "border": border, "font": Font(bold=True)}
    channel_results = _write_universal_bottom_statistics(
        sheet, report_channels, values_by_name, data_start_row, data_end_row,
        operation_rows, style=bottom_style, number_format="0.000",
        selected_operations=bottom_operations,
    )
    if profile.metadata.excel_template:
        for col_index, channel in enumerate(report_channels, 1):
            if col_index == 1:
                continue
            letter = get_column_letter(col_index)
            extent = f"{letter}{data_start_row}:{letter}{data_end_row}"
            values = np.asarray(values_by_name[channel.channel_id])
            for operation in ("max", "min", "last", "first"):
                if (operation, channel.channel_id) not in channel_results:
                    continue
                value, _, _ = compute_statistic(values, operation, "omit")
                write_formula(sheet.cell(operation_rows[operation], col_index),
                              statistic_formula(operation, extent), value)
    bottom_results = dict(rms_results)
    # Configuration still selects summary metrics and additional statistics.
    # It no longer selects which channels receive the four basic Excel results.
    for item in statistics_result.statistics:
        operation = item.definition.operation
        col = channel_columns.get(item.target_channel)
        if col is None:
            continue
        if operation in FORMULA_OPERATIONS:
            if col == 1:
                # The four Time-column cells contain labels, not statistics.
                continue
            if (operation, item.target_channel) in channel_results:
                bottom_results[item.definition.statistic_id] = channel_results[(operation, item.target_channel)]
        elif item.definition.placement_group != "top_rms" and operation in operation_rows:
            cell = sheet.cell(operation_rows[operation], col, item.value)
            if profile.metadata.excel_template:
                letter = get_column_letter(col)
                formula = statistic_formula(operation, f"{letter}{data_start_row}:{letter}{data_end_row}", item.definition.nan_policy)
                if formula:
                    write_formula(cell, formula, item.value)
            bottom_results[item.definition.statistic_id] = cell.coordinate
            cell.number_format = "0.000"
            for attribute, value in bottom_style.items():
                setattr(cell, attribute, value)

    _write_profile_right_summary(
        sheet,
        statistics_result,
        report_metadata=report_metadata,
        start_col=summary_start_col,
        start_row=3,
        bottom_results=bottom_results,
        border=border,
        label_fill=plot_header_fill,
        white_bold=white_bold,
    )

    _write_profile_plots_on_report_sheet(
        sheet,
        plotting_result,
        start_row=8 if profile.metadata.powertrain == "diesel" else 6,
        start_col=summary_start_col,
        channel_columns=channel_columns,
        border=border,
        label_fill=plot_header_fill,
        white_bold=white_bold,
        selected_ids=excel_plot_ids,
    )

    sheet.freeze_panes = "B6"
    for col_index, channel in enumerate(report_channels, start=1):
        width = min(max(len(channel.display_name), 9), 16 if channel.kind != "math" else 18)
        sheet.column_dimensions[get_column_letter(col_index)].width = width
    for col_index in range(summary_start_col, summary_start_col + 42):
        if sheet.cell(3, col_index).value != AUTONOMY_LABEL:
            sheet.column_dimensions[get_column_letter(col_index)].width = 13
    sheet.row_dimensions[1].height = 24
    sheet.row_dimensions[2].height = 24
    sheet.row_dimensions[3].height = 42
    sheet.row_dimensions[4].height = 22
    if profile.metadata.powertrain == "diesel":
        # Preserve the taller Diesel summary/channel headings on row 3.
        # Charts start below the five frozen header rows.
        sheet.row_dimensions[3].height = 60
        sheet.cell(2, 1).alignment = Alignment(wrap_text=True, vertical="top")


def _top_summary_column(
    target_channel: str,
    report_channels: list[ChannelInfo],
    channel_columns: Mapping[str, int],
) -> int:
    if target_channel in channel_columns:
        return channel_columns[target_channel]
    target_prefix = normalized_name(target_channel)
    for channel in report_channels:
        if normalized_name(channel.channel_id).startswith(target_prefix):
            return channel_columns[channel.channel_id]
    return min(9, len(report_channels))


def _write_profile_rms_blocks(
    sheet: Any,
    statistics_result: ProfileStatisticsResult,
    channel_columns: Mapping[str, int],
    *,
    title_fill: PatternFill,
    border: Border,
    white_bold: Font,
) -> dict[str, str]:
    occupied: list[tuple[int, int]] = []
    references: dict[str, str] = {}
    for item in statistics_result.statistics:
        if item.definition.placement_group != "top_rms":
            continue
        if item.target_channel not in channel_columns:
            continue
        start_col, end_col, value_col = _rms_block_columns(item.definition.statistic_id, item.target_channel, channel_columns)
        start_col, end_col, value_col = _non_overlapping_rms_range(start_col, end_col, value_col, occupied)
        occupied.append((start_col, end_col))
        sheet.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
        label = sheet.cell(1, start_col, item.definition.display_name or item.channel_display_name)
        value = sheet.cell(2, value_col, _excel_display_number(item.value))
        references[item.definition.statistic_id] = value.coordinate
        for col in range(start_col, end_col + 1):
            for row in (1, 2):
                cell = sheet.cell(row, col)
                cell.fill = title_fill
                cell.font = white_bold
                cell.border = border
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        label.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        value.number_format = "0.000"
        if getattr(statistics_result.profile.metadata, "excel_template", None) and item.definition.operation == "rms":
            letter = get_column_letter(channel_columns[item.target_channel])
            extent = f"{letter}5:{letter}{item.sample_count+4}"
            write_formula(value, statistic_formula("rms", extent, item.definition.nan_policy), item.value)
        elif statistics_result.profile.metadata.powertrain == "diesel":
            # Reuse the Electric top block, with a live sample-RMS formula.
            # SUMSQ squares the existing source in place (Nm^2 / kW^2), so
            # SQRT restores Nm / kW without adding helper data columns.
            letter = get_column_letter(channel_columns[item.target_channel])
            end_row = _PROFILE_DATA_START_ROW + item.sample_count - 1
            extent = f"{letter}{_PROFILE_DATA_START_ROW}:{letter}{end_row}"
            write_formula(value, f"=SQRT(SUMSQ({extent})/COUNT({extent}))", item.value)
            if item.channel_unit:
                value.number_format = f'0.000" {item.channel_unit}"'
        elif item.definition.operation == "rms":
            letter = get_column_letter(channel_columns[item.target_channel])
            end_row = _PROFILE_DATA_START_ROW + item.sample_count - 1
            extent = f"{letter}{_PROFILE_DATA_START_ROW}:{letter}{end_row}"
            formula = f"SQRT(SUMSQ({extent})/COUNT({extent}))"
            if item.definition.nan_policy != "omit":
                formula = f"IF(COUNT({extent})=ROWS({extent}),{formula},NA())"
            write_formula(value, "=" + formula, item.value)
    return references


def _non_overlapping_rms_range(
    start_col: int,
    end_col: int,
    value_col: int,
    occupied: list[tuple[int, int]],
) -> tuple[int, int, int]:
    width = end_col - start_col
    value_offset = value_col - start_col
    for occupied_start, occupied_end in occupied:
        if start_col <= occupied_end and end_col >= occupied_start:
            start_col = occupied_end + 1
            end_col = start_col + width
            value_col = start_col + value_offset
    return start_col, end_col, value_col


def _rms_block_columns(
    statistic_id: str,
    target_channel: str,
    channel_columns: Mapping[str, int],
) -> tuple[int, int, int]:
    if statistic_id == "battery_power_rms" and "total_edu_elect_power" in channel_columns:
        start_col = channel_columns["total_edu_elect_power"]
        return start_col, start_col + 2, start_col + 2
    if statistic_id == "battery_heatflow_rms" and "battery_heatflow_squared" in channel_columns:
        start_col = channel_columns["battery_heatflow_squared"]
        return start_col, start_col + 3, start_col
    target_col = channel_columns.get(target_channel, min(channel_columns.values()))
    return max(1, target_col - 1), target_col + 1, target_col


def _write_profile_right_summary(
    sheet: Any,
    statistics_result: ProfileStatisticsResult,
    *,
    report_metadata: ReportMetadata,
    bottom_results: Mapping[str, str],
    start_col: int,
    start_row: int,
    border: Border,
    label_fill: PatternFill,
    white_bold: Font,
) -> None:
    canonical_references = {
        item.definition.statistic_id: f"'Statistics'!E{row}"
        for row, item in enumerate(statistics_result.statistics, start=2)
    }
    canonical_references.update({
        item.definition.kpi_id: f"'Statistics'!C{row}"
        for row, item in enumerate(statistics_result.kpis, start=len(statistics_result.statistics) + 5)
    })
    extra_rows = reporting_metric_rows(statistics_result, report_metadata)
    extra_start = len(statistics_result.statistics) + len(statistics_result.kpis) + 8
    extras = {item['metric_id']: (item, f"'Statistics'!C{extra_start + index}")
              for index, item in enumerate(extra_rows)}
    items = _profile_right_summary_items(statistics_result)
    for item in items:
        if item['metric_id'] == 'agrochemical_discharge_max' and 'agro_capacity_observed_kg' in extras:
            extra, reference = extras['agro_capacity_observed_kg']
            # Keep the fixed-width summary header legible; the observed-load
            # qualification and complete source definition live in Statistics.
            item.update(label=_summary_label(extra['label'], extra['unit']),
                        value=extra['value'] if extra['value'] is not None else 'N/A', reference=reference,
                        number_format=extra['number_format'])
    existing_capacity = any(item['metric_id'] == 'agrochemical_discharge_max' for item in items)
    for extra, reference in extras.values():
        if extra['metric_id'] == 'agro_capacity_observed_kg' and existing_capacity:
            continue
        value = extra['display'] if extra['metric_id'] == 'battery_mass_kg' else extra['value'] if extra['value'] is not None else 'N/A'
        label = extra['label'] if extra['metric_id'] == AUTONOMY_ID else _summary_label(extra['label'], extra['unit'])
        items.append({'metric_id': extra['metric_id'], 'label': label,
                      'value': value, 'reference': reference, 'number_format': extra.get('number_format', 'General')})
    for offset, item in enumerate(items):
        col = start_col + offset
        label = sheet.cell(start_row, col, item["label"])
        value = sheet.cell(start_row + 1, col)
        reference = item.get('reference') or bottom_results.get(item['metric_id']) or canonical_references[item['metric_id']]
        write_formula(value, "=" + reference, item["value"])
        if item['metric_id'] == AUTONOMY_ID:
            autonomy = statistics_result.battery_autonomy
            label.comment = Comment('At generation: ' + extras[AUTONOMY_ID][0]['definition'], 'Astauto')
            note = sheet.cell(start_row + 2, col, 'At generation: ' + ' '.join(
                part for part in (autonomy.cycle_note, autonomy.warning) if part))
            note.alignment = Alignment(horizontal='center', wrap_text=True)
            if autonomy.reason:
                value.comment = Comment('At generation: ' + autonomy.reason, 'Astauto')
            sheet.column_dimensions[get_column_letter(col)].width = 55
        elif item['metric_id'] == 'agro_discharge_rate_L_per_m':
            inputs = report_metadata.reporting_inputs
            hint, fallback = 'See Statistics', '"See Statistics"'
            if not inputs.agro_volume_source and not inputs.agro_flow_source:
                mass_row, mass_ref = extras['agro_mass_discharge_rate_kg_per_m']
                fallback = f'IF(ISNUMBER({mass_ref}),"Check density (kg/L)",{fallback})'
                if mass_row['value'] is not None:
                    hint = 'Check density (kg/L)'
            note = sheet.cell(start_row + 2, col)
            write_formula(note, f'=IF(ISNUMBER({reference}),"",{fallback})', hint if item['value'] == 'N/A' else '')
            note.alignment = Alignment(horizontal='center')
        elif item['metric_id'] == 'agro_discharge_rate_kg_per_km':
            name_ref = reference.replace("!C", "!B")
            write_formula(label, f'={name_ref}&" [kg/km]"', item['label'])
            note = sheet.cell(start_row + 2, col)
            hint = ('See Statistics' if item['value'] == 'N/A' else
                    'Mixed: net can cancel' if '(mixed)' in item['label'] else 'Per final distance counter')
            write_formula(note, f'=IF(ISNUMBER({reference}),IF(RIGHT({name_ref},7)="(mixed)",'
                                f'"Mixed: net can cancel","Per final distance counter"),"See Statistics")', hint)
            note.alignment = Alignment(horizontal='center')
        label.fill = label_fill
        label.font = white_bold
        label.border = border
        label.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        value.border = border
        value.alignment = Alignment(horizontal="center", vertical="center")
        value.number_format = item.get('number_format', '0.000')
        if 'number_format' in item:
            # New fields may extend beyond the template's pre-sized summary grid.
            dimension = sheet.column_dimensions[get_column_letter(col)]
            minimum_width = 28 if 'Charge/Discharge' in item['label'] or 'Volumetric Throughput' in item['label'] else 18
            dimension.width = max(dimension.width or 13, minimum_width)


def _profile_right_summary_items(statistics_result: ProfileStatisticsResult) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for metric in build_canonical_report_metrics(statistics_result):
        if statistics_result.profile.metadata.powertrain == "diesel" and metric.placement_group != "diesel_executive":
            continue
        unit = 'kg' if metric.metric_id == 'agrochemical_discharge_max' else metric.unit
        items.append({"metric_id": metric.metric_id, "label": _summary_label(metric.excel_label, unit), "value": metric.value})
    return items


def _summary_label(label: str, unit: str | None) -> str:
    return f"{label} [{unit}]" if unit and unit != "-" else label


def _main_report_header(display_name: str, unit: str | None) -> str:
    suffix = f" ({unit})" if unit else ""
    if suffix and display_name.endswith(suffix):
        return display_name[: -len(suffix)]
    return display_name


def _excel_display_number(value: Any) -> Any:
    if isinstance(value, (int, float)) and abs(float(value)) < 1e-12:
        return 0.0
    return value


def _write_universal_bottom_statistics(
    sheet: Any,
    report_channels: list[ChannelInfo],
    values_by_id: Mapping[str, Any],
    data_start_row: int,
    data_end_row: int,
    operation_rows: Mapping[str, int],
    *,
    style: Mapping[str, Any],
    number_format: str | None = None,
    selected_operations: tuple[str, ...] | None = None,
) -> dict[tuple[str, str], str]:
    """Give every channel after Time four formulas, independently of selection.

    The first exported column holds these four labels rather than Time formulas.
    Every subsequent exported channel receives all four. Cached values follow Excel:
    MAX/MIN ignore exported blanks; a direct reference to a blank returns zero.
    """
    references = {}
    for operation, row in operation_rows.items():
        if selected_operations is not None and operation not in selected_operations:
            continue
        label_col = 1 if operation in FORMULA_OPERATIONS else len(report_channels) + 1
        label = sheet.cell(row, label_col, operation.replace("_", " ").upper())
        for attribute, value in style.items():
            setattr(label, attribute, value)
    for col, channel in enumerate(report_channels, 1):
        if col == 1:
            continue
        letter = get_column_letter(col)
        extent = f"{letter}{data_start_row}:{letter}{data_end_row}"
        values = np.asarray(values_by_id[channel.channel_id], dtype=np.float64)
        finite = values[np.isfinite(values)]
        formulas = {
            "max": (f"=MAX({extent})", float(finite.max()) if finite.size else 0.0),
            "min": (f"=MIN({extent})", float(finite.min()) if finite.size else 0.0),
            "last": (f"={letter}{data_end_row}", float(values[-1]) if np.isfinite(values[-1]) else 0.0),
            "first": (f"={letter}{data_start_row}", float(values[0]) if np.isfinite(values[0]) else 0.0),
        }
        for operation, (formula, cached_value) in formulas.items():
            if selected_operations is not None and operation not in selected_operations:
                continue
            cell = sheet.cell(operation_rows[operation], col)
            write_formula(cell, formula, cached_value)
            cell.number_format = number_format or _number_format(channel.unit)
            for attribute, value in style.items():
                setattr(cell, attribute, value)
            references[(operation, channel.channel_id)] = cell.coordinate
    return references


def _bottom_statistic_rows(statistics_result: ProfileStatisticsResult) -> dict[str, int]:
    operations = ["max", "min", "last", "first", "sum"]
    if statistics_result.profile.metadata.powertrain == "diesel":
        operations = ["max", "min", "last", "first"]
    present = {
        item.definition.operation
        for item in statistics_result.statistics
        if item.definition.placement_group != "top_rms"
    }
    return {
        operation: _PROFILE_DATA_START_ROW + statistics_result.dataset.quality.sample_count + index
        for index, operation in enumerate(operations)
        if operation in FORMULA_OPERATIONS or operation in present
    }


def _write_profile_kpi_block(
    sheet: Any,
    statistics_result: ProfileStatisticsResult,
    start_row: int,
    *,
    border: Border,
    kpi_fill: PatternFill,
    white_bold: Font,
) -> None:
    sheet.cell(start_row, 1, "Engineering KPIs")
    sheet.cell(start_row, 1).fill = kpi_fill
    sheet.cell(start_row, 1).font = white_bold
    sheet.cell(start_row, 1).border = border
    headers = ("KPI", "Value", "Unit")
    for col, header in enumerate(headers, start=1):
        cell = sheet.cell(start_row + 1, col, header)
        cell.fill = kpi_fill
        cell.font = white_bold
        cell.border = border
    for row_offset, item in enumerate(statistics_result.kpis, start=2):
        row = start_row + row_offset
        values = (
            _client_kpi_label(item.definition.kpi_id, item.definition.display_name),
            item.value,
            item.definition.unit or "-",
        )
        for col, value in enumerate(values, start=1):
            cell = sheet.cell(row, col, value)
            cell.border = border
            if col == 2:
                cell.number_format = "0.000"


def _write_profile_plots_on_report_sheet(
    sheet: Any,
    plotting_result: ProfilePlottingResult,
    start_row: int,
    start_col: int,
    *,
    channel_columns: Mapping[str, int],
    border: Border,
    label_fill: PatternFill,
    white_bold: Font,
    selected_ids: tuple[str, ...] | None = None,
) -> None:
    channel_columns = dict(channel_columns)
    binding = getattr(sheet.parent, '_report_agro_source', {})
    if 'mass' in binding:
        channel_columns['reporting_agro_mass'] = binding['mass']
    rendered = _ordered_profile_plots(plotting_result.rendered_plots)
    map_ids = {p.plot_id for p in plotting_result.profile.plots if p.report_group == "torque_maps"}
    rendered = [p for p in rendered if p.plot_id not in map_ids]
    if selected_ids is not None:
        rendered = [plot for plot in rendered if plot.plot_id in selected_ids]
    # Keep data-row heights and the KPI panel above intact. The panel columns
    # are already width 13 (91 px in the workbook's Calibri 11 normal font).
    row_height = sheet.sheet_format.defaultRowHeight or 15
    chart_rows = math.ceil(_PROFILE_PLOT_HEIGHT_IN * 72 / row_height)
    row_stride = chart_rows + _PROFILE_PLOT_GAP_ROWS
    for index, plot in enumerate(rendered):
        row = start_row + (index // _PROFILE_PLOT_COLUMNS) * row_stride
        col = start_col + (index % _PROFILE_PLOT_COLUMNS) * (
            _PROFILE_PLOT_SPAN_COLUMNS + _PROFILE_PLOT_GAP_COLUMNS
        )
        title = _client_plot_title(plot.plot_id, plot.title)
        profile_definition = next(item for item in plotting_result.profile.plots if item.plot_id == plot.plot_id)
        definition, _ = _prepare_plot_definition(
            profile_definition, plotting_result.channels_by_semantic_name,
            plotting_result.values_by_semantic_name, plotting_result.sample_count,
        )
        if definition.x_channel_id == DISTANCE_AXIS and DISTANCE_AXIS not in channel_columns:
            # Keep the plotting-only interval distance off the raw/MATH table.
            # The existing hidden-source binding preserves editable native XY charts.
            channel_columns.update(_native_chart_source_columns(
                sheet, [], {plot.plot_id: replace(definition, series=())},
                plotting_result.values_by_semantic_name, _PROFILE_DATA_START_ROW,
            ))
        needed = {definition.x_channel_id, *(series.channel_id for series in definition.series),
                  *(series.x_channel_id for series in definition.series if series.x_channel_id)}
        if not needed.issubset(channel_columns):
            # The user may plot channels without exporting them. Reuse the shared
            # rendered chart rather than introducing broken native references.
            image = XLImage(plot.png_file)
            image.width, image.height = _PROFILE_PLOT_WIDTH_IN * 96, _PROFILE_PLOT_HEIGHT_IN * 96
            sheet.add_image(image, f"{get_column_letter(col)}{row}")
            continue
        definition = _native_plot_definition(definition, plotting_result.channels_by_semantic_name)
        chart = _build_native_scatter_chart(
            definition, report_sheet=sheet, channel_column_by_id=channel_columns,
            data_start_row=_PROFILE_DATA_START_ROW,
            data_end_row=_PROFILE_DATA_START_ROW + plotting_result.sample_count - 1,
            chart_index=index,
        )
        _set_native_chart_title(chart, title)
        chart.width = _PROFILE_PLOT_WIDTH_IN * 2.54
        chart.height = _PROFILE_PLOT_HEIGHT_IN * 2.54
        _apply_profile_chart_layout(chart)
        sheet.add_chart(chart, f"{get_column_letter(col)}{row}")


def _apply_profile_chart_layout(chart: ScatterChart) -> None:
    """Reuse the established Diesel inner plot area and axis-title gutters."""
    from openpyxl.chart.layout import Layout, ManualLayout

    # Four or more bottom legend entries wrap onto a second row in Excel.
    # Reserve that row so the legend cannot cover the distance-axis title.
    height = 0.56 if sum(len(component.series) for component in chart._charts) > 3 else 0.64
    chart.layout = Layout(manualLayout=ManualLayout(
        layoutTarget="inner", xMode="edge", yMode="edge", x=0.13, y=0.14, w=0.74, h=height,
    ))
    for component in chart._charts:
        component.y_axis.title.layout = Layout(manualLayout=ManualLayout(
            xMode="edge", yMode="edge", x=0.96 if component.y_axis.axPos == "r" else 0.01,
            y=0.20, w=0.035, h=0.60,
        ))


def _ordered_profile_plots(rendered_plots: list[Any]) -> list[Any]:
    preferred = [
        "speed_vs_distance",
        "speed_vs_time",
        "road_profile",
        "battery_energy_distance_based",
        "battery_energy_time_based",
        "power_at_wheels_and_edu",
        "battery_soc",
        "battery_power_charge_discharge",
        "energy_released",
        "auxiliaries_energy_consumption",
        "tyres_energy_consumption",
        "agrochemical_discharge_vs_distance",
        "agrochemical_discharge_and_charge_vs_time",
    ]
    by_id = {plot.plot_id: plot for plot in rendered_plots}
    ordered = [by_id[plot_id] for plot_id in preferred if plot_id in by_id]
    ordered.extend(plot for plot in rendered_plots if plot.plot_id not in set(preferred))
    return ordered


def _profile_equation_text(definition: Any, kind: str) -> str:
    """Describe the executed expression, never the historical template formula.

    Semantic IDs are resolved by the adjacent mapping columns. Helper definitions
    below follow math_engine's sample intervals and signed integration exactly.
    """
    expression = definition.expression
    if kind.lower() in {"vsm", "avl"} and definition.fallback_when_raw_missing:
        return (f"Raw {kind.upper()} channel used when available; fallback = "
                f"{expression or 'unavailable'} when raw channel is unavailable.")
    if not expression or not expression.strip():
        raise ExcelReportError(f"Exported MATH channel has no defining expression: {definition.semantic_name}")
    lines = [f"Formula: {definition.semantic_name} = {expression}"]
    names = {node.id for node in ast.walk(ast.parse(expression, mode="eval")) if isinstance(node, ast.Name)}
    constants = [f"{name} = {value}" for name, value in DEFAULT_PROFILE_MATH_CONSTANTS.items() if name in names]
    if constants:
        lines.append("Constants: " + "; ".join(constants))
    helpers = {
        "interval_energy_kwh": "interval_energy_kwh(P, t)[0] = 0; result[i] = (P[i-1]/2 + P[i]/2) * (t[i] - t[i-1]) / 3600, signed, t in seconds. Missing power or non-increasing timestamps are rejected.",
        "sample_energy_kwh": "sample_energy_kwh(P, t)[i] = P[i] * dt[i] / 3600; dt[0] = t[1] - t[0]; dt[i] = t[i] - t[i-1] for i >= 1 (t in seconds).",
        "cumulative_sum": "cumulative_sum(x)[i] = sum(x[j], j = 0..i).",
        "cumulative_trapezoid": "cumulative_trapezoid(x, t)[0] = 0; result[i] = sum((x[j-1]/2 + x[j]/2) * (t[j] - t[j-1]), j = 1..i), signed, with t in seconds.",
    }
    lines.extend(description for name, description in helpers.items() if name in names)
    if definition.dependencies:
        lines.append("Dependencies (Semantic ID): " + ", ".join(definition.dependencies))
    if definition.fallback_when_raw_missing:
        lines.append("raw channel unavailable; deterministic fallback used")
    return "\n".join(lines)


def _write_profile_channel_mapping_sheet(
    sheet: Any,
    *,
    profile: ReportingProfile,
    resolution: ProfileResolutionResult,
    report_metadata: ReportMetadata,
    report_channels: list[ChannelInfo],
    border: Border,
    label_fill: PatternFill,
    white_bold: Font,
) -> None:
    raw_by_name = profile.raw_by_semantic_name()
    math_by_name = profile.math_by_semantic_name()
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
    sheet.cell(1, 1, f"{report_metadata.report_title} - Rename From VSM to Astauto")
    sheet.cell(1, 1).fill = label_fill
    sheet.cell(1, 1).font = white_bold
    headers = [
        "VSM Name",
        "Astauto Name",
        "Channel Type",
        "For Plot",
        "Unit",
        "Semantic ID",
        "Order",
        "Formula / dependencies",
    ]
    for col, header in enumerate(headers, start=1):
        cell = sheet.cell(2, col, header)
        cell.fill = label_fill
        cell.font = Font(bold=True)
        cell.border = border
    for row, channel in enumerate(report_channels, start=3):
        raw_definition = raw_by_name.get(channel.channel_id)
        math_definition = math_by_name.get(channel.channel_id)
        definition = raw_definition or math_definition
        for_plot = "yes" if definition and definition.for_plot else ""
        formula = ""
        if math_definition is not None:
            formula = _profile_equation_text(math_definition, channel.kind)
        elif channel.channel_id in resolution.resolved:
            formula = resolution.resolved[channel.channel_id].unit_interpretation_note
        values = [
            definition.source_name if definition else channel.source_name,
            definition.report_name if definition else channel.display_name,
            channel.kind.upper(),
            for_plot,
            normalize_display_unit(definition.unit) or "-" if definition else normalize_display_unit(channel.unit) or "-",
            channel.channel_id,
            row - 2,
            formula,
        ]
        for col, value in enumerate(values, start=1):
            cell = sheet.cell(row, col, value)
            cell.border = border
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        if formula:
            # Excel does not reliably auto-fit wrapped rows written by openpyxl.
            # Keep main-sheet data rows, column widths and chart anchors untouched.
            line_count = sum(max(1, len(textwrap.wrap(line, width=64))) for line in formula.splitlines())
            sheet.row_dimensions[row].height = min(409, max(30, line_count * 15 + 6))
    sheet.freeze_panes = "A3"
    for col, width in enumerate((42, 32, 14, 10, 12, 36, 8, 72), start=1):
        sheet.column_dimensions[get_column_letter(col)].width = width


def _client_kpi_label(kpi_id: str, display_name: str | None) -> str:
    if kpi_id == "range_85_battery_km":
        return "Range for 85% Battery"
    return display_name or kpi_id.replace("_", " ").title()


def _client_plot_title(plot_id: str, title: str) -> str:
    if plot_id == "agrochemical_discharge_and_charge_vs_time":
        return "Remaining Agrochemical Mass and Battery SOC Vs Time"
    return title


def _write_profile_statistics_sheet(
    sheet: Any,
    statistics_result: ProfileStatisticsResult,
    *,
    report_metadata: ReportMetadata,
    border: Border,
    label_fill: PatternFill,
    kpi_fill: PatternFill,
    white_bold: Font,
) -> Any:
    headers = [
        "Statistic ID",
        "Target",
        "Operation",
        "Display name",
        "Value",
        "Unit",
        "Placement group",
        "Sample count",
        "Used samples",
        "Omitted samples",
    ]
    for col, header in enumerate(headers, start=1):
        cell = sheet.cell(1, col, header)
        cell.fill = label_fill
        cell.font = Font(bold=True)
        cell.border = border
    for row, item in enumerate(statistics_result.statistics, start=2):
        values = [
            item.definition.statistic_id,
            item.target_channel,
            item.definition.operation,
            'Legacy profile inferred mass maximum' if item.definition.statistic_id == 'agrochemical_discharge_max' else item.definition.display_name or item.channel_display_name,
            item.value,
            item.channel_unit or "-",
            item.definition.placement_group or "-",
            item.sample_count,
            item.used_sample_count,
            item.omitted_sample_count,
        ]
        for col, value in enumerate(values, start=1):
            cell = sheet.cell(row, col, value)
            cell.border = border
            if col == 5:
                cell.number_format = "0.000"

    kpi_start = len(statistics_result.statistics) + 4
    kpi_headers = ["KPI ID", "Display name", "Value", "Unit", "Dependencies", "Placement group"]
    for col, header in enumerate(kpi_headers, start=1):
        cell = sheet.cell(kpi_start, col, header)
        cell.fill = kpi_fill
        cell.font = white_bold
        cell.border = border
    for row, item in enumerate(statistics_result.kpis, start=kpi_start + 1):
        values = [
            item.definition.kpi_id,
            item.definition.display_name or item.definition.kpi_id,
            item.value,
            item.definition.unit or "-",
            ", ".join(item.definition.dependencies),
            item.definition.placement_group or "-",
        ]
        for col, value in enumerate(values, start=1):
            cell = sheet.cell(row, col, value)
            cell.border = border
            if col == 3:
                cell.number_format = "0.000"

    extra_start = len(statistics_result.statistics) + len(statistics_result.kpis) + 8
    headers = ['Reporting metric ID', 'Display name', 'Value', 'Unit', 'Status', 'Source / provenance', 'Definition / unavailable reason']
    for col, header in enumerate(headers, 1):
        cell = sheet.cell(extra_start - 1, col, header)
        cell.fill, cell.font = kpi_fill, white_bold
    sheet.merge_cells(start_row=extra_start - 1, start_column=7, end_row=extra_start - 1, end_column=10)
    autonomy_cell = None
    for row, item in enumerate(reporting_metric_rows(statistics_result, report_metadata), extra_start):
        value = item['display'] if item['metric_id'] == 'battery_mass_kg' else item['value'] if item['value'] is not None else 'N/A'
        for col, text in enumerate([item['metric_id'], item['label'], value, item['unit'], item['status'],
                                    item['source'], item['definition'] + '; ' + item['reason']], 1):
            cell = sheet.cell(row, col, text)
            cell.border = border
            cell.alignment = Alignment(wrap_text=True, vertical='top')
        sheet.cell(row, 3).number_format = item.get('number_format', 'General')
        if item['metric_id'] == AUTONOMY_ID:
            autonomy_cell = sheet.cell(row, 3)
            sheet.cell(row, 7).value = 'At generation: ' + ' '.join(
                part for part in (item['definition'], item['reason'], item['warning']) if part)
        sheet.merge_cells(start_row=row, start_column=7, end_row=row, end_column=10)
        sheet.row_dimensions[row].height = 84
    sheet.freeze_panes = "A2"
    for col in range(1, 11):
        sheet.column_dimensions[get_column_letter(col)].width = 22
    return autonomy_cell


def _write_profile_plots_sheet(
    sheet: Any,
    plotting_result: ProfilePlottingResult,
    *,
    border: Border,
    label_fill: PatternFill,
    white_bold: Font,
) -> None:
    headers = ["Plot ID", "Title", "Reference chart", "X channel", "Primary series", "Secondary series", "PNG file"]
    for col, header in enumerate(headers, start=1):
        cell = sheet.cell(1, col, header)
        cell.fill = label_fill
        cell.font = Font(bold=True)
        cell.border = border
    for row, plot in enumerate(plotting_result.rendered_plots, start=2):
        values = [
            plot.plot_id,
            plot.title,
            plot.reference_chart_number or "-",
            plot.x_channel_id,
            ", ".join(plot.primary_series_ids),
            ", ".join(plot.secondary_series_ids),
            plot.png_file,
        ]
        for col, value in enumerate(values, start=1):
            cell = sheet.cell(row, col, value)
            cell.border = border

    image_start_row = len(plotting_result.rendered_plots) + 4
    for index, plot in enumerate(plotting_result.rendered_plots):
        row = image_start_row + (index // 2) * 20
        col = 1 + (index % 2) * 6
        label = sheet.cell(row, col, plot.title)
        label.fill = label_fill
        label.font = white_bold
        label.border = border
        image = XLImage(plot.png_file)
        image.width = 480
        image.height = 288
        sheet.add_image(image, f"{get_column_letter(col)}{row + 1}")

    for col in range(1, 13):
        sheet.column_dimensions[get_column_letter(col)].width = 20


def _write_profile_metadata_sheet(
    sheet: Any,
    *,
    source_path: Path,
    profile_path: Path,
    profile: ReportingProfile,
    report_metadata: ReportMetadata,
    report_type: str,
    dataset: Any,
    resolution: ProfileResolutionResult,
    math_result: ProfileMathResult,
    statistics_result: ProfileStatisticsResult,
    plotting_result: ProfilePlottingResult,
    report_channels: list[ChannelInfo],
    border: Border,
    label_fill: PatternFill,
    white_bold: Font,
) -> None:
    channel_counts = _report_channel_type_counts(report_channels)
    exported_raw_count = channel_counts["VSM"] + channel_counts["AVL"]
    metadata = [
        ("Software version", __version__),
        ("Generated UTC", datetime.now(timezone.utc).isoformat()),
        ("Source file", client_display_filename(source_path)),
        ("Source display filename", client_display_filename(source_path)),
        ("Machine / Vehicle name", report_metadata.machine_name),
        ("Powertrain", report_metadata.powertrain_name),
        ("Report title", report_metadata.report_title),
        ("Output stem", Path(source_report_filename(source_path, ".xlsx")).stem),
        ("Machine detection source", report_metadata.detection_source),
        ("Source SHA-256", dataset.quality.source_sha256),
        ("Source format", dataset.quality.file_type),
        ("Source raw channel count", dataset.quality.raw_channel_count),
        ("Source total channel count", dataset.quality.channel_count),
        ("Source sample count", dataset.quality.sample_count),
        ("Source data start row", dataset.quality.data_start_row),
        ("Source data end row", dataset.quality.data_end_row),
        ("Workbook data start row", _PROFILE_DATA_START_ROW),
        ("Workbook data end row", _PROFILE_DATA_START_ROW + dataset.quality.sample_count - 1),
        ("Profile file", _client_relative_path(profile_path)),
        ("Profile SHA-256", sha256_file(profile_path)),
        ("Profile ID", profile.profile_id),
        ("Profile name", profile.metadata.name),
        ("Profile powertrain", profile.metadata.powertrain or "-"),
        ("Report type", report_type),
        ("Resolved raw profile channels", exported_raw_count),
        ("Exported report channels", len(report_channels)),
        ("Exported VSM raw channels", channel_counts["VSM"]),
        ("Exported AVL raw channels", channel_counts["AVL"]),
        ("Exported MATH channels", channel_counts["MATH"]),
        ("Configured statistics", statistics_result.configured_statistic_count),
        ("Calculated statistics", statistics_result.calculated_statistic_count),
        ("Configured KPIs", statistics_result.configured_kpi_count),
        ("Calculated KPIs", statistics_result.calculated_kpi_count),
        ("Diagnostics", json.dumps(diagnostic_records(statistics_result.diagnostics)) if statistics_result.diagnostics else "-"),
        ("Configured plots", plotting_result.configured_plot_count),
        ("Rendered plots", plotting_result.rendered_plot_count),
        ("Plot series", plotting_result.series_count),
        ("Visible sheets", f"{_profile_sheet_name(profile, report_metadata)}, Rename From VSM to Astauto, Statistics"),
        ("Hidden sheets", "Metadata"),
    ]
    if profile.metadata.powertrain == "diesel":
        reference_file = _profile_template_file(profile, None)
        metadata.extend([
            ("Excel content reference", "reference_files/Diesel Template.xlsx"),
            ("Excel reference SHA-256", sha256_file(reference_file) if reference_file else "not installed"),
            ("Unavailable plots", "; ".join(f"{item.definition.plot_id}: {item.reason}" for item in plotting_result.unavailable_plots) or "none"),
            ("Unavailable optional channels", ", ".join(item.definition.source_name for item in resolution.missing_optional) or "none"),
            ("Unavailable optional statistics", ", ".join(item.definition.statistic_id for item in statistics_result.unavailable_optional_statistics) or "none"),
            ("Unavailable optional KPIs", ", ".join(item.definition.kpi_id for item in statistics_result.unavailable_optional_kpis) or "none"),
        ])
    sheet.cell(1, 1, "Field").fill = label_fill
    sheet.cell(1, 2, "Value").fill = label_fill
    for cell in (sheet.cell(1, 1), sheet.cell(1, 2)):
        cell.font = white_bold
        cell.border = border
    metadata.extend([
        ('Reporting inputs', json.dumps(asdict(report_metadata.reporting_inputs))),
        ('Machine configuration detection', report_metadata.configuration_detection),
        ('Machine specifications', json.dumps(report_metadata.machine_specifications)),
        ('Machine metadata warnings', '; '.join(report_metadata.warnings)),
        ('Battery pack mass', report_metadata.reporting_inputs.battery_display),
        ('Agro reporting diagnostics', json.dumps(statistics_result.reporting_agro.to_dict()) if statistics_result.reporting_agro else 'Unavailable'),
    ])
    if statistics_result.battery_capacity:
        metadata.append(('Battery capacity interpretation', json.dumps(statistics_result.battery_capacity)))
    for row, (key, value) in enumerate(metadata, start=2):
        sheet.cell(row, 1, key).border = border
        sheet.cell(row, 2, value).border = border
    sheet.column_dimensions["A"].width = 32
    sheet.column_dimensions["B"].width = 96


def _write_profile_template_comparison_sheet(
    sheet: Any,
    rows: list[dict[str, str]],
    *,
    border: Border,
    label_fill: PatternFill,
    warning_fill: PatternFill,
    white_bold: Font,
) -> None:
    headers = ["Feature", "Sergio template", "Generated report", "Status", "Comments"]
    for col, header in enumerate(headers, start=1):
        cell = sheet.cell(1, col, header)
        cell.fill = label_fill
        cell.font = white_bold
        cell.border = border
    for row_index, row in enumerate(rows, start=2):
        values = [row["feature"], row["sergio_template"], row["generated_report"], row["status"], row["comments"]]
        for col, value in enumerate(values, start=1):
            cell = sheet.cell(row_index, col, value)
            cell.border = border
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if row["status"] == "INTENTIONAL CORRECTION":
                cell.fill = warning_fill
    for col, width in enumerate((28, 36, 36, 24, 64), start=1):
        sheet.column_dimensions[get_column_letter(col)].width = width


def _profile_template_comparison_rows(
    profile: ReportingProfile,
    dataset: Any,
    report_channels: list[ChannelInfo],
    statistics_result: ProfileStatisticsResult,
    plotting_result: ProfilePlottingResult,
) -> list[dict[str, str]]:
    if profile.metadata.powertrain == "diesel":
        return [
            _comparison_row("Channel selection", "Diesel Template.xlsx selection and existing Diesel baseline", f"{len(report_channels)} available channels", "PASS", "Baseline channels retained; template additions are optional when source signals are absent."),
            _comparison_row("Numerical authority", "Existing Diesel calculations plus documented template additions", f"{statistics_result.calculated_statistic_count} statistics and {statistics_result.calculated_kpi_count} KPIs", "PASS", "Summary values reference canonical workbook cells; baseline signed values and exact SI power conversion retained."),
            _comparison_row("Charts", "10 baseline plots plus 8 Diesel Template.xlsx charts", f"{plotting_result.rendered_plot_count} available plots; {plotting_result.unavailable_plot_count} unavailable", "PASS" if not plotting_result.unavailable_plots else "PARTIAL", "Native editable charts; stale template ranges corrected to actual source sample extents."),
        ]
    channel_counts = _report_channel_type_counts(report_channels)
    return [
        _comparison_row(
            "Channel selection",
            "Selected profile engineering channels",
            f"{len(profile.raw_channels)} raw + {len(profile.math_channels)} MATH channels",
            "PASS",
            "Selection is profile-owned and independent of runtime column IDs.",
        ),
        _comparison_row(
            "Channel order",
            "Electric_05 / Hybrid_06 selection tables with interspersed MATH channels",
            f"{len(report_channels)} semantic report columns in Sergio/template order",
            "PASS",
            "Runtime column IDs remain internal; the visible order follows source/report/type template rows.",
        ),
        _comparison_row(
            "Channel names and units",
            "Sergio visible report labels and units",
            "Report labels and units come from the active YAML profile",
            "PASS",
            "Runtime IDs remain internal provenance only.",
        ),
        _comparison_row(
            "Sample geometry",
            "Electric source cycle length",
            f"{dataset.quality.sample_count} samples from imported data",
            "PASS",
            "Workbook row count is generated dynamically from source data.",
        ),
        _comparison_row(
            "Powertrain split",
            "VSM, AVL, and MATH regions",
            f"{channel_counts['VSM']} VSM, {channel_counts['AVL']} AVL, {channel_counts['MATH']} MATH",
            "PASS",
            "Channel type is color-coded on row 3/4 and documented on Rename From VSM to Astauto.",
        ),
        _comparison_row(
            "RMS calculations",
            "Battery power and heatflow RMS in top region",
            f"{statistics_result.calculated_statistic_count} profile statistics calculated in Python",
            "INTENTIONAL CORRECTION",
            "RMS values use the current Electric sample count, avoiding stale template denominators.",
        ),
        _comparison_row(
            "Statistics and KPIs",
            "Main-sheet bottom statistics and engineering KPI summary",
            f"{statistics_result.calculated_statistic_count} statistics + {statistics_result.calculated_kpi_count} KPIs on main report",
            "PASS",
            "Simple statistics use live Excel formulas and linked summary cells; engineering KPIs retain deterministic values.",
        ),
        _comparison_row(
            "Agrochemical channel",
            "Electric report agrochemical Charge/Discharge plots",
            "Profile semantic agrochemical channels retained",
            "PASS",
            "Inactive Electric values remain valid zero series and plotted accordingly.",
        ),
        _comparison_row(
            "Plots",
            "Sergio reference plot set",
            f"{plotting_result.rendered_plot_count} of {plotting_result.configured_plot_count} profile plots embedded on main sheet",
            "PASS",
            "The workbook contains editable native Excel charts referencing report data.",
        ),
        _comparison_row(
            "Sergio template fidelity",
            "Report sheet plus channel-selection sheet",
            "Production workbook has main report, Rename From VSM to Astauto, and hidden Metadata",
            "PASS",
            "Development-only QA comparison content is omitted from visible client sheets.",
        ),
    ]


def _comparison_row(feature: str, sergio: str, generated: str, status: str, comments: str) -> dict[str, str]:
    return {
        "feature": feature,
        "sergio_template": sergio,
        "generated_report": generated,
        "status": status,
        "comments": comments,
    }


def _profile_manifest(
    result: ProfileExcelReportResult,
    source_path: Path,
    profile_path: Path,
    report_type: str,
) -> dict[str, Any]:
    return {
        "software_version": __version__,
        "report_file": str(result.report_path),
        "report_title": result.report_metadata.report_title,
        "machine_name": result.report_metadata.machine_name,
        "powertrain": result.report_metadata.powertrain_name,
        "safe_output_stem": result.report_path.stem,
        "machine_detection_source": result.report_metadata.detection_source,
        "reporting_inputs": asdict(result.report_metadata.reporting_inputs),
        "configuration_detection": result.report_metadata.configuration_detection,
        "machine_specifications": result.report_metadata.machine_specifications,
        "metadata_warnings": result.report_metadata.warnings,
        "reporting_metrics": reporting_metric_rows(result.statistics_result, result.report_metadata),
        "agro_reporting": result.statistics_result.reporting_agro.to_dict() if result.statistics_result.reporting_agro else None,
        "battery_capacity": result.statistics_result.battery_capacity,
        "source_file": str(source_path),
        "source_sha256": result.dataset.quality.source_sha256,
        "profile_file": str(profile_path),
        "profile_sha256": sha256_file(profile_path),
        "selection": asdict(result.selection) if result.selection is not None else None,
        "source_diagnostics": result.resolution.diagnostics,
        "source_unit_interpretations": [
            {"semantic_name": name, "source_name": item.channel.source_name,
             **asdict(item.unit_interpretation), "values_unchanged": True}
            for name, item in result.resolution.resolved.items() if item.unit_interpretation
        ],
        "unavailable_math": [item.definition.semantic_name for item in result.math_result.unavailable],
        "unavailable_plots": [item.definition.plot_id for item in result.plotting_result.unavailable_plots],
        "profile_id": result.profile.profile_id,
        "profile_name": result.profile.metadata.name,
        "report_type": report_type,
        "source_sample_count": result.sample_count,
        "source_raw_channel_count": result.source_raw_channel_count,
        "exported_report_channel_count": result.report_channel_count,
        "exported_vsm_channel_count": result.vsm_count,
        "exported_avl_channel_count": result.avl_count,
        "exported_math_channel_count": result.math_count,
        "configured_statistic_count": result.statistics_result.configured_statistic_count,
        "calculated_statistic_count": result.statistic_count,
        "configured_kpi_count": result.statistics_result.configured_kpi_count,
        "calculated_kpi_count": result.kpi_count,
        "diagnostics": list(result.statistics_result.diagnostics),
        "diagnostic_records": diagnostic_records(result.statistics_result.diagnostics),
        "configured_plot_count": result.plotting_result.configured_plot_count,
        "rendered_plot_count": result.plot_count,
        "plot_series_count": result.plotting_result.series_count,
        "report_channel_ids": [channel.channel_id for channel in result.report_channels],
        "plot_ids": [plot.plot_id for plot in result.plotting_result.rendered_plots],
        **(result.workbook_structure or {}),
    }


def _profile_summary(result: ProfileExcelReportResult) -> str:
    stats = {item.definition.statistic_id: item for item in result.statistics_result.statistics}
    kpis = {item.definition.kpi_id: item for item in result.statistics_result.kpis}
    lines = [
        "PROFILE-DRIVEN EXCEL REPORT SUMMARY",
        "===================================",
        "Status: PASS",
        f"Profile: {result.profile.profile_id}",
        f"Report title: {result.report_metadata.report_title}",
        f"Source samples: {result.sample_count}",
        f"Source raw channels: {result.source_raw_channel_count}",
        f"Exported report channels: {result.report_channel_count}",
        f"VSM channels: {result.vsm_count}",
        f"AVL channels: {result.avl_count}",
        f"MATH channels: {result.math_count}",
        f"Statistics: {result.statistic_count}",
        f"KPIs: {result.kpi_count}",
        f"Diagnostics: {' | '.join(result.statistics_result.diagnostics) if result.statistics_result.diagnostics else '-'}",
        f"Plots: {result.plot_count}",
        f"Workbook: {result.report_path}",
        "",
        "Numerical regression:",
    ]
    if result.profile.metadata.powertrain == "diesel":
        lines.extend(f"{item['label']}: {item['value']:.12g}" for item in _profile_right_summary_items(result.statistics_result))
        return "\n".join(lines) + "\n"
    for statistic_id in (
        "time_minutes_last",
        "distance_km_last",
        "battery_soc_last",
        "battery_power_rms",
        "battery_heatflow_rms",
        "agrochemical_discharge_max",
    ):
        if statistic_id in stats:
            item = stats[statistic_id]
            lines.append(f"  - {statistic_id}: {item.value:.12g} [{item.channel_unit or '-'}]")
    for kpi_id in ("battery_capacity_used", "battery_energy_consumption_wh_per_km", "range_85_battery_km"):
        if kpi_id in kpis:
            item = kpis[kpi_id]
            lines.append(f"  - {kpi_id}: {item.value:.12g} [{item.definition.unit or '-'}]")
    return "\n".join(lines) + "\n"


def _profile_sheet_name(profile: ReportingProfile, report_metadata: ReportMetadata | None = None) -> str:
    name = report_metadata.report_title if report_metadata is not None else (profile.metadata.name or profile.profile_id)
    if len(name) <= 31 and not any(character in name for character in "[]:*?/\\"):
        return name
    return _sheet_name(name[:31].rstrip(), "profile report sheet")


def _client_relative_path(path: Path) -> str:
    try:
        return str(path.resolve().relative_to(Path.cwd().resolve()))
    except ValueError:
        return client_display_filename(path)


def _profile_raw_type_counts(profile: ReportingProfile) -> dict[str, int]:
    counts = {"VSM": 0, "AVL": 0}
    for channel in profile.raw_channels:
        channel_type = channel.channel_type.upper()
        if channel_type in counts:
            counts[channel_type] += 1
    return counts


def _report_channel_type_counts(report_channels: list[ChannelInfo]) -> dict[str, int]:
    counts = {"VSM": 0, "AVL": 0, "MATH": 0}
    for channel in report_channels:
        channel_type = channel.kind.strip().upper()
        if channel_type in counts:
            counts[channel_type] += 1
        elif channel_type == "RAW":
            counts["VSM"] += 1
        else:
            counts["MATH"] += 1
    return counts


_PROFILE_DATA_START_ROW = 5
_PROFILE_PLOT_COLUMNS = 2
# Seven existing width-13 columns, each 91 px with Calibri 11 at 96 DPI.
# SpreadsheetML: trunc(((256 * width + trunc(128 / 7)) / 256) * 7).
_PROFILE_PLOT_WIDTH_IN = 637 / 96
_PROFILE_PLOT_HEIGHT_IN = 3.75
_PROFILE_PLOT_SPAN_COLUMNS = 7
_PROFILE_PLOT_GAP_COLUMNS = 1
_PROFILE_PLOT_GAP_ROWS = 2


def _write_workbook(
    output_path: Path,
    config: ExcelReportConfig,
    *,
    input_file: Path,
    report_config_file: Path,
    math_config_file: Path | None,
    statistics_config_file: Path,
    plotting_config_file: Path,
    statistics_result: StatisticsResult,
    report_channels: list[ChannelInfo],
    values_by_id: Mapping[str, Any],
    statistics_by_id: Mapping[str, StatisticResult],
    plots_by_id: Mapping[str, Any],
    native_chart_definitions: Mapping[str, Any],
) -> None:
    if config.layout_profile == "sergio_reference":
        _write_sergio_reference_workbook(
            output_path,
            config,
            input_file=input_file,
            report_config_file=report_config_file,
            math_config_file=math_config_file,
            statistics_config_file=statistics_config_file,
            plotting_config_file=plotting_config_file,
            statistics_result=statistics_result,
            report_channels=report_channels,
            values_by_id=values_by_id,
            statistics_by_id=statistics_by_id,
            plots_by_id=plots_by_id,
            native_chart_definitions=native_chart_definitions,
        )
        return

    workbook = Workbook()
    report = workbook.active
    report.title = config.report_sheet
    metadata = workbook.create_sheet(config.metadata_sheet)

    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    raw_fill = PatternFill("solid", fgColor="1F4E78")
    math_fill = PatternFill("solid", fgColor="C65911")
    title_fill = PatternFill("solid", fgColor="17365D")
    rms_fill = PatternFill("solid", fgColor="7030A0")
    kpi_fill = PatternFill("solid", fgColor="548235")
    stat_fill = PatternFill("solid", fgColor="D9EAF7")
    metadata_fill = PatternFill("solid", fgColor="5B9BD5")
    white_bold = Font(color="FFFFFF", bold=True)

    channel_count = len(report_channels)
    last_channel_col = get_column_letter(channel_count)
    report.merge_cells(start_row=1, start_column=1, end_row=1, end_column=min(4, channel_count))
    report.cell(1, 1, config.title)
    report.cell(1, 1).fill = title_fill
    report.cell(1, 1).font = Font(color="FFFFFF", bold=True, size=14)
    report.cell(1, 1).alignment = Alignment(horizontal="left", vertical="center")
    report.merge_cells(start_row=2, start_column=1, end_row=2, end_column=min(4, channel_count))
    report.cell(2, 1, config.subtitle or input_file.name)
    report.cell(2, 1).font = Font(italic=True, color="666666")

    # Top RMS strip starts after the title block and may continue beyond data columns if needed.
    rms_start_col = 5
    for index, statistic_id in enumerate(config.top_rms_statistic_ids):
        item = statistics_by_id[statistic_id]
        col = rms_start_col + index * 2
        report.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + 1)
        report.merge_cells(start_row=2, start_column=col, end_row=2, end_column=col + 1)
        report.cell(1, col, item.display_name)
        report.cell(2, col, item.value)
        for row in (1, 2):
            cell = report.cell(row, col)
            cell.fill = rms_fill
            cell.font = white_bold
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        report.cell(2, col).number_format = "0.000000"

    # Two-row channel header: name, then explicit type + unit so math/raw is not color-only.
    for col_index, channel in enumerate(report_channels, start=1):
        name_cell = report.cell(3, col_index, channel.display_name)
        meta_cell = report.cell(4, col_index, f"{channel.kind.upper()} | {channel.unit or '-'}")
        fill = math_fill if channel.kind == "math" else raw_fill
        for cell in (name_cell, meta_cell):
            cell.fill = fill
            cell.font = white_bold
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    data_start_row = 5
    sample_count = statistics_result.sample_count
    for col_index, channel in enumerate(report_channels, start=1):
        values = values_by_id[channel.channel_id]
        for row_offset, value in enumerate(values, start=0):
            cell = report.cell(data_start_row + row_offset, col_index, float(value))
            cell.number_format = _number_format(channel.unit)

    data_end_row = data_start_row + sample_count - 1
    bottom_start_row = data_end_row + 2
    operations = list(config.bottom_operations)
    operations.extend(op for op in ("max", "min", "last", "first") if op not in operations)
    operation_rows = {op: bottom_start_row + i for i, op in enumerate(operations)}
    bottom_style = {"fill": stat_fill, "font": Font(bold=True), "border": border}
    bottom_results = _write_universal_bottom_statistics(
        report, report_channels, values_by_id, data_start_row, data_end_row,
        operation_rows, style=bottom_style,
    )
    channel_columns = {channel.channel_id: col for col, channel in enumerate(report_channels, 1)}
    for item in statistics_result.statistics:
        if item.operation in FORMULA_OPERATIONS or item.operation not in operation_rows:
            continue
        col = channel_columns.get(item.channel_id)
        if col is not None:
            cell = report.cell(operation_rows[item.operation], col, item.value)
            cell.number_format = _number_format(item.channel_unit)
            for attribute, value in bottom_style.items():
                setattr(cell, attribute, value)

    # KPI strip is placed to the right of the selected data channels, like the reference workbook.
    kpi_start_col = channel_count + 2
    for index, statistic_id in enumerate(config.kpi_statistic_ids):
        item = statistics_by_id[statistic_id]
        col = kpi_start_col + index
        header = report.cell(3, col, item.display_name)
        value = report.cell(4, col, item.value)
        reference = bottom_results.get((item.operation, item.channel_id))
        if reference is not None:
            write_formula(value, "=" + reference, item.value)
        for cell in (header, value):
            cell.fill = kpi_fill
            cell.font = white_bold
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        value.number_format = _number_format(item.channel_unit)
        report.column_dimensions[get_column_letter(col)].width = 20

    plotting_defaults = load_plotting_config(plotting_config_file).defaults
    chart_columns = _native_chart_source_columns(report, report_channels, native_chart_definitions,
                                                 values_by_id, data_start_row)
    # Native charts retain the existing deterministic plot grid.
    chart_start_row = bottom_start_row + len(operations) + 3
    horizontal_span = max(8, math.ceil(channel_count / config.plot_columns))
    vertical_span = 20
    for plot_index, plot_id in enumerate(config.native_chart_ids + config.plot_ids):
        grid_row = plot_index // config.plot_columns
        grid_col = plot_index % config.plot_columns
        anchor_row = chart_start_row + grid_row * vertical_span
        anchor_col = 1 + grid_col * horizontal_span
        chart = _build_native_scatter_chart(
            native_chart_definitions[plot_id], report_sheet=report,
            channel_column_by_id=chart_columns,
            show_legend=plotting_defaults.legend,
            data_start_row=data_start_row, data_end_row=data_end_row,
            chart_index=plot_index + len(config.native_chart_ids) + 1,
        )
        chart.width = config.plot_width_px * 2.54 / 96
        chart.height = config.plot_height_px * 2.54 / 96
        report.add_chart(chart, f"{get_column_letter(anchor_col)}{anchor_row}")

    report.freeze_panes = "B6"
    report.row_dimensions[1].height = 28
    report.row_dimensions[2].height = 24
    report.row_dimensions[3].height = 44
    report.row_dimensions[4].height = 26
    for col_index in range(1, channel_count + 1):
        report.column_dimensions[get_column_letter(col_index)].width = 17

    _write_metadata_sheet(
        metadata,
        input_file=input_file,
        report_config_file=report_config_file,
        config=config,
        math_config_file=math_config_file,
        statistics_config_file=statistics_config_file,
        plotting_config_file=plotting_config_file,
        statistics_result=statistics_result,
        report_channels=report_channels,
        statistics_by_id=statistics_by_id,
        plots_by_id=plots_by_id,
        header_fill=metadata_fill,
        white_bold=white_bold,
        border=border,
    )

    save_report_workbook(workbook, output_path)


def _write_sergio_reference_workbook(
    output_path: Path,
    config: ExcelReportConfig,
    *,
    input_file: Path,
    report_config_file: Path,
    math_config_file: Path | None,
    statistics_config_file: Path,
    plotting_config_file: Path,
    statistics_result: StatisticsResult,
    report_channels: list[ChannelInfo],
    values_by_id: Mapping[str, Any],
    statistics_by_id: Mapping[str, StatisticResult],
    plots_by_id: Mapping[str, Any],
    native_chart_definitions: Mapping[str, Any],
) -> None:
    """Write the compact client-style layout reverse-engineered from Sergio's workbook.

    The visible report intentionally reserves rows 1-2 for RMS, rows 3-4 for
    channel/KPI headers, starts samples on row 5, writes configured per-channel
    summary values immediately after the final sample, and places plot assets
    under the KPI strip. Engineering calculations remain external to Excel.
    """

    workbook = Workbook()
    report = workbook.active
    report.title = config.report_sheet
    metadata = workbook.create_sheet(config.metadata_sheet)

    # Reference-inspired palette: raw channels stay white; calculated channels
    # use the same pale-yellow visual cue found in the client workbook.
    border_side = Side(style="thin", color="A6A6A6")
    border = Border(left=border_side, right=border_side, top=border_side, bottom=border_side)
    raw_fill = PatternFill("solid", fgColor="FFFFFF")
    math_fill = PatternFill("solid", fgColor="FFF2CC")
    rms_fill = PatternFill("solid", fgColor="5B9BD5")
    metadata_fill = PatternFill("solid", fgColor="5B9BD5")
    white_bold = Font(name="Calibri", size=11, color="FFFFFF", bold=True)
    header_font = Font(name="Calibri", size=11, color="000000", bold=False)

    channel_count = len(report_channels)
    channel_column_by_id = {
        channel.channel_id: index for index, channel in enumerate(report_channels, start=1)
    }

    # Rows 1 and 2: RMS labels and values directly above the relevant channel.
    for statistic_id in config.top_rms_statistic_ids:
        item = statistics_by_id[statistic_id]
        col = channel_column_by_id[item.channel_id]
        if statistic_id in config.rms_merges:
            report.merge_cells(config.rms_merges[statistic_id])
            col = report[config.rms_merges[statistic_id].split(":")[0]].column
        label = report.cell(1, col, item.display_name)
        value = report.cell(2, col, item.value)
        for cell in (label, value):
            cell.fill = rms_fill
            cell.font = white_bold
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        value.number_format = _number_format(item.channel_unit)

        # Mirror the client helper-column convention when a squared helper is
        # immediately adjacent to the RMS source channel.
        if col < channel_count:
            helper = report_channels[col]
            if "squared" in helper.channel_id and item.channel_id in helper.dependencies:
                report.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + 1)

    # Rows 3 and 4: selected channel name and unit, with math channels highlighted.
    for col_index, channel in enumerate(report_channels, start=1):
        fill = math_fill if channel.kind == "math" else raw_fill
        name_cell = report.cell(3, col_index, channel.display_name)
        unit_cell = report.cell(4, col_index, channel.unit or "")
        for cell in (name_cell, unit_cell):
            cell.fill = fill
            cell.font = header_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Data begins on row 5, exactly like the reference workbook.
    data_start_row = 5
    sample_count = statistics_result.sample_count
    for col_index, channel in enumerate(report_channels, start=1):
        values = values_by_id[channel.channel_id]
        for row_offset, value in enumerate(values):
            cell = report.cell(data_start_row + row_offset, col_index, float(value))
            cell.number_format = _number_format(channel.unit)

    data_end_row = data_start_row + sample_count - 1

    operation_rows = {op: data_end_row + 1 + i for i, op in enumerate(("max", "min", "last", "first"))}
    bottom_style = {"font": Font(name="Calibri", size=11, bold=False),
                    "border": Border(top=border_side),
                    "alignment": Alignment(horizontal="center", vertical="center")}
    bottom_results = _write_universal_bottom_statistics(
        report, report_channels, values_by_id, data_start_row, data_end_row,
        operation_rows, style=bottom_style,
    )
    bottom_offsets = dict.fromkeys(channel_column_by_id, 4)
    for statistic_id in config.bottom_summary_statistic_ids:
        item = statistics_by_id[statistic_id]
        if item.operation in FORMULA_OPERATIONS or item.channel_id not in channel_column_by_id:
            continue
        col = channel_column_by_id[item.channel_id]
        row = data_end_row + 1 + bottom_offsets[item.channel_id]
        bottom_offsets[item.channel_id] += 1
        cell = report.cell(row, col, item.value)
        cell.number_format = _number_format(item.channel_unit)
        for attribute, value in bottom_style.items():
            setattr(cell, attribute, value)

    # One blank separator column followed by the secondary KPI selection in rows 3-4.
    kpi_start_col = channel_count + config.blank_separator_columns + 1
    for index, statistic_id in enumerate(config.kpi_statistic_ids):
        item = statistics_by_id[statistic_id]
        col = kpi_start_col + index
        header = report.cell(3, col, item.display_name)
        value = report.cell(4, col, item.value)
        reference = bottom_results.get((item.operation, item.channel_id))
        if reference is not None:
            write_formula(value, "=" + reference, item.value)
        for cell in (header, value):
            cell.fill = raw_fill
            cell.font = header_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        value.number_format = _number_format(item.channel_unit)
        report.column_dimensions[get_column_letter(col)].width = max(12, config.channel_width)

    plotting_defaults = load_plotting_config(plotting_config_file).defaults
    chart_columns = _native_chart_source_columns(report, report_channels, native_chart_definitions,
                                                 values_by_id, data_start_row)
    # Native charts retain the existing KPI-panel placement.
    if config.plot_placement == "kpi_panel":
        chart_start_row = 6
        chart_start_col = kpi_start_col
    else:
        max_bottom_depth = max(bottom_offsets.values(), default=0)
        chart_start_row = data_end_row + max_bottom_depth + 3
        chart_start_col = 1

    approx_col_px = 64
    approx_row_px = 20
    horizontal_span = max(8, math.ceil(config.plot_width_px / approx_col_px) + 1)
    vertical_span = max(16, math.ceil(config.plot_height_px / approx_row_px) + 2)
    native_chart_ids = [plot_id for plot_id in config.native_chart_ids if plot_id in native_chart_definitions]
    for plot_index, plot_id in enumerate(native_chart_ids):
        definition = native_chart_definitions[plot_id]
        grid_row = plot_index // config.plot_columns
        grid_col = plot_index % config.plot_columns
        anchor_row = chart_start_row + grid_row * vertical_span
        anchor_col = chart_start_col + grid_col * horizontal_span
        layout = config.chart_layout.get(plot_id)
        anchor = layout["anchor"] if layout else f"{get_column_letter(anchor_col)}{anchor_row}"
        chart = _build_native_scatter_chart(
            definition,
            report_sheet=report,
            channel_column_by_id=chart_columns,
            show_legend=plotting_defaults.legend,
            data_start_row=data_start_row,
            data_end_row=data_end_row,
            chart_index=plot_index + 1,
        )
        chart.width = layout["width"] if layout else config.plot_width_px / 96
        chart.height = layout["height"] if layout else config.plot_height_px / 96
        report.add_chart(chart, anchor)

    for plot_index, plot_id in enumerate(config.plot_ids):
        item = plots_by_id[plot_id]
        grid_row = (plot_index + len(native_chart_ids)) // config.plot_columns
        grid_col = (plot_index + len(native_chart_ids)) % config.plot_columns
        anchor_row = chart_start_row + grid_row * vertical_span
        anchor_col = chart_start_col + grid_col * horizontal_span
        chart = _build_native_scatter_chart(
            native_chart_definitions[plot_id], report_sheet=report,
            channel_column_by_id=chart_columns,
            show_legend=plotting_defaults.legend,
            data_start_row=data_start_row, data_end_row=data_end_row,
            chart_index=plot_index + len(config.native_chart_ids) + 1,
        )
        chart.width = config.plot_width_px * 2.54 / 96
        chart.height = config.plot_height_px * 2.54 / 96
        report.add_chart(chart, f"{get_column_letter(anchor_col)}{anchor_row}")

    # Match the visible mechanics of the supplied workbook.
    report.freeze_panes = "B6"
    report.row_dimensions[2].height = 16
    report.row_dimensions[3].height = config.header_row_height
    report.row_dimensions[4].height = config.unit_row_height
    for col_index in range(1, channel_count + 1):
        report.column_dimensions[get_column_letter(col_index)].width = max(13, config.channel_width)
    for gap in range(channel_count + 1, kpi_start_col):
        report.column_dimensions[get_column_letter(gap)].width = 2.5

    # Give the plot/KPI panel stable widths so embedded images do not crowd the data area.
    if config.plot_ids or config.native_chart_ids:
        panel_end = 118 if config.native_chart_ids else chart_start_col + config.plot_columns * horizontal_span
        for col_index in range(chart_start_col, panel_end + 1):
            report.column_dimensions[get_column_letter(col_index)].width = 13

    _write_metadata_sheet(
        metadata,
        input_file=input_file,
        report_config_file=report_config_file,
        config=config,
        math_config_file=math_config_file,
        statistics_config_file=statistics_config_file,
        plotting_config_file=plotting_config_file,
        statistics_result=statistics_result,
        report_channels=report_channels,
        statistics_by_id=statistics_by_id,
        plots_by_id=plots_by_id,
        header_fill=metadata_fill,
        white_bold=white_bold,
        border=border,
    )

    save_report_workbook(workbook, output_path)


def _native_plot_definition(definition: Any, channels: Mapping[str, ChannelInfo]) -> Any:
    """Use the same resolved labels and units as the matplotlib plot."""
    primary = tuple(item.channel_id for item in definition.series if item.axis == "primary")
    secondary = tuple(item.channel_id for item in definition.series if item.axis == "secondary")
    return replace(
        definition,
        x_label=definition.x_label or _axis_label(channels[definition.x_channel_id]),
        primary_y_label=definition.primary_y_label or _automatic_y_label(primary, channels, fallback="Value"),
        secondary_y_label=definition.secondary_y_label or _automatic_y_label(secondary, channels, fallback="Value"),
        series=tuple(replace(item, label=item.label or channels[item.channel_id].display_name)
                     for item in definition.series),
    )


def _native_chart_source_columns(
    report: Any,
    report_channels: list[ChannelInfo],
    definitions: Mapping[str, Any],
    values_by_id: Mapping[str, Any],
    data_start_row: int,
) -> dict[str, int | tuple[Any, int]]:
    """Reference exported channels directly; retain plot-only channels on a hidden sheet."""
    columns: dict[str, int | tuple[Any, int]] = {
        channel.channel_id: index for index, channel in enumerate(report_channels, 1)
    }
    needed = dict.fromkeys(channel_id for definition in definitions.values()
                           for channel_id in (definition.x_channel_id, *(item.channel_id for item in definition.series),
                                              *(item.x_channel_id for item in definition.series if item.x_channel_id)))
    missing = [channel_id for channel_id in needed if channel_id not in columns]
    if missing:
        data_sheet = report.parent.create_sheet("Chart Data")
        data_sheet.sheet_state = "hidden"
        for col, channel_id in enumerate(missing, 1):
            if channel_id not in values_by_id:
                raise ExcelReportError(f"Native chart source channel unavailable: {channel_id}")
            data_sheet.cell(1, col, channel_id)
            for row, value in enumerate(values_by_id[channel_id], data_start_row):
                data_sheet.cell(row, col, float(value))
            columns[channel_id] = (data_sheet, col)
    return columns


def _build_native_scatter_chart(
    definition: Any,
    *,
    report_sheet: Any,
    channel_column_by_id: Mapping[str, int | tuple[Any, int]],
    data_start_row: int,
    data_end_row: int,
    chart_index: int,
    show_legend: bool = True,
) -> ScatterChart:
    base_axis_id = 100000 + chart_index * 10
    chart = _make_scatter_shell(
        definition.title,
        x_title=definition.x_label or definition.x_channel_id,
        y_title=definition.primary_y_label or "Value",
        x_axis_id=base_axis_id + 1,
        y_axis_id=base_axis_id + 2,
        y_position="l",
    )
    if definition.render_mode == "scatter":
        chart.scatterStyle = "marker"
    if any(isinstance(location, tuple) for location in channel_column_by_id.values()):
        chart.visible_cells_only = False

    def channel_reference(channel_id: str) -> Reference:
        location = channel_column_by_id[channel_id]
        source_sheet, column = location if isinstance(location, tuple) else (report_sheet, location)
        return Reference(source_sheet, min_col=column, min_row=data_start_row, max_row=data_end_row)

    x_values = channel_reference(definition.x_channel_id)
    # Read the exact referenced cells only to choose display precision.
    # Never round or replace workbook values or chart reference ranges.
    def axis_values(channel_ids: list[str]) -> np.ndarray:
        values = []
        for channel_id in channel_ids:
            location = channel_column_by_id[channel_id]
            sheet, column = location if isinstance(location, tuple) else (report_sheet, location)
            cached = getattr(sheet.parent, "_report_formula_values", {}).get(sheet.title, {})
            for row in range(data_start_row, data_end_row + 1):
                cell = sheet.cell(row, column)
                # Formula data cells retain the validated Python value for chart
                # scaling; their native chart references still target live cells.
                values.append(cached[cell.coordinate] if cell.data_type == "f" else cell.value)
        return np.asarray(values, dtype=np.float64)

    x_data = axis_values(list(dict.fromkeys(item.x_channel_id or definition.x_channel_id for item in definition.series)))
    _apply_native_axis_format(chart.x_axis, x_data, definition.x_label or "")
    secondary_chart = _make_scatter_shell(
        definition.title,
        x_title="",
        y_title=definition.secondary_y_label or "Value",
        x_axis_id=base_axis_id + 3,
        y_axis_id=base_axis_id + 4,
        y_position="r",
    )
    has_secondary = False
    for series_index, item in enumerate(definition.series):
        y_values = channel_reference(item.channel_id)
        series = Series(y_values, channel_reference(item.x_channel_id) if item.x_channel_id else x_values,
                        title=item.label or item.channel_id)
        _style_native_series(series, series_index)
        if definition.render_mode == "scatter":
            from .plot_colours import series_colour
            series.graphicalProperties.line.solidFill = None
            series.graphicalProperties.line.noFill = True
            series.marker.symbol = "circle"
            series.marker.size = 4
            series.marker.graphicalProperties.solidFill = series_colour(series_index)
            series.marker.graphicalProperties.line.noFill = True
        if item.axis == "secondary":
            has_secondary = True
            secondary_chart.series.append(series)
        else:
            chart.series.append(series)
    _apply_native_axis_format(
        chart.y_axis, axis_values([item.channel_id for item in definition.series if item.axis == "primary"]),
        definition.primary_y_label or "",
    )
    if has_secondary:
        _apply_native_axis_format(secondary_chart.x_axis, x_data, definition.x_label or "")
        _apply_native_axis_format(
            secondary_chart.y_axis,
            axis_values([item.channel_id for item in definition.series if item.axis == "secondary"]),
            definition.secondary_y_label or "",
        )
        secondary_chart.y_axis.crosses = "max"
        secondary_chart.y_axis.majorGridlines = None
        secondary_chart.x_axis.majorGridlines = None
        secondary_chart.x_axis.delete = True
        chart += secondary_chart
    if not show_legend or len(definition.series) < 2:
        chart.legend = None
    return chart


def _make_scatter_shell(
    title: str,
    *,
    x_title: str,
    y_title: str,
    x_axis_id: int,
    y_axis_id: int,
    y_position: str,
) -> ScatterChart:
    chart = ScatterChart()
    _set_native_chart_title(chart, title)
    chart.style = 13
    chart.scatterStyle = "line"
    chart.graphical_properties = GraphicalProperties(solidFill="FFFFFF", ln=LineProperties(noFill=True))
    chart.plot_area.spPr = GraphicalProperties(solidFill="FFFFFF", ln=LineProperties(noFill=True))
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.x_axis.axId = x_axis_id
    chart.y_axis.axId = y_axis_id
    chart.x_axis.crossAx = y_axis_id
    chart.y_axis.crossAx = x_axis_id
    chart.x_axis.axPos = "b"
    chart.y_axis.axPos = y_position
    # Keep numeric labels beside the outside axes, including signed data ranges.
    chart.x_axis.crosses = "min"
    chart.y_axis.crosses = "min"
    for axis in (chart.x_axis, chart.y_axis):
        axis.delete = False
        axis.tickLblPos = "nextTo"
        axis.majorTickMark = "out"
        axis.minorTickMark = "none"
    chart.x_axis.title = x_title
    chart.y_axis.title = y_title
    chart.x_axis.txPr = _chart_text(10)
    chart.y_axis.txPr = _chart_text(10)
    chart.x_axis.title.txPr = _chart_text(11)
    chart.y_axis.title.txPr = _chart_text(11)
    chart.legend.txPr = _chart_text(9)
    chart.x_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(
        ln=LineProperties(solidFill="DCE3E8", w=6350),
    ))
    chart.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(
        ln=LineProperties(solidFill="DCE3E8", w=6350),
    ))
    return chart


def _engineering_axis_scale(values: np.ndarray, label: str) -> tuple[float, float, float, str] | None:
    """Fit finite data with outward-rounded engineering limits and about six ticks."""
    finite = values[np.isfinite(values)]
    if not finite.size:
        return None  # Leave Excel autoscaling for an empty optional axis.
    low, high = float(finite.min()), float(finite.max())
    unit = label.rsplit("[", 1)[-1].rstrip("]").strip().casefold() if "[" in label else ""
    # Include nearby zero for speed/time/distance, without flattening energy or SOC.
    if unit in {"kph", "km/h", "m/s", "rpm", "km", "min", "s"} and 0 < low <= high * 0.05:
        low = 0.0
    if low == high:
        padding = abs(low) * 0.05 if low else 1.0
        low, high = low - padding, high + padding
    desired_step = (high - low) / 5
    if not math.isfinite(desired_step) or desired_step <= 0:
        return None  # Excel autoscaling is safer outside floating-point display bounds.
    magnitude = 10 ** math.floor(math.log10(desired_step))
    candidates = []
    for multiplier in (1, 2, 2.5, 5, 10):
        step = multiplier * magnitude
        lower = min(low, math.floor(low / step) * step)
        upper = max(high, math.ceil(high / step) * step)
        tick_count = round((upper - lower) / step) + 1
        candidates.append((abs(tick_count - 6), abs(step - desired_step), lower, upper, step))
    _, _, lower, upper, step = min(candidates)

    # Resolved units and the chosen interval determine display precision.
    decimals = 0 if unit in {"n", "nm", "rpm"} else 1
    step_decimals = max(0, -math.floor(math.log10(step)))
    if step_decimals <= 3 and not math.isclose(step * 10 ** step_decimals, round(step * 10 ** step_decimals), abs_tol=1e-8):
        step_decimals += 1
    decimals = max(decimals, step_decimals)
    if decimals > 3 or max(abs(lower), abs(upper)) >= 1e6:
        number_format = "0.0E+00"
    else:
        number_format = "0" + ("." + "0" * decimals if decimals else "")
    return lower, upper, step, number_format


def _apply_native_axis_format(axis: Any, values: np.ndarray, label: str) -> None:
    scale = _engineering_axis_scale(values, label)
    if scale is None:
        return
    lower, upper, step, number_format = scale
    # Initial engineering view; Excel's Format Axis can reset these to Automatic.
    axis.scaling.min = lower
    axis.scaling.max = upper
    axis.majorUnit = step
    axis.numFmt = number_format
    axis.numFmt.sourceLinked = False


def _chart_text(size: int, color: str = "333333", bold: bool = False) -> RichText:
    return RichText(p=[Paragraph(pPr=ParagraphProperties(
        defRPr=CharacterProperties(sz=size * 100, solidFill=color, b=bold)),
        endParaRPr=CharacterProperties(sz=size * 100, solidFill=color, b=bold))])


def _set_native_chart_title(chart: ScatterChart, title: str) -> None:
    chart.title = title
    chart.title.txPr = _chart_text(14, "1F4E78", True)
    chart.title.overlay = False
    for paragraph in chart.title.tx.rich.p:
        for run in paragraph.r:
            run.rPr = CharacterProperties(sz=1400, solidFill="1F4E78", b=True)


def _style_native_series(series: Any, index: int) -> None:
    from .plot_colours import series_colour

    series.graphicalProperties.line.width = 31750
    series.graphicalProperties.line.solidFill = series_colour(index)
    series.graphicalProperties.line.dashStyle = "solid"
    series.marker.symbol = "none"
    series.smooth = False


def _write_metadata_sheet(
    sheet: Any,
    *,
    input_file: Path,
    report_config_file: Path,
    config: ExcelReportConfig,
    math_config_file: Path | None,
    statistics_config_file: Path,
    plotting_config_file: Path,
    statistics_result: StatisticsResult,
    report_channels: list[ChannelInfo],
    statistics_by_id: Mapping[str, StatisticResult],
    plots_by_id: Mapping[str, Any],
    header_fill: PatternFill,
    white_bold: Font,
    border: Border,
) -> None:
    sheet.freeze_panes = "A2"
    sheet.append(["VSM REPORT METADATA", "Value"])
    source_hash = statistics_result.dataset.quality.source_sha256
    metadata_rows = [
        ("Source file", client_display_filename(input_file)),
        ("Source SHA-256", source_hash),
        ("Samples", statistics_result.sample_count),
        ("Time channel", statistics_result.dataset.quality.time_channel_id or ""),
        ("Time start", statistics_result.dataset.quality.time_start),
        ("Time end", statistics_result.dataset.quality.time_end),
        ("Nominal time step", statistics_result.dataset.quality.nominal_time_step),
        ("Report configuration", Path(report_config_file).name),
        ("Math configuration", Path(math_config_file).name if math_config_file else ""),
        ("Statistics configuration", Path(statistics_config_file).name),
        ("Plotting configuration", Path(plotting_config_file).name),
    ]
    for row in metadata_rows:
        sheet.append(list(row))

    row = sheet.max_row + 2
    sheet.cell(row, 1, "REPORT CHANNELS")
    headers = ["Order", "channel_id", "display_name", "unit", "kind", "provenance", "dependencies"]
    for col, value in enumerate(headers, start=1):
        sheet.cell(row + 1, col, value)
    for index, channel in enumerate(report_channels, start=1):
        values = [
            index,
            channel.channel_id,
            channel.display_name,
            channel.unit or "",
            channel.kind,
            channel.provenance.replace(input_file.name, client_display_filename(input_file)),
            ";".join(channel.dependencies),
        ]
        for col, value in enumerate(values, start=1):
            sheet.cell(row + 1 + index, col, value)

    row = sheet.max_row + 2
    sheet.cell(row, 1, "STATISTICS")
    stat_headers = ["statistic_id", "channel_id", "operation", "placement_group", "value", "unit", "display_name"]
    for col, value in enumerate(stat_headers, start=1):
        sheet.cell(row + 1, col, value)
    for index, item in enumerate(statistics_by_id.values(), start=1):
        values = [item.statistic_id, item.channel_id, item.operation, item.placement_group, item.value, item.channel_unit or "", item.display_name]
        for col, value in enumerate(values, start=1):
            sheet.cell(row + 1 + index, col, value)

    row = sheet.max_row + 2
    sheet.cell(row, 1, "PLOTS")
    plot_headers = ["plot_id", "title", "x_channel_id", "primary_series", "secondary_series", "output_file"]
    for col, value in enumerate(plot_headers, start=1):
        sheet.cell(row + 1, col, value)
    for index, item in enumerate(plots_by_id.values(), start=1):
        values = [
            item.plot_id,
            item.title,
            item.x_channel_id,
            ";".join(item.primary_series_ids),
            ";".join(item.secondary_series_ids),
            Path(item.output_file).name,
        ]
        for col, value in enumerate(values, start=1):
            sheet.cell(row + 1 + index, col, value)

    # Style section labels and table headers.
    for row_index in range(1, sheet.max_row + 1):
        first = sheet.cell(row_index, 1).value
        if first in {"VSM REPORT METADATA", "REPORT CHANNELS", "STATISTICS", "PLOTS"}:
            for col in range(1, 8):
                cell = sheet.cell(row_index, col)
                cell.fill = header_fill
                cell.font = white_bold
                cell.border = border
        if first in {"Order", "statistic_id", "plot_id"}:
            for col in range(1, 8):
                cell = sheet.cell(row_index, col)
                cell.fill = header_fill
                cell.font = white_bold
                cell.border = border

    for col, width in {"A": 28, "B": 42, "C": 30, "D": 18, "E": 18, "F": 45, "G": 45}.items():
        sheet.column_dimensions[col].width = width
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def _manifest(
    result: ExcelReportResult,
    statistics_config_file: str | Path,
    plotting_config_file: str | Path,
    math_config_file: str | Path | None,
) -> dict[str, Any]:
    payload = {
        "configuration_version": result.config.version,
        "software_version": __version__,
        "source_file": str(result.statistics_result.dataset.source_path),
        "source_sha256": result.statistics_result.dataset.quality.source_sha256,
        "report_configuration_file": str(result.config_path),
        "report_configuration_sha256": sha256_file(result.config_path),
        "statistics_configuration_file": str(Path(statistics_config_file).expanduser().resolve()),
        "statistics_configuration_sha256": sha256_file(Path(statistics_config_file).expanduser().resolve()),
        "plotting_configuration_file": str(Path(plotting_config_file).expanduser().resolve()),
        "plotting_configuration_sha256": sha256_file(Path(plotting_config_file).expanduser().resolve()),
        "sample_count": result.sample_count,
        "report_channel_count": result.channel_count,
        "statistic_count": result.statistic_count,
        "configured_plot_count": result.configured_plot_count,
        "plot_count": result.configured_plot_count,
        "plot_series_count": result.plotting_result.series_count,
        "native_excel_chart_count": result.native_excel_chart_count,
        "embedded_plot_image_count": result.embedded_plot_image_count,
        "report_channel_ids": [channel.channel_id for channel in result.report_channels],
        "top_rms_statistic_ids": list(result.config.top_rms_statistic_ids),
        "kpi_statistic_ids": list(result.config.kpi_statistic_ids),
        "bottom_operations": list(result.config.bottom_operations),
        "bottom_summary_statistic_ids": list(result.config.bottom_summary_statistic_ids),
        "layout_profile": result.config.layout_profile,
        "plot_placement": result.config.plot_placement,
        "plot_ids": list(result.config.plot_ids),
        "report_file": str(result.report_path),
    }
    if math_config_file is not None:
        path = Path(math_config_file).expanduser().resolve()
        payload["math_configuration_file"] = str(path)
        payload["math_configuration_sha256"] = sha256_file(path)
    else:
        payload["math_configuration_file"] = None
        payload["math_configuration_sha256"] = None
    return payload


def _summary(result: ExcelReportResult) -> str:
    lines = [
        "VSM EXCEL REPORT SUMMARY",
        "========================",
        f"Status: PASS",
        f"Source: {result.statistics_result.dataset.source_path}",
        f"Samples: {result.sample_count}",
        f"Report channels: {result.channel_count}",
        f"Statistics available: {result.statistic_count}",
        f"Native Excel charts embedded: {result.native_excel_chart_count}",
        f"Plot images embedded: {result.embedded_plot_image_count}",
        f"Configured plots rendered: {result.configured_plot_count}",
        f"Plot series rendered: {result.plotting_result.series_count}",
        f"Layout profile: {result.config.layout_profile}",
        f"Plot placement: {result.config.plot_placement}",
        f"Workbook: {result.report_path}",
        "",
        "Top RMS:",
    ]
    stats_by_id = {item.statistic_id: item for item in result.statistics_result.statistics}
    for statistic_id in result.config.top_rms_statistic_ids:
        item = stats_by_id[statistic_id]
        lines.append(f"  - {item.display_name}: {item.value:.12g} [{item.channel_unit or '-'}]")
    lines.append("")
    lines.append("KPI strip:")
    for statistic_id in result.config.kpi_statistic_ids:
        item = stats_by_id[statistic_id]
        lines.append(f"  - {item.display_name}: {item.value:.12g} [{item.channel_unit or '-'}]")
    return "\n".join(lines) + "\n"


def _number_format(unit: str | None) -> str:
    if unit is None:
        return "0.000000"
    normalized = unit.strip().lower()
    if normalized in {"%", "percent"}:
        return "0.0000"
    if normalized in {"s", "min", "m", "km", "kph", "rpm", "nm", "kw", "kwh", "kg"}:
        return "0.000000"
    return "0.000000"


def _load_channel_metadata(raw: object, channel_ids: tuple[str, ...]) -> dict[str, dict[str, str]]:
    if raw is None:
        return {}
    if not isinstance(raw, dict):
        raise ConfigurationError("channel_metadata must be a YAML mapping")
    allowed = {"display_name", "unit", "kind"}
    metadata: dict[str, dict[str, str]] = {}
    for channel_id, item in raw.items():
        if not isinstance(channel_id, str) or not channel_id.strip():
            raise ConfigurationError("channel_metadata keys must be non-empty channel IDs")
        if channel_id not in channel_ids:
            raise ConfigurationError(f"channel_metadata contains channel not listed in channels: {channel_id}")
        if not isinstance(item, dict):
            raise ConfigurationError(f"channel_metadata.{channel_id} must be a YAML mapping")
        _reject_unknown_keys(item, allowed, f"channel_metadata.{channel_id}")
        override: dict[str, str] = {}
        for key in allowed:
            value = item.get(key)
            if value is None:
                continue
            override[key] = _nonempty_string(value, f"channel_metadata.{channel_id}.{key}")
        if "kind" in override and override["kind"] not in {"raw", "math"}:
            raise ConfigurationError(f"channel_metadata.{channel_id}.kind must be raw or math")
        metadata[channel_id] = override
    return metadata


def _load_chart_layout(raw: object) -> dict[str, dict[str, Any]]:
    if raw is None:
        return {}
    if not isinstance(raw, dict):
        raise ConfigurationError("plots.chart_layout must be a YAML mapping")
    layouts: dict[str, dict[str, Any]] = {}
    for plot_id, item in raw.items():
        if not isinstance(plot_id, str) or not plot_id.strip():
            raise ConfigurationError("plots.chart_layout keys must be non-empty plot IDs")
        if not isinstance(item, dict):
            raise ConfigurationError(f"plots.chart_layout.{plot_id} must be a YAML mapping")
        _reject_unknown_keys(item, {"anchor", "width", "height"}, f"plots.chart_layout.{plot_id}")
        layouts[plot_id] = {
            "anchor": _nonempty_string(item.get("anchor"), f"plots.chart_layout.{plot_id}.anchor").upper(),
            "width": _positive_number(item.get("width", 15.0), f"plots.chart_layout.{plot_id}.width", minimum=6.0, maximum=30.0),
            "height": _positive_number(item.get("height", 7.5), f"plots.chart_layout.{plot_id}.height", minimum=4.0, maximum=16.0),
        }
    return layouts


def _load_string_mapping(raw: object, context: str) -> dict[str, str]:
    if raw is None:
        return {}
    if not isinstance(raw, dict):
        raise ConfigurationError(f"{context} must be a YAML mapping")
    return {
        _nonempty_string(key, f"{context} key"): _nonempty_string(value, f"{context}.{key}")
        for key, value in raw.items()
    }


def _apply_channel_metadata(channel: ChannelInfo, metadata: Mapping[str, str] | None) -> ChannelInfo:
    if not metadata:
        return channel
    return replace(
        channel,
        display_name=metadata.get("display_name", channel.display_name),
        unit=metadata.get("unit", channel.unit or None),
        kind=metadata.get("kind", channel.kind),
    )


def _plain_xlsx_filename(value: object, context: str) -> str:
    _nonempty_string(value, context)
    filename = str(value)
    path = Path(filename)
    if path.name != filename or path.suffix.lower() != ".xlsx":
        raise ConfigurationError(f"{context} must be a plain .xlsx filename without directories")
    return filename


def _sheet_name(value: object, context: str) -> str:
    name = _nonempty_string(value, context)
    if len(name) > 31 or any(character in name for character in "[]:*?/\\"):
        raise ConfigurationError(f"{context} is not a valid Excel sheet name")
    return name


def _string_list(value: object, context: str) -> tuple[str, ...]:
    if not isinstance(value, list):
        raise ConfigurationError(f"{context} must be a YAML list")
    items = tuple(_nonempty_string(item, f"{context}[]") for item in value)
    duplicates = _duplicates(items)
    if duplicates:
        raise ConfigurationError(f"{context} contains duplicates: " + ", ".join(duplicates))
    return items


def _nonempty_string(value: object, context: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise ConfigurationError(f"{context} must be a non-empty string")
    return value.strip()


def _optional_string(value: object, context: str) -> str | None:
    if value is None:
        return None
    return _nonempty_string(value, context)


def _choice(value: object, context: str, allowed: set[str]) -> str:
    choice = _nonempty_string(value, context)
    if choice not in allowed:
        raise ConfigurationError(f"{context} must be one of: " + ", ".join(sorted(allowed)))
    return choice


def _positive_int(value: object, context: str, minimum: int = 1, maximum: int | None = None) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value < minimum:
        raise ConfigurationError(f"{context} must be an integer >= {minimum}")
    if maximum is not None and value > maximum:
        raise ConfigurationError(f"{context} must be <= {maximum}")
    return value


def _positive_number(value: object, context: str, minimum: float = 0.0, maximum: float | None = None) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ConfigurationError(f"{context} must be a positive finite number")
    result = float(value)
    if not math.isfinite(result) or result < minimum:
        raise ConfigurationError(f"{context} must be >= {minimum}")
    if maximum is not None and result > maximum:
        raise ConfigurationError(f"{context} must be <= {maximum}")
    return result


def _reject_unknown_keys(mapping: Mapping[str, object], allowed: set[str], context: str) -> None:
    unknown = sorted(set(mapping) - allowed)
    if unknown:
        raise ConfigurationError(f"Unknown key(s) in {context}: " + ", ".join(unknown))


def _duplicates(values: tuple[str, ...]) -> list[str]:
    seen: set[str] = set()
    duplicates: set[str] = set()
    for value in values:
        if value in seen:
            duplicates.add(value)
        seen.add(value)
    return sorted(duplicates)

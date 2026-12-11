# VSM Engineering Data Post-Processing

Professional deterministic Python tool for VSM simulation/test post-processing and engineering reporting.

## Current release 1.5.5 (2026-12-11)

The current delivery is `VSM_Engineering_PostProcessing_v1.5.5_2026-12-11_Sergio_Ready.zip`.
This release can report a signed working rate after a small stationary change in force-derived payload at departure, when subsequent travel confirms the working direction. Excel recalculates the result on edits. The report identifies the uncertainty in the stationary change.
Install into a fresh short local folder such as `C:\VSM_PostProcessing\`, outside
OneDrive. Preserve personal data before replacing an old installation; see the
[client guide](docs/CLIENT_QUICK_START.md). Diesel ordinary temporal charts use
zero-based Distance [km]; explicit “Vs Time”/“Time Based” charts use original
Time [s]. Torque maps retain RPM, with a 0.25-inch Diesel PowerPoint card gutter.
Electric and Hybrid reports display AUTONOMY in a KPI card on slides 3 and 8. The cycle scope and 85% initial SOC basis appear above the cards.
Electric and Hybrid add user-provided peak/continuous motor inputs, continuous
assessment and Motor Duty Summary, a native four-curve Motor Torque and Power
Excel chart with live shaft-power formulas, and a matching PowerPoint slide with
editable brand/model fields. Requested energy KPI labels say CONSUMPTION, and
plot containers use the approved small corners and subtle shadow. Missing motor
inputs produce an omission diagnostic; no synthetic ratings are substituted.
Motor torque maps can now be uploaded directly as `.xlsx` workbooks in the
existing Electric/Hybrid motor configuration section, without clipboard use.
See the [motor Excel import guide](docs/MOTOR_TORQUE_EXCEL_IMPORT.md) for the
required columns, blank template and validation rules.
Real Electric 03 acceptance is complete; latest motor-reporting acceptance with
real Hybrid inputs remains pending. See [client release notes](docs/FINAL_RELEASE_NOTES.md).

Electric, Hybrid and
Diesel reports include measured torque-versus-RPM maps: two editable XY charts
on the freely scrolling Torque Maps worksheet and a dedicated Astauto slide
before Summary. Shared RR power statistics, editable local map tables and traceable battery
references include the final corrections. Genuine data-quality warnings remain
visible; unvalidated Energy/SOC heuristics and provenance stay on demand. See [torque maps](docs/TORQUE_MAPS.md).

The validated workflow is:

```text
VSM CSV/XLSX
    ->
Inspection
    ->
Profile channel mapping
    ->
Math channels
    ->
Statistics and KPIs
    ->
Plots
    ->
Excel report
    ->
Optional PowerPoint report
```

The production client workflow supports Diesel, Hybrid and Electric. After upload,
the UI defaults to Sergio's 15 October 2026 definitions in
`config/report_profiles/sergio_2026_10/`, aligned with Diesel `_04` and
Electric/Hybrid `_08`. The original profiles remain explicitly available as
legacy reporting. Powertrain selection and source channels determine compatibility;
machine names remain editable report metadata.

For wheel-torque source selection, numerical evidence and the real Hybrid input
limitation, see the [2 November torque investigation](docs/VSM_TORQUE_REGRESSION_2026_11_02.txt).
Current RR wheel/EDU power maxima share the Excel statistics pipeline with
PowerPoint; explicit legacy reporting warns about its driveshaft sources.

Electric and Hybrid report configuration includes an optional **Battery pack mass (kg)**
field. Enter a finite positive mass to display it as the seventh card on Battery &
Electrical Energy System. Blank input displays N/A; no mass is inferred from the
machine filename. Manual input is recorded as user-provided in report metadata.
The Payload Loading/Unloading Rate card shows the signed mass change over the first
1,000 m of the first working segment. Shorter segments use their actual distance.
Connecting roads and abrupt emptying or refill events are excluded. Excel shows the
same rate in kg/m and kg/km. A mass-derived L/m rate requires a documented density.

Revised reports add measured gearbox torque and high-voltage auxiliaries,
soil-resistance power/energy plots, configurable Diesel coolant temperature and
live Excel integration/statistic formulas. Energy uses observed-time trapezoidal
integration. Missing optional measurements disable their dependent sections;
measured zeros remain zeros. Channels, statistics, charts, analysis intervals and
existing PowerPoint plot slots are selectable. See the
[implementation and validation report](docs/SERGIO_2026_10_15_IMPLEMENTATION.md)
for exact conventions, tests and unresolved upstream measurements.

The current build includes live formulas
for all applicable configured Excel KPIs. The existing Diesel thermal slide shows
independent oil/water plots and four MIN/MAX cards; its compact Excel header is
24 pt. Diesel and Electric use updated real VSM CSVs for release validation.
The available Caiman SP Hybrid reference also passes report-generation checks;
its negative inferred chemical contents correctly prevent a full-cycle rate.
A newer client Hybrid export beyond that reference is not claimed as tested.
See [client release notes](docs/FINAL_RELEASE_NOTES.md) for the validation scope
and operating instructions.

The 16 October plot update adds four separate soil-resistance plots versus time
to current Electric and Hybrid Excel and PowerPoint reports, reusing existing
power and cumulative-energy calculations. Existing combined charts remain.
The soil pages remain before the torque maps and final summary. Complete current
reports contain 17 Electric and 16 Hybrid PowerPoint slides with complete motor
reference inputs (16/15 when the motor-characteristics slide is omitted), and
11 Diesel slides when the optional sections are available.
The two soil pages also include six engineering KPI cards each, using the Wheel
Steering Angles card style and existing signed power/energy/distance conventions.
The soil cards reuse existing Excel calculations and layouts.

The final 17 October refinements display the exact input basename on every
profile cover, add a tyre power/energy detail page before Electric's soil
pages, and exclude Engine Load Torque from Diesel reports while retaining
measured Engine Torque and throttle. Following Sergio's clarification, tyre
consumption and the detail page now reuse rolling-resistance power and energy,
which already include bulldozing and compaction. The four redundant additive
channels are removed; separate soil diagnostics remain. See the
[18 October correction audit](docs/TYRE_ROLLING_CORRECTION_2026_10_18.txt).

A local Streamlit UI exposes the workflow without requiring Python or YAML editing.

## Client start (recommended)

On Windows, first double-click:

```text
SETUP_VSM_TOOL.bat
```

Setup detects a validated Python 3.11.x runtime, offers to install the supported
official CPython 3.11.9 runtime if one is missing, creates the package-local
`.venv`, installs runtime dependencies, and runs the health check.

After setup reports success, double-click:

```text
START_VSM_TOOL.bat
```

The launcher:

1. uses the package-local `.venv`;
2. runs the client-readiness health check;
3. opens the UI in the default browser.

See `docs/CLIENT_QUICK_START.md` for the client workflow.

## Developer setup

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\scripts\setup_windows.ps1
.\.venv\Scripts\Activate.ps1
```

Run the health check:

```powershell
.\scripts\run_doctor.ps1
```

Launch the UI:

```powershell
.\scripts\run_ui.ps1
```

Run the configured pipeline:

```powershell
.\scripts\run_end_to_end.ps1
```

## Traceability and diagnostics

Each complete pipeline run writes:

```text
pipeline_manifest.json
pipeline_summary.txt
pipeline.log
```

The manifest records source/config hashes, software version, Python/runtime details, timestamps, per-stage durations, stage outputs/metrics/status, and final report paths.

A failed run retains completed-stage outputs and diagnostic metadata. Unexpected Python/runtime exceptions are also captured in the pipeline diagnostics before the error is returned to the user.

## Safe output handling

When `clean_before_run: true`, the pipeline removes only known generated VSM artifacts such as `01_inspection`, `02_channel_selection`, etc. It does not delete the whole output directory, so unrelated/user-created files at the output root are preserved.

## Repository structure

```text
vsm-post-processing/
  .streamlit/
  config/
  docs/
  reference_files/
  outputs/
  scripts/
  src/vsm_postprocessing/
  tests/
  SETUP_VSM_TOOL.bat
  START_VSM_TOOL.bat
  CHANGELOG.md
  pyproject.toml
  README.md
```

## Individual engineering commands

```powershell
.\scripts\run_source_inspection.ps1
.\scripts\run_channel_selection.ps1
.\scripts\run_math_channels.ps1
.\scripts\run_statistics.ps1
.\scripts\run_plotting.ps1
.\scripts\run_excel_report.ps1
.\scripts\run_powerpoint_report.ps1
```

## Regression tests

```powershell
pytest
```

The acceptance tests use reference files when they are present in `reference_files/`. Client/reference data are intentionally excluded from release ZIPs and Git.

Build the deterministic client release package with:

```powershell
.\scripts\build_release.ps1
```

This creates a clean client ZIP plus a SHA-256 checksum in `dist/`. The ZIP contains its own `RELEASE_MANIFEST.json` with per-file hashes. To record the exact packages installed on a validated machine, run `scripts/snapshot_environment.ps1`.

## Engineering safeguards

- stable semantic profile mappings instead of ambiguous display-name matching;
- explicit RAW/MATH provenance;
- deterministic formulas/statistics;
- strict dependency and numeric validation;
- no hidden smoothing/resampling in plots;
- reporting layers do not replace engineering calculations;
- source/config hashes and run manifests retained for traceability;
- client-readable stage diagnostics and run log;
- safe output cleanup that preserves unrelated files;
- AI is not part of engineering calculation or selection logic.

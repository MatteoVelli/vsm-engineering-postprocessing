# Client Quick Start

## First-Time Setup

1. Extract the complete v1.5.5 ZIP into `C:\VSM_PostProcessing\` or another short writable local folder outside OneDrive; do not run it inside the ZIP. Desktop and Documents may be synced.
2. Open the extracted folder.
3. Double-click `SETUP_VSM_TOOL.bat`.
4. Follow the on-screen instructions.
5. When setup reports SUCCESS, double-click `START_VSM_TOOL.bat`.

Setup automatically checks Python, offers to install the supported official CPython 3.11.9 runtime if a validated Python 3.11.x runtime is missing, creates the package-local `.venv`, installs Streamlit and all required libraries, and validates the installation. No manual `pip`, `python -m venv`, Streamlit, PowerShell, YAML editing or PATH configuration is required for normal use.

The first setup requires internet access if Python or Python packages are not already available locally.

## Replacing an Existing Installation

The new ZIP is a complete replacement, not a patch. Close the old browser and
launcher, and back up simulation files, reports and personal configurations.
Rename the old installation as a backup, or remove it only after preserving your
data. Extract the new ZIP into a fresh local folder; keep SETUP/START beside `Tool`.
Do not copy an old `.venv`, `.python`, `setup_cache` or old application files into
the new installation. Review custom configuration changes separately rather than
overwriting the supplied defaults. Run SETUP, then START. Setup does not delete
your previous installation or personal files; no files from it are required.

## Normal Use

1. Double-click `START_VSM_TOOL.bat`.
2. Select **Engineering Report**.
3. Upload the source VSM `.xlsx` or `.csv` results file.
4. Review the automatically detected **Diesel**, **Hybrid** or **Electric** profile and machine information; change the selection only if needed.
5. Click **STEP 3 - Validate**. Resolve any missing required channels or invalid data before continuing; the UI lists the affected channels and blocks report generation.
6. For Electric or Hybrid, enter **Battery pack mass (kg)** if known. Leave it blank to show N/A. Enter a finite positive value; no mass is inferred automatically.
7. For motor capability reporting, open **Motor Performance Curves (Optional)**, enable the shared curve, and upload the motor's `.xlsx` torque map. Download the blank template if needed. Review the imported curves and enter the applicable final-drive ratio and efficiency. No clipboard operation is required. These are user reference inputs, not inferred ratings. Leave unknown inputs blank.
8. Click **STEP 4 - Generate Engineering Report**.
9. Download the Excel report and, when needed, the PowerPoint report from **STEP 5 - Access Output**. The profile workflow generates both reports; using the PowerPoint is optional.

The launcher opens the local Streamlit interface in your browser. If the browser does not open automatically, use `http://localhost:8501`. Keep the launcher running while using the application; close it when finished.

## Workflows

For Electric/Hybrid motor maps, open **Motor Performance Curves (Optional)**,
enable the shared curve, and select **Upload Motor Torque Map (.xlsx)**.
Use the downloadable blank template with `Motor RPM`, `Peak Torque` and
`Cont Torque` headers in row 1 (rpm and Nm). Supply at least two complete rows.
Review the import confirmation, table and curves; correct any validation errors
in the workbook and upload again. Enter the known final-drive ratio and
efficiency for peak/wheel overlays. No clipboard operation is required.
See the [motor Excel import guide](MOTOR_TORQUE_EXCEL_IMPORT.md) for details.

**Engineering Report** generates the client Excel report and optional PowerPoint directly from the uploaded source data and selected reporting profile.

**Custom Analysis** analyzes the uploaded file exactly as supplied and keeps the manual channel/math/statistics/plot/report controls for engineering investigation.

## Where Runs Are Stored

UI runs are isolated under:

```text
outputs/ui_runs/<timestamp>/
```

Profile reports are saved inside the run's `profile_excel_report/` and `profile_powerpoint_report/` folders. You can also save copies anywhere using the browser download buttons. Custom Analysis pipeline runs include their manifests, summaries and logs.

## Equations in Excel

Select a mathematical data cell to inspect its live Excel formula when one is available. Every mathematical column also has an equation note on its main-sheet heading; hover over the heading or show its note in Excel. The mapping worksheet retains the full equation inventory.

The current October profiles use live formulas for supported arithmetic,
observed-interval signed trapezoidal energy, cumulative channels and statistics.
Every applicable configured KPI Value cell contains a genuine formula with
Python-validated cached results. Select a Value cell on the Statistics sheet to
inspect its equation. The hidden Formula Support sheet documents engineering
parameters and formula dependencies. Where necessary, hidden columns in the
existing Metadata sheet retain additional source data; unhide them to audit it.
Missing optional measurements disable dependent KPIs rather than appearing as zero.

Legacy profiles keep their original engineering conventions. Some visible legacy
MATH columns retain Python values; KPI dependencies use live helper calculations
where necessary. Regenerate the report after source changes to refresh all retained
values, charts and PowerPoint consistently. PowerPoint uses deterministic Python
results; editing Excel does not update an already generated presentation.

## October Reporting Update

Diesel reports include agrochemical mass, auxiliary power, wheel torque/power,
20 native Excel charts when their sources are available, a 24 pt first row and
five configured KPI formulas. The existing thermal slide shows separate oil and
water plots with four MIN/MAX cards, preserving ten slides for complete data.

Electric/Hybrid profiles use measured gearbox-output torque, signed wheel power,
bulldozing/compaction power and energy, and optional road height. The exact HV
auxiliary source `User_defined_Data_High_Voltage_Auxiliary_signal1_0` is interpreted
as kW only under its documented channel-specific unit declaration. Other unit
validation remains strict. Complete Electric inputs produce 25 Excel charts,
12 KPI formulas and 15 PowerPoint slides, including auxiliary energy on slide 7.

Current Electric and Hybrid reports automatically add four separate time-based
plots: Total Bulldozing Resistance Power, Tyre Bulldozing Resistance Energy
Accumulated, Total Compaction Resistance Power and Tyre Compaction Resistance
Energy Accumulated. Power is in kW, accumulated energy in kWh and time in seconds.
PowerPoint pages 12 and 13 show the two mechanisms before the final summary.
Each page now includes six Wheel Steering-style KPI cards: MAX POWER, MEAN
POWER, RMS POWER, TOTAL ENERGY, ENERGY PER KM and DISTANCE. Mean is time-weighted;
RMS uses the existing sample RMS. Energy is the accumulated channel's final minus
initial value, divided by the existing distance KPI for energy per kilometre.
Unavailable measurements show N/A; zero distance never produces a ratio.
The existing combined soil charts and all other plots remain available. Missing
or invalid wheel resistance measurements disable only their dependent plots;
PowerPoint identifies unavailable plot data. Explicit legacy profiles are unchanged.

The 2026-12-11 ZIP is named
`VSM_Engineering_PostProcessing_v1.5.5_2026-12-11_Sergio_Ready.zip` and contains
the shorter folder `VSM_Sergio_v1.5.5` to avoid Windows path-length problems.
Use a short local extraction location, such as `C:\VSM_PostProcessing\`, outside OneDrive.
Keep the two root launchers beside `Tool`. With the complete real Electric 03
reference inputs, this release generates 30 native Excel charts and 17 slides:
Motor Torque & Power Characteristics on slide 15 and operating maps on slide 16.
Edit the blank MOTOR BRAND and MOTOR TYPE / MODEL text boxes in PowerPoint as
needed. Regenerate PowerPoint after changing source data or motor curves.
Latest motor-reporting validation with real Hybrid inputs remains pending;
synthetic Hybrid integration checks are not real-data acceptance.

Release checks use Diesel `_07`, Electric UoL `_04` and the available Caiman SP Hybrid reference. Caiman's negative inferred chemical contents are correctly flagged; a newer Hybrid export beyond this reference is not claimed as tested.

## Battery and Agrochemical Reporting

Electric and Hybrid have an optional **Battery pack mass (kg)** field. Enter the
pack mass for the current report if known. The seventh card on Battery & Electrical
Energy System displays that value in kg; blank input displays N/A. The value is
recorded as user-provided. Diesel does not request a battery pack mass.

**Payload Loading/Unloading Rate** uses the first 1,000 m of the first continuous
moving segment in which the mapped payload loads or unloads. The tool interpolates
the endpoint mass when 1,000 m falls between samples. If the segment ends earlier,
it divides by the actual distance. Positive means loading and negative means
unloading. The Excel definition records the chosen start and end distances.

For mass inferred from hitch force, the working-rate check can accept a brief
reversal during travel. It must remain within 2 kg and resume the prior trend
within 2 seconds. Closely spaced reversals are assessed together. After a
confirmed recovery, another 2 seconds and further working progress can establish
a separate event. The net working change must exceed the opposing mass change
in each such group. Excel records the observed displacement and recovery time
alongside the working distance. A larger, longer or unresolved reversal still requires review.
These provisional limits govern direction classification only. Vehicle capacity and loading or unloading rate are separate quantities. Rates use the original VSM mass samples without a ±2 kg adjustment. If recovery cannot be confirmed or a limit is exceeded, the working rate can show N/A. Calibration against independently observed transfers is still pending.
Full-route mass increase and decrease totals include every original increment.

At departure, a small change in inferred mass can occur while Track Distance
holds steady. The tool can report the subsequent moving rate if the change is
within 2 kg, takes at most 2 s, and reverses past the starting mass during travel
within a further 2 s of the turning point. Both legs must progress continuously,
and the first working window must resolve more mass than the stationary change.
After recovery, the inferred mass must continue in the working direction during
travel. A later transfer at standstill cannot supply this evidence.
The Statistics definition records the change at export. Its physical cause
requires evidence from the simulation load schedule.

Maximum Payload is calculated dynamically from the configured source: a direct
simulation mass channel, or inferred mass from rear-hitch force using -Fz/9.81.
Force-derived results are explicitly qualified as inferred; a channel name or
trace does not establish physical validation. Observed mass is not a measured
load or a manufacturer's nominal tank capacity. Missing or unsuitable sources
remain N/A with a reason. Source mapping is automatic from the reporting profile;
there is no Agro Mass Source selection control or dedicated worksheet.

The six payload rows in Excel show the maximum observed mass, the working rate in
kg/m and kg/km, mass increases and decreases per metre of the entire route, and the
working volume rate in L/m. The directional route averages can differ from the
working rate. Directly configured volume counters or volumetric flows retain their
own throughput calculation. Without a documented material density, mass-derived
L/m is unavailable.

Machine-specific PowerPoint specifications carry their
provenance, and unavailable specifications remain Not specified rather than
borrowing values from another machine. Confirm any TBC filename-derived values.

Caiman's available reference has negative
inferred contents, so its mass-based Loading/Unloading Rate shows N/A. Energy/SOC ratio variation is retained as technical information, not a validated
physical failure criterion. Battery provenance is available in collapsed Diagnostics,
Excel Metadata and PowerPoint notes. Genuine data-quality warnings remain visible.
Regenerate reports after changing source data or report inputs. Generated Excel
and PowerPoint filenames use the uploaded file's stem; machine-name overrides
change report content without renaming the source-based outputs.

Approved channel-specific kW interpretation and the source-scoped Cornwall tank
confirmation are recorded as informational provenance. Unknown machine identity
is optional when calculation inputs are valid. Missing essential inputs, invalid
units, conflicting configurations and numerical quality problems remain visible.

## Torque-Speed Operating Maps

Current Electric, Hybrid and Diesel reports include two measured torque/RPM maps.
Excel uses two native XY scatter charts and eight complete local source tables on Torque Maps;
this worksheet has no frozen or split panes and scrolls freely in both directions.
Enter manufacturer RPM/torque values in unused cells and use Select Data > Add/Edit
to add an XY series. No dedicated Motor Curves sheet or Python change is needed.
PowerPoint places the matching Astauto slide immediately before Summary.
Its subtitle is exactly: "VSM simulation operating points showing the relationship between rotational speed and torque."
Missing optional measurements show an explicit unavailable notice. These are
simulation operating points, without inferred capability curves or conversions.

## Supported Runtime

Application version is 1.5.5. Use Python >=3.11,<3.12; automatic bootstrap
targets official CPython 3.11.9. The tested Streamlit version is 1.49.1 (declared
range >=1.49.1,<1.50). Setup installs NumPy >=1.26,<3, openpyxl >=3.1,<4,
PyYAML >=6,<7, matplotlib >=3.9,<4 and python-pptx >=1,<2.
MATLAB and Microsoft Office are not required for report generation.

## Setup Problems

If Windows blocks the downloaded archive, right-click the ZIP, select **Properties**, use **Unblock** if offered, and extract again. Follow your organisation's application policy; do not disable security software. Run setup from a writable folder and keep the package files together.

First-time setup needs access to the official Python download and Python package servers. If dependency installation fails, inspect `logs/setup.log`, check internet/proxy permissions, and rerun setup. If downloads are blocked by company policy, ask for an approved Python 3.11 installation or an offline dependency installation. See `docs/TROUBLESHOOTING.md` for details.

## Health Check

From PowerShell:

```powershell
.\.venv\Scripts\python.exe -m vsm_postprocessing.doctor_cli --project-root .
```

`PASS` means there are no blocking installation/configuration problems. `WARN` items are informational/non-blocking. `FAIL` must be corrected before production use.

# Changelog

## 1.5.5 - 2026-12-11 - Payload direction at departure

- Recover the signed working payload rate when a small stationary change in force-derived mass reverses during departure and further moving mass change confirms the direction. A later transfer at standstill cannot establish moving work.
- Keep live Excel values, status and explanations consistent when mass or density changes. PowerPoint identifies the force inference on the slide carrying the rate. The first-working-kilometre calculation, signed convention and raw observations are preserved.

## 1.5.4 - 2026-12-04 - Payload working direction

- Restore the signed Payload Loading/Unloading Rate when inferred hitch-force mass briefly reverses and the recorded samples confirm recovery. The first working kilometre and full-route net calculations retain the original samples.
- Measure each reversal from its starting mass. Apply the provisional 2 kg and 2 s limits with separate numerical roundoff margins. Group closely spaced reversals to detect cumulative or sustained changes.
- Recalculate the working direction, rate and rejection reason in eligible Excel reports after source edits. Regression comparisons preserved statistics and derived channels across Electric, Hybrid and Diesel.

## 1.5.3 - 2026-12-01 - Payload working rate

- Calculate signed loading and unloading rates over the first 1,000 working metres, or the actual distance of a shorter segment. Exclude connecting roads and abrupt emptying or refill events.
- Show consistent rates in Excel and PowerPoint, with positive values for loading and negative values for unloading. Include full-route directional averages in Excel and the selected distance in report diagnostics.
- Use Payload Mass in Excel and Payload & Battery Behaviour on slide 8. Retain the original metrics under their existing technical IDs.

## 1.5.2 - 2026-11-23 - Autonomy KPI cards

- Display AUTONOMY in a native card on slides 3 and 8 of Electric and Hybrid PowerPoint reports. Keep the cycle scope, 85% SOC basis and any engineering warning above the cards.
- Preserve existing KPIs, charts, Excel formulas and the validated autonomy calculation.

## 1.5.1 - 2026-11-23 - Battery Autonomy

- Add the 85% SOC autonomy estimate to Electric and Hybrid Excel reports and PowerPoint slides 3 and 8. Preserve the Househam equation and its 0.7 divisor.
- Flag sensitive Hybrid net depletion. Report unavailable estimates with the input reason and qualify loading/unloading coverage.
- Recalculate Excel status with the value. Count inline KPI placements in PowerPoint manifests and summaries.
- Accept streamed XLSX inputs that omit optional worksheet dimensions, including when an explicit final data row is supplied.

## 1.5.0 - 20 November 2026 - Tank charge and discharge

- Report signed mass and volume rates. Use the supplied material density in kg/L for mass-to-volume conversion.
- Apply the same discontinuity screens to net and per-metre tank rates. Refresh the Excel direction label on recalculation and identify directly measured volume or flow as unsigned throughput.
- Restrict the automatic force-source confirmation to the verified Cornwall input. Harvester-specific validation awaits a representative export.
- Deliver the Windows Python 3.11 client package as `VSM_Engineering_PostProcessing_v1.5.0_20.11.26.zip`.

## 1.4.1 - 18 November 2026 - Sergio motor Excel import

- Add direct `.xlsx` motor torque-map upload for Electric and Hybrid, with worksheet selection, strict validation, paired RPM sorting, previews and a blank template. Clipboard use is no longer required; manual entry remains available.
- Preserve existing curve calculations, operating limits, KPIs, Excel formulas and PowerPoint reporting. No production motor ratings or drivetrain defaults are supplied.
- Deliver the established Sergio layout as `VSM_Engineering_PostProcessing_v1.4.1_Sergio_Ready_18.11.26.zip`, with verified rollback of the previous official package.

## 1.4.1 - 15 November 2026 - Sergio replacement release

- Use zero-based cumulative Distance [km] for ordinary Diesel traces; explicit “Vs Time” and “Time Based” charts use actual Time [s]. Preserve torque-map RPM sources and all engineering values.
- Separate the Diesel PowerPoint torque-map cards by 0.25 inches while retaining their imagery, styling and outer margins.
- Document fresh installation outside OneDrive and safe replacement of an old installation using the existing Python 3.11 SETUP/START workflow.
- Package the validated working tree with file hashes as `VSM_Engineering_PostProcessing_v1.4.1_Sergio_Ready.zip`; no commit or push is part of this release.

## 1.4.1 - 4 November 2026 - Sergio requested final release

- Add current-run peak and continuous motor reference inputs, continuous-limit assessment and Motor Duty Summary, without substituting manufacturer data.
- Add the native four-curve Motor Torque and Power Excel chart with live shaft-power formulas and a matching PowerPoint characteristics slide; retain operating maps.
- Add CONSUMPTION to the requested energy KPI labels while preserving values.
- Apply the approved small-radius white plot cards and explicit subtle shadow through the shared Electric/Hybrid generator; preserve KPI styling and picture placement.
- Preserve Python 3.11, the validated dependencies and Windows SETUP/START workflow. Package: VSM_Engineering_PostProcessing_v1.4.1_Sergio_Requested_Final.zip.
- Real Electric 03 acceptance is complete. Latest motor-reporting acceptance with real Hybrid inputs remains pending; synthetic tests are identified separately.

## 1.4.1 - 2 November 2026 - Final torque, battery and diagnostic corrections

- Share current-profile RR wheel/EDU maximum power between Excel and PowerPoint; retain the exact measured KERS gearbox-output mappings and explicit legacy-source notice.
- Retain eight editable local Torque Maps datasets, two native XY charts, FL/FR/RL/RR Wheel legends and automatic axes; restore live Excel chart dependency updates without a Motor Curves sheet.
- Apply the traceable 350 kWh confirmation only to the exact confirmed Electric 03 source; retain deterministic inference for other compatible inputs.
- Keep unvalidated Energy/SOC heuristics and normal assumptions in on-demand diagnostics; preserve genuine quality warnings and unavailable results.
- Preserve the approved reporting layouts and Windows Python 3.11 bootstrap. Package: Astauto_VSM_v1.4.1_02112026.zip.

## 1.4.0 - 29 October 2026 - Torque-speed operating maps

- Add measured torque-versus-RPM maps to current Electric, Hybrid and Diesel profiles, with explicit component and shaft-location labels and independent signed sample pairs.
- Add two native editable XY charts and their source tables on an unfrozen Torque Maps worksheet, with free horizontal and vertical scrolling.
- Add an Astauto Torque–Speed Operating Maps slide before Summary. Its subtitle is exactly: "VSM simulation operating points showing the relationship between rotational speed and torque."
- Preserve existing engineering calculations, KPIs, report templates, legacy profiles and the Windows Python 3.11 setup/start workflow. Missing optional measurements remain explicitly unavailable.
- Client package: Astauto_VSM_v1.4.0_29102026.zip, replacing the previous official distribution after validation.

## 1.3.1 - 28 October 2026 - Diagnostic cleanup

- Classify the approved channel-specific kW interpretation as informational provenance, preserving raw values and invalid-unit validation.
- Record Sergio's 27 October confirmation for explicitly configured Astauto tank-load sources; retain the existing -Fz/9.81 conversion and all numerical quality checks, including the Caiman sign warning.
- Keep unknown machine identity as traceable optional metadata when valid calculation inputs are available; preserve missing-input and configuration-conflict diagnostics.
- Preserve engineering calculations, Excel/PowerPoint templates, report structures and Python 3.11 requirements. Package: Astauto_VSM_v1.3.1_28102026.zip.

## 16 October 2026 - Soil PowerPoint KPI cards

- Added six engineering KPI cards to each soil-resistance slide using the Wheel Steering Angles renderer, retaining all plots and other slides.
- Reused signed maximum, time-weighted mean, sample RMS, net accumulated energy and the canonical distance KPI; missing inputs and zero-distance ratios remain explicitly unavailable.
- Preserved Excel layouts/calculations, existing runtime requirements and the prior validated client package alongside the rebuilt dated delivery.

## 16 October 2026 - Separate soil-resistance plots

- Added four configured time-based bulldozing/compaction power and cumulative-energy plots to current Electric/Hybrid Excel reports, retaining every existing plot and calculation.
- Added two configured Astauto plot-pair PowerPoint pages before the summary, with explicit notices for unavailable dependencies. Legacy and Diesel layouts are unchanged.
- Prepared the date-named portable delivery `Astauto_VSM_October_16102026` using the existing Windows setup/start structure.

## 1.3.0 - Dynamic Vehicle Reporting

### October 2026 client update (application version unchanged)

- Current Diesel/Electric/Hybrid profiles include measured torque and auxiliary
  sources, signed interval energy, soil resistance and optional road height.
- All applicable configured Excel KPI values use auditable formulas with cached
  Python results and documented helper/parameter cells.
- Diesel has a compact 24 pt first row and separate oil/water temperature plots
  with four thermal KPI cards on its existing ten-slide PowerPoint.
- Unique Streamlit channel IDs and strict duplicate validation preserve selection
  reliability; unavailable optional sources remain explicitly unavailable.
- Diesel/Electric updated real-data release checks and Hybrid reference/controlled
  checks accompany the client package. Updated real Hybrid acceptance remains
  pending and is not a release gate.

- Separated Electric/Hybrid analysis profiles from resolved machine identity.
- Added deterministic machine-name detection with UI override and dynamic Excel/PPT filenames.
- Added Road Profile plotting with optional Road Height support.
- Improved Excel plot-section readability and enlarged generated profile charts.
- Fixed Hybrid PowerPoint KPI card layout for four-card slides.

## 1.2.10 - Sergio PowerPoint Fidelity

- Upgraded the duty-cycle PowerPoint configuration from 4 compact slides to a 10-slide engineering feasibility-study deck.
- Added configurable cover, overview, KPI-grid, full-chart, plot-pair and conclusion slide layouts.
- Routed PowerPoint charts through the validated professional Matplotlib PNG outputs.
- Added professional document properties, footer versioning and `current/total` slide numbering.
- Added client-safe visible text handling with no local path display on generated slides.
- Added PowerPoint manifest metadata for slide titles, displayed KPI count, plot files, image placements, appendix count and document properties.
- Added Sergio PowerPoint reference-difference documentation and structural PPTX regression checks.

## 1.2.9 - Professional Matplotlib Engineering Plotting

- Added a config-driven engineering plotting style layer for publication-quality Matplotlib figures.
- Added high-resolution PNG output under `png/` plus optional SVG output under `svg/`.
- Added true Matplotlib secondary-axis rendering with combined legends and human-readable labels.
- Added engineering tick formatting, zero-line behavior and consistent typography/grid styling.
- Added optional duty-cycle phase-boundary overlays from row-level provenance.
- Added plotting metadata for dimensions, DPI, axes, SVG paths and phase-aware plot counts.
- Preserved the native Excel chart renderer as the Excel-only interactive chart path.
- Added focused plotting tests for style loading, output dimensions, SVG generation, labels, phase mode and figure cleanup.

## 1.2.5 - Full Duty-Cycle Pipeline Integration

- Added optional `duty_cycle:` stage to the standard end-to-end pipeline configuration.
- Added pipeline-safe 70-channel duty-cycle CSV export that preserves stable source channel IDs and units.
- Routed the complete 17,418-sample mission through the existing channel-selection, math, statistics, plotting, Excel and PowerPoint engines.
- Added row-level duty-cycle provenance, external-profile provenance and mission summary outputs to normal pipeline runs.
- Added raw-source vs processing-input traceability and duty-cycle config/workbook hashes to the pipeline manifest.
- Added dedicated full-mission Excel/PowerPoint presentation configs with correct full-duty-cycle wording.
- Added reuse of already-calculated statistics and plots during Excel generation to avoid expensive duplicate full-mission processing.
- Added full 8-stage 17,418-sample regression acceptance coverage while preserving the original 7-stage source-cycle pipeline.
- No AI functionality added; full Sergio 70-channel/report-layout fidelity remains Milestone 13C.

## 1.2.4 - Duty-Cycle External Profile Provider

- Added a modular `PhaseProfileProvider` contract separate from the duty-cycle composer.
- Added SHA-256-validated workbook phase-profile provider with explicit per-phase row mappings.
- Added strict positional-channel alignment mode for the fixed Sergio 70-column reference layout; positional alignment requires the exact configured workbook hash.
- Added row-level external-provider provenance and phase-level `PhaseProfileProvenance`.
- Added complete `compose_duty_cycle(...)` materialisation for all 12 phases / 17,418 samples when the missing four profiles are explicitly provided.
- Added complete duty-cycle CSV export with generation/provider provenance columns.
- Added CLI support for `--profile-config`, `--profile-workbook` and `--materialize-full`.
- Added Sergio reference-provider config for P05/P06/P08/P10 without embedding client workbooks in the repository.
- Preserved canonical deterministic differences instead of copying known spreadsheet boundary artefacts.
- Added per-channel full-mission reference-difference inventory and provider-phase inventory.
- No AI functionality added; the Streamlit/end-to-end report pipeline is not yet switched to the composed full mission.

## 1.2.3 - Duty-Cycle Supported Numerical Prefix

- Added deterministic numerical materialisation for P01-P04 using source-backed field phases and synthetic loading/opportunity charging.
- Added source-phase mission offsets, cumulative-channel continuity and deterministic derived-channel recomputation.
- Proved generator-active P05/P08/P10 and road P06 cannot be recreated by a simple generator overlay on the supplied field trace.
- Preserved a hard stop before unresolved P05 rather than filling missing phases with guessed values.

## 1.2.2 - Duty-Cycle Composer Foundation

- Added modular `duty_cycle/` models, configuration loader and composition-plan foundation.
- Reconstructed the exact 17,418-row structural phase/timestamp/report-row provenance plan from YAML.
- Added source-workbook compatibility validation and deterministic provenance export.

## 1.2.1 - Sergio Fidelity Preparation Patch

- Formalized reference precedence: Sergio Excel for full-mission numerics, raw VSM for supplied source profile, PowerPoint for scenario/presentation intent.
- Added Milestone 13A.1 conflict register, formal KPI registry, time convention, revised phase inventory and v2 duty-cycle specification.
- Added explicit 5–80% SOC final-cycle range-extender override alongside the normal 40–80% drive controller.
- Separated 100.0 kWh mission nominal battery scaling from the 100.77 kWh physical pack reference.
- Corrected the default source-report top RMS pair to Battery Power RMS + Battery Heatflow RMS.
- Added battery heatflow helper/statistics to the default source report.
- Renamed the source-only PowerPoint duty-cycle slide to `Source 74 ha Field Cycle`.
- Sanitized client-visible upload filenames/config paths while retaining internal SHA-256 traceability.
- Classified Sergio's `Fuel Energy = 80 * 12` and dependent engine-efficiency KPI as reference compatibility only.
- No duty-cycle composer or AI functionality has been added.

## Milestone 13A baseline - Sergio Reference Fidelity & Duty-Cycle Reverse Engineering

- Added a complete reverse-engineering report for Sergio's 17,418-sample hybrid duty cycle.
- Added a 12-phase duty-cycle inventory covering six field-work phases, one road phase, and five 900 s loading/opportunity-charging phases.
- Added per-row source-to-report provenance mapping for all 17,418 reference samples.
- Added cumulative/derived channel logic inventory and documented reference-workbook quirks.
- Added a proposed configuration-oriented duty-cycle specification for the future optional composer.
- No duty-cycle composer has been implemented yet; the validated v1.2.0 deterministic processing workflow remains unchanged.
- AI functionality remains out of scope.

## 1.2.0 - Final Deterministic Release

- Added deterministic client ZIP builder and external SHA-256 checksum.
- Added internal `RELEASE_MANIFEST.json` with per-file hashes.
- Added release/version consistency regression tests.
- Added `.python-version` for Python 3.11 project consistency.
- Added GitHub Actions regression workflow.
- Added configuration guide, known limitations, final release notes and final acceptance checklist.
- Added environment package snapshot command for release traceability.
- Final client package explicitly excludes private reference workbooks, generated outputs, tests and development history.

## 1.1.0 - Client Readiness

- Added `vsm-doctor` environment/configuration health check.
- Added `START_VSM_TOOL.bat` one-click Windows client launcher.
- Added pipeline execution log with stage-level timestamps and durations.
- Added software/Python/platform metadata to the pipeline manifest.
- Added atomic writing for top-level pipeline manifest/summary/log metadata.
- Pipeline now preserves diagnostics for unexpected Python/runtime exceptions.
- Safer cleaning: only known generated pipeline artifacts are removed; unknown files in the output root are preserved.
- Added client quick-start, troubleshooting and release-checklist documentation.

## 1.0.0

- Deterministic optional PowerPoint report generation.
- Complete 7-stage end-to-end workflow and Streamlit UI.

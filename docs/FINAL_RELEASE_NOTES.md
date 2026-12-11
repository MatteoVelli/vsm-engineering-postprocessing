# Deterministic Release Notes - v1.5.5

## Current Sergio release 1.5.5 (2026-12-11)

A small stationary change in hitch-force-derived payload can reverse as the vehicle departs. If further mass change during travel confirms the direction, the report gives a signed loading or unloading rate. A later stationary transfer cannot establish that rate. Excel updates the value, status and explanation when eligible source data or density changes. PowerPoint identifies the force inference alongside the rate. Ambiguous cases retain N/A.

The rate still uses original observations over the first 1,000 working metres, or the actual distance of a shorter segment, with interpolation at the distance limit. Positive means loading and negative means unloading. Raw rises, falls and charts remain available. A mass-derived volume rate requires a documented density. Existing Electric, Hybrid and Diesel profiles, metric IDs, report layouts and Windows installation steps remain compatible.

The 2 kg excursion and 2 s timing allowances are provisional classification criteria. Each departure leg has its own time limit. These bounds have no independent physical calibration. A genuine small transfer can resemble a hitch-force transient, and sparse sampling can obscure recovery. Consult the simulation load schedule when the physical cause matters.

## Previous Sergio release 1.5.4 (2026-12-04)

A brief reversal in inferred payload mass can now recover during travel and still produce a signed working rate. Excel updates the classification when eligible source values change. The quick-start guide explains the provisional limits and how to interpret N/A.

## Previous Sergio release 1.5.3 (2026-12-01)

Payload Loading/Unloading Rate uses the first 1,000 metres of a continuous working
segment, or its full distance if shorter. Positive rates indicate loading and
negative rates indicate unloading. Excel shows kg/m and kg/km. Slide 8 shows
the signed kg/km rate and the selected working distance. For a mass-derived
volume rate, supply a documented density.

## Previous Sergio release 1.5.2 (2026-11-23)

Open Executive Results or Agrochemical & Battery Behaviour to find the AUTONOMY card. It also appears in the alternate Hybrid view. Read the cycle qualification above the cards for the 85% SOC basis, unavailable results and sensitive Hybrid extrapolations.

## Previous Sergio release 1.5.1 (2026-11-23)

The package is `VSM_Engineering_PostProcessing_v1.5.1_2026-11-23_Sergio_Ready.zip`. Battery Autonomy uses measured stored energy at 85% SOC and elapsed time. Excel recalculates the estimate and status together. PowerPoint includes both placements in its KPI counts.

## Previous Sergio release 1.5.0 (2026-11-20)

Tank mass and mass-derived volume rates are positive for emptying and negative for filling. Excel displays the live mixed-operation qualifier, rejects discontinuous traces and explains when material density is needed. A directly configured cumulative volume or flow is reported as unsigned throughput. The legacy net kg/km KPI uses the final distance counter. Per-metre rates use distance travelled within the window.

The Cornwall CSV has a confirmed simulation force interpretation scoped by source checksum. Other forces remain assumptions unless independently documented. Harvester-specific validation awaits a representative export. Runtime workbook templates contain historical worksheet samples. The delivery excludes raw simulation CSVs and generated validation reports.

## Previous Sergio release — 18 November 2026 (18.11.26)

Package: `VSM_Engineering_PostProcessing_v1.4.1_Sergio_Ready_18.11.26.zip`.
Electric and Hybrid accept motor torque maps directly as `.xlsx` files in
Motor Performance Curves. Download the blank template, supply Motor RPM,
Peak Torque and Cont Torque in rpm/Nm, upload, review the curves, and enter the
applicable ratio and efficiency. Clipboard operations are no longer required;
manual entry remains available. Validation rejects incomplete, ambiguous or
invalid engineering data without substituting zeros or a prior upload.

The existing calculations, interpolation, operating limits, KPIs, charts and
report layouts are preserved. No illustrative motor map, manufacturer rating
or fictional engineering report is supplied as production data. Windows Python
3.11, the existing SETUP/START workflow and declared dependencies are unchanged.
The dated release record beside the ZIP identifies executed tests and package
installation checks. The previous delivery is retained in the historical archive.

## Previous Sergio replacement release — 15 November 2026

Package: `VSM_Engineering_PostProcessing_v1.4.1_Sergio_Ready.zip`.
Diesel temporal charts use zero-based cumulative Distance [km], except explicit
“Vs Time” and “Time Based” titles, which use original Time [s]. The three time
exceptions are Speed Vs Time, Fuel Consumption Vs Time and Remaining Agrochemical
Mass Vs Time. Torque–speed maps retain RPM. Their Diesel PowerPoint cards now have
a 0.25-inch gutter. Engineering arrays, KPIs, formulas and Electric/Hybrid layouts
are preserved. This complete replacement supports a fresh local installation
outside OneDrive using the existing Python 3.11 SETUP/START workflow.

The accompanying release record identifies the packaged working-tree source and
executed validation. No Git commit or push is part of this replacement release.

## Previous Sergio requested final release — 4 November 2026

Package: `VSM_Engineering_PostProcessing_v1.4.1_Sergio_Requested_Final.zip`.
This delivery includes current-run peak/continuous motor inputs, continuous-limit
assessment, Motor Duty Summary, the native four-curve Motor Torque and Power
Excel chart and live shaft-power formulas. PowerPoint adds an editable motor
brand/model area and characteristics slide before the retained operating maps.
Requested energy cards say CONSUMPTION. Shared Electric/Hybrid plot containers
use the approved small corners and explicit subtle shadow; KPI cards are unchanged.

The real Electric 03 reference has 30 native Excel charts and 17 PowerPoint
slides with complete motor inputs. Missing curves produce an explicit omission
diagnostic; no synthetic or default manufacturer curve is supplied. Latest
motor-reporting validation with real Hybrid data remains pending. Synthetic
Hybrid integration checks do not constitute real-data acceptance.

Python >=3.11,<3.12, the official CPython 3.11.9 bootstrap and the existing root
SETUP/START launchers beside `Tool` are retained. Density and legitimate
engineering diagnostics are preserved. Final Git/artifact checksums, test counts
and installation evidence accompany the designated delivery in its release record.

## Historical 2 November delivery

Current Sergio distribution, 2 November 2026: `Astauto_VSM_v1.4.1_02112026.zip`.
The final patch retains the approved layouts, eight local editable Torque Maps
datasets, corrected KERS/RR statistics and source-specific 350 kWh confirmation.
Other compatible sources retain deterministic capacity inference. Unvalidated
Energy/SOC thresholds are quiet technical heuristics; genuine invalid data and
unavailable requested results retain warnings/errors. Detailed provenance remains
in collapsed Diagnostics, Excel Metadata and PowerPoint speaker notes.

Python >=3.11,<3.12, official CPython 3.11.9 bootstrap and the established root
SETUP/START launchers beside Tool are unchanged. This package replaces v1.4.0
only after independent clean-extraction validation.

## Historical v1.4.0 delivery (29 October 2026)

## v1.4.0 Torque-Speed Operating Maps

- Current Electric: motor torque versus motor RPM, and measured gearbox output torque versus wheel RPM.
- Current Hybrid: motor pairs and explicitly configured gearbox/driveshaft measurements, with shaft locations in the legends.
- Current Diesel: engine torque versus engine RPM, and driveshaft torque versus wheel RPM.
- Excel: two native editable XY charts and labelled paired source tables on Torque Maps, with no frozen or split panes.
- PowerPoint: two plots on an Astauto page immediately before Summary. All three profiles use exactly: "VSM simulation operating points showing the relationship between rotational speed and torque."
- Signed samples, engineering calculations, statistics/KPIs, templates and explicit legacy profiles are preserved. No manufacturer curves or inferred efficiencies are added.
- Complete decks contain 16 Electric, 15 Hybrid and 11 Diesel slides when optional sections are present.
- Python >=3.11,<3.12, the official CPython 3.11.9 bootstrap/fallback and root SETUP/START launchers beside Tool are unchanged.
- First setup remains online; the package contains runtime templates, configuration and operating/troubleshooting instructions, without development environments, raw client datasets or generated reports.

Release evidence is retained locally in `outputs/delivery_29102026/`.
Available real Electric UoL, Caiman Hybrid and Full Size Diesel references are
validated; a newer unavailable client Hybrid export is not claimed as tested.
Caiman negative inferred chemical contents remain invalid, and existing battery
capacity/source-unit diagnostics retain their engineering meaning.

## Historical v1.3.1 delivery (28 October 2026)

Final Sergio distribution, 28 October 2026: `Astauto_VSM_v1.3.1_28102026`.
The existing setup/start launchers, Tool layout, dependencies,
Python 3.11 policy and deterministic engineering calculations are preserved.

The Electric and Hybrid report configuration includes optional manual Battery pack
mass (kg), passed explicitly to a seventh PowerPoint card. Blank input displays N/A;
no preset mass is inferred from machine identity. Diesel needs no battery input.
Agro Discharge Rate now displays net initial-minus-final remaining mass divided by
final cumulative distance, in kg/km, in both Excel and PowerPoint. Configured direct
mass or qualified force-derived mass is resolved automatically. Reporting inference
uses -Fz/9.81; legacy Diesel MATH retains its established 9.80665 convention and is
not converted twice.
The current profiles use Electric 08, Hybrid 08 and Diesel 04 Excel templates.

Release checks cover Electric UoL _04, Full Size Diesel _07 and the available
Caiman SP Hybrid sources. Caiman's negative inferred load remains visible and
invalidates its mass rate. Missing/invalid optional sources show N/A and warnings.
Legacy Diesel diagnostic gravity conventions remain unchanged, as accepted.
Battery-capacity consistency warnings and the documented channel-specific
auxiliary-power interpretation in kW remain unchanged. Existing legacy profiles
and their required reference templates are retained for backward compatibility.

Previous delivery, 19 October 2026: the Electric and Hybrid soil-page
subtitles say "Total resistance power [kW] and accumulated energy [kWh] versus
time [s]". This wording change preserves every sign convention, mathematical
channel, numerical value, KPI, plot, slide position and layout.

The validated rolling-resistance correction remains authoritative: rolling
resistance already includes bulldozing and compaction. Tyre consumption uses
existing rolling power and accumulated energy; the four additive tyre-total
channels are removed. Soil components remain separate diagnostics. Live Excel
KPI formulas and the 15-slide Electric presentation are preserved.

The historical portable delivery was Astauto_VSM_v1.3.1_28102026.zip. Its application
version was 1.3.1, with Python >=3.11,<3.12 and CPython 3.11.9 bootstrap.
Validation covers Diesel, Electric UoL and the available older Hybrid reference;
acceptance of an unavailable latest-client Hybrid source is not claimed.

## v1.3.1 Diagnostic Cleanup

- Approved channel-specific kW interpretation is informational provenance; raw
  values and original units are preserved. Unsupported units remain diagnostic.
- Sergio's 27 October 2026 confirmation is scoped to the explicitly configured
  Astauto tank-load force source. Generic unconfirmed-interpretation notifications
  are removed only for that scope. The -Fz/9.81 formula is unchanged.
- Unknown machine identity is quiet, traceable metadata when processing inputs
  are valid. Missing essential inputs and conflicting configurations still matter.
- Caiman sign interpretation, negative-mass checks, calculations, approved report
  structures and all Excel/PowerPoint template files remain unchanged.

## Purpose

Version 1.4.0 provides dynamic vehicle reporting for Diesel, Hybrid and Electric. Machine identity is resolved from source metadata/filenames and can be corrected in the UI before Excel and PowerPoint generation.

No AI functionality is included in engineering calculations.

## October 2026 Reporting Refinements

- The 24 October package resolves Agro Capacity dynamically from configured direct
  kg or force-inferred sources, including compatible unseen filenames. Numerical
  availability is separate from physical confidence; inferred results are not
  measured contents or nominal tank capacity. Unsupported data remains N/A.
- Agro Mass Source controls and the dedicated worksheet are removed. Existing
  raw/MATH channels and, when needed, hidden Metadata columns support the four
  live Statistics formulas without altering independent export selections.
- Electric, Hybrid and Diesel PowerPoint specifications follow selected machine
  metadata and provenance. Missing specifications stay Not specified; filename
  claims remain TBC. Discharge in L/m requires explicit density.
- Eight redundant test executions were consolidated while preserving the RMS
  history, Hybrid RR labels and genuine cross-profile regression scenarios.
- Tyre-Soil Bulldozing and Tyre-Soil Compaction each have six KPI cards matching Wheel Steering Angles: signed maximum power, time-weighted mean power, sample RMS power, net accumulated energy, energy per kilometre and the existing distance KPI. The original plots retain their data, axes and dimensions below the cards. Excel calculations/layouts and all other slides are unchanged. Missing inputs show N/A with reasons in the presentation manifest.

- Every exported mathematical channel has an authoritative equation note on its main Excel heading; the mapping worksheet remains available.
- Current profiles use live arithmetic, signed observed-interval trapezoidal energy, cumulative and statistic formulas. Every applicable configured KPI Value cell is a real formula, with documented parameters and formula helpers on the hidden Formula Support sheet. Python supplies validated initial caches and PowerPoint values.
- Hybrid and Electric upper RMS cells use native formulas matching sample RMS and the configured missing-data rules. Diesel RMS is unchanged.
- Diesel Auxiliary Torque headings and Auxiliary Power chart labels reflect the existing source channels.
- Current Diesel reports provide 20 native charts when their inputs are available. The first row is 24 pt; charts start below frozen headers. The existing thermal slide contains separate oil/water plots and four MIN/MAX cards, preserving the ten-slide complete-data presentation.
- Electric and Hybrid use measured gearbox-output torque and exact SI wheel-power conversion, channel-specific confirmed HV kW interpretation, signed auxiliary energy, soil-resistance power/energy and optional road height. Complete Electric reports now provide 25 charts, 12 KPI formulas and 15 slides, including the existing auxiliary-energy chart and total tyre resistance power/energy before the soil contribution pages.
- Current Electric and Hybrid profiles add four separate plots versus Track Time [s]: Total Bulldozing Resistance Power [kW], Tyre Bulldozing Resistance Energy Accumulated [kWh], Total Compaction Resistance Power [kW] and Tyre Compaction Resistance Energy Accumulated [kWh]. Existing four-wheel sums and signed cumulative trapezoidal energy are reused without any calculation changes. Existing combined soil charts remain; two Astauto plot-pair slides are added before the summary. Missing/invalid inputs disable the affected plots explicitly; measured zeros are retained.
- The dated portable delivery is `Astauto_VSM_v1.3.1_28102026` (folder and ZIP root), with the existing setup/start launchers beside `Tool`. Legacy and Diesel plot/slide inventories are unchanged.
- Streamlit channel labels carry stable unique IDs. Duplicate selections remain errors; optional missing measurements disable dependent content without becoming fabricated zeros.
- Diesel `_07` and Electric UoL `_04` real VSM inputs are used for release validation. The available Caiman SP Hybrid reference and controlled integrations pass, including correct rejection of nonphysical chemical loads. A newer client export beyond this reference is not claimed as individually tested.
- Legacy profiles retain their original conventions. Visible legacy MATH values may remain Python-calculated; KPI formula helpers keep the dependency chain live. Regenerate after source changes to refresh retained values, charts and PowerPoint.
- Application version is 1.3.1; Python 3.11 runtime requirements are unchanged.
- Tested Streamlit is 1.49.1; supported dependency constraints are recorded in `pyproject.toml`. Automatic Windows bootstrap targets CPython 3.11.9 and creates a package-local environment. No MATLAB or Office runtime is required to generate reports.

## Validated Source Workflow

```text
VSM CSV/XLSX
    -> inspection
    -> profile channel mapping
    -> math channels
    -> statistics and KPIs
    -> plots
    -> Excel report
    -> optional PowerPoint report
```

## v1.3.0 Changes

- Dynamic report metadata resolves RoboSprayer Electric and Caiman SP Hybrid report identities from source filenames.
- Excel and PowerPoint titles, metadata and output filenames use the resolved machine/powertrain identity.
- Road Profile plotting includes Road Gradient and optional Road Height when `Track_Height` is present.
- Excel plot-section headers now use the established dark blue fill with white bold text, and profile charts are larger for review.
- Hybrid PowerPoint KPI cards now render exactly the available four-card set without an empty fifth card.
- Range uses 85% of a traceable nominal-energy reference. Explicit capacity inputs take precedence; otherwise the median Energy/SOC ratio remains an inferred energy-equivalent approximation, not a confirmed nominal specification. The 350 kWh confirmation from Sergio (2 November 2026) is restricted to the exact Electric 03 source SHA-256 in the current Electric profile. Raw stored energy and SOC remain unchanged; no usable SOC window or temperature law is invented. Ratio variation and initial-reference comparisons retain their original thresholds as technical heuristics, not physical acceptance limits or KPI reliability criteria. They and capacity provenance appear in on-demand Diagnostics, metadata and speaker notes without normal-workflow banners. Unconfirmed agro force interpretation is likewise technical provenance; invalid inputs and unavailable results retain warnings/errors.
- Max Battery Charging Power reports the positive charging side of Battery Power and resolves to 0 kW when no positive charging samples exist.

## v1.2.10 Changes

- Electric profile now uses `Robo_Sprayer_Electrification_Tamplate_Electric_03.xlsx`.
- Hybrid profile now uses `Robo_Sprayer_Electrification_Tamplate_Hybrid_04.xlsx`.
- Optional `Track_Height` is mapped to `Road Height` and exported immediately after `Road Gradient` when present.
- Missing optional raw/math/report channels no longer invalidate profile report generation.
- Agrochemical Discharge remains `-HitchRear_Force_Z_VehicleCoordinates / 9.81`.
- PowerPoint KPI label slots now update with the same statistics as the value slots.
- The real Astauto logo from `reference_files/astauto-light-text_web.jpg` is added to every generated profile PowerPoint slide.
- Retired scenario/provider CLI, configs, UI branch, assets, and tests have been removed.

## Client Data Policy

Only the required branding and report-layout templates are bundled as runtime resources. Private simulation datasets and generated validation reports are excluded from client release ZIPs.

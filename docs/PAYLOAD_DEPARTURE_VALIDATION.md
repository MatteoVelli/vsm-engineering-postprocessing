# Payload working rate at departure

Engineering investigation, 11 December 2026. Application v1.5.4, Git base `b675af3899b3884273770d5deba18564e4fde9a4`.

**Sergio's Electric simulation has an inferred working unloading rate of −381.21 kg/km.** The first 1,000 working metres account for a 381.214712 kg decrease in equivalent remaining mass. The full-route net rate is −368.52 kg/km. A material density is required for a working volume rate.

## A. Reproduction and root cause

The exact input was `C:\Users\user\Downloads\RoboSprayer_8830Kg_Electric_03_UoL_DC_15kph_DriverPC_20pcGrad_FL-RL_Rough.csv`. SHA-256 is `b2ffae3aa04a3094a5014e63ed15031f1160095dad8c2798cfd8667fc744e3ac`. It contains 2,950 samples and 610 raw channels. The attachment and local search yielded the CSV and issue description. A matching original workbook, deck and client configuration were unavailable. Both exports used the current client UI's Sergio Electric profile, default selection and filename-derived machine name. Optional density, battery mass, motor reference curves and manual cycle-scope overrides were left unspecified.

Replaying the unmodified checkout through `generate_reporting_profile_engineering_report` reproduced N/A in Statistics C63/C64 and on slide 8. The importer and Electric profile resolve `agrochemical_discharge_force` to `HitchRear_Force_Z_VehicleCoordinates` [N]. The configured conversion in `agro_mass.resolve_mass_values` is −Fz/9.81 [kg]. The report resolves `track_distance` to `Track_Distance` [m] and the simulation clock to `Track_Time` [s]. The source-specific confirmation on file belongs to another CSV hash. This run's mass and working direction therefore carry **inferred / assumed** status.

The two positive increments, +0.0509684 and +0.0203874 kg, occur before the track counter advances. The strict raw direction function correctly labels the observations mixed. Separately, the working classifier took the **first nonzero difference** as its candidate direction, +1. It interpreted the first fall (2–3 s) as a reversal from loading. Its recovery rule required the immediately preceding loading interval (1–2 s) to have positive travel. That interval had zero travel. “Mixed payload changes” is the general rejection and “No preceding moving work interval” is the specific failed predicate. They describe the same decision. The classifier rejected the trace before selecting a working window. Floating-point error, Excel formatting and slide generation played no part in this failure.

The v1.5.4 rule protects against treating an intermediate refill, sustained reversal, stop or unresolved tail as a single working operation. Its sign symmetry also exposed loading runs to the same departure failure. Its whole-trace validation means a later unresolved event can withhold an otherwise calculable first-kilometre rate.

## B. Alternatives and selection

| Approach | Engineering assessment |
|---|---|
| Absolute per-sample deadband | Simple and fast. A different logging cadence changes how much mass each increment represents. A slow genuine transfer can disappear altogether. |
| Percentage of observed range, gross transfer or starting mass | Easy to scale. A longer route or larger tank can conceal the same genuine refill. Starting mass is a poor reference for an initially empty vehicle. Gross opposing variation includes oscillation and quantisation. |
| Combined absolute and relative sample thresholds | Adds two calibration choices while retaining the sampling problem. The CSV supplies neither instrument uncertainty nor labelled pump events. |
| Force-resolution or statistical noise estimation | Decimal precision describes serialization. It supplies no calibration for hitch dynamics. Smoothing or fitting a noise distribution could move the working boundary and alter reported extrema. |
| First moving sign, dominant sign, or drop all stationary samples | All recover a plausible sign here. Each can disregard genuine stationary transfer or substantial mixed operation. A fixed initial time or sample exclusion also depends on the export cadence and start time. |
| Bounded observed departure event plus the existing excursion scan | Measures displacement from an anchor and elapsed physical time. Requires observed recovery into moving work, preserves small cumulative transfers and lets the actual working window establish sufficient mass change. Uses the existing provisional limits, raw endpoints and full-run ambiguity checks. |

The selected rule adds linear scans and fixed-size evidence for one departure. For the 2,950-sample incident, 50 interleaved calls on the already imported data took a median 1.00 ms with the old reporting calculation and 1.21 ms with the reviewed calculation under concurrent QA load. The complete workbook grew from 9,803,481 to 9,847,990 bytes. The workbook adds one sign column and a fixed number of scalar helpers. Direct mass, volume counters, flow integration and the existing repeated abrupt-event model retain their respective source contracts. No dependency, profile migration, interface setting or release-version change was necessary.

## C. Implementation and interpretation

1. Apply the existing source, unit, mass, distance, clock, discontinuity and simulation-reset checks. The inherited discontinuity screen flags a step exceeding 20 times the median nonzero absolute step when at least five such steps exist. It can flag sparse logging as well as a load discontinuity. Preserve the observed samples, directional sums and maximum. Mixed **direct** mass retains strict validation.
2. For ordinary mixed **inferred** mass, locate the first changing interval, the first turning point and the first observed crossing past the initial mass in the opposite direction. A qualifying outward leg progresses continuously at unchanged initial track distance. Its total displacement must be at most 2 kg and its elapsed time at most 2 s. A stationary hold before the first change is immaterial.
3. The return leg must progress continuously, cross the initial mass by more than 10⁻⁹ kg and reach that observed sample during positive travel within 2 s of the turn. Travel can begin partway through the return. Once underway it must continue to the crossing. An intervening mass plateau, another turn, or a wholly stationary recovery leaves the departure unqualified. The inherited mass/time comparison margins are 10⁻⁹ kg and 10⁻⁹ s respectively. The two legs have separate time bounds. The first limits how long the putative stationary operation can persist. The second limits the wait for evidence of recovery from the turning point. This permits up to four seconds from first change to confirmed crossing at departure. The existing two-second total for a reversal within established moving work still applies.
4. A qualifying departure supplies the opposite candidate direction. Its opposing mass enters the existing group budget. Subsequent moving reversals still need preceding work, bounded displacement, observed recovery and sufficient separation. The signed full-record advance must exceed the largest group's opposing mass. The signed change **in the measured working window itself** must also exceed the departure displacement by the numerical margin. After the crossing, the signed net of the remaining moving intervals must be positive beyond roundoff. Added to the advance at the crossing, it must clear the same group budget without credit for subsequent stationary transfers. For other departures the existing strict classifier still applies.
5. Select the first moving working segment. A travelled constant-mass interval or a stationary mass change is a segment boundary. A stationary hold with unchanged mass contributes zero mass and distance. Duplicate distances retained inside a segment therefore have the same mass, including at the interpolation boundary. Compute signed endpoint difference over actual positive span, capped at 1,000 m, with piecewise-linear interpolation at the distance limit. Positive means loading and negative means unloading. Excel multiplies kg/m by 1,000 for kg/km and divides kg/m by documented positive density [kg/L] for L/m. An explicitly configured flow or volume counter has its separate throughput definition. Legacy start-minus-end statistics have their own documented sign convention.

`agro_reporting.departure_landmarks`, `departure_excursion`, `analyze_working_excursions` and `_working_payload_window` implement these decisions. The trace records start, turning and recovery samples and times, signed stationary change, working endpoints and reason. A departure recovery is recorded separately from recoveries of reversals **during** moving work.

`calculate_reporting_kpis` supplies the authoritative result to Excel and PowerPoint. `agro_excel_formulas` seeds workbook values from it and expresses the same rules in editable Excel formulas. The presentation reads the shared working result and formats kg/km to two decimals. During review, a density edit exposed a second defect. Desktop Excel calculated −0.3049717693 L/m at the test density 1.25 kg/L while the adjacent volume status still said unavailable. The eligible workbook's volume value, status and reason now follow the live mass rate and density together. Diesel and Electric/Hybrid generators required no new payload calculation.

## D. Independent numerical validation

A separate CSV reader used decimal arithmetic on the raw time, force and two distance counters. It grouped consecutive intervals by observed mass sign and positive track travel. The rows below share boundary samples, with each interval counted exactly once.

| Simulation time [s] | Track start → end [m] | Observed change [kg] | Interpretation for the working KPI |
|---|---:|---:|---|
| 0–2 | 0 → 0 | +0.071356 | Stationary outward change, physical cause unresolved |
| 2–3 | 0 → 0 | −0.040775 | Stationary return |
| 3–1,770 | 0 → 6,389.16 | −2,432.670744 | First moving unloading segment, crosses starting mass at 4 s |
| 1,770–1,843 | 6,389.16 → 6,901.67 | 0 | 512.51 m of non-working travel |
| 1,843–2,895 | 6,901.67 → 10,742.40 | −1,462.169215 | Second moving unloading segment |
| 2,895–2,949 | 10,742.40 → 10,742.40 | −63.938634 | Stationary loss retained in route observations |

| Quantity | v1.5.4 reproduction | Reviewed result |
|---|---:|---:|
| Initial / maximum / final mass [kg] | 3,998.654434 / 3,998.725790 / 39.906422 | Same |
| Sum of positive / negative changes [kg] | +0.071356 / −3,958.819368 | Same |
| Positive / negative / unchanged intervals | 2 / 2,874 / 73 | Same |
| Raw direction / working direction | Mixed / unavailable | Mixed / inferred unloading |
| Working rate [kg/m] | N/A | −0.381214711659 |
| Working rate [kg/km] | N/A | −381.214711659 |
| Full-route rise / fall [kg/m] | +0.000006642441 / −0.368522803842 | Same |
| Full-route net [kg/km] | −368.516161401 | Same |
| Working / net volume [L/m] | N/A / N/A | N/A / N/A, density unspecified |
| Autonomy at 85% initial SOC [h] | 5.433183136 | Same |

The working start at 3 s is 3,998.685015291 kg. Samples 287 and 288 (zero based) bracket 1,000 m at 997.562 and 1,001.52 m with 3,618.399592253 and 3,616.890927625 kg. Linear interpolation gives 3,617.470303632 kg. Thus Δm = **−381.214711659 kg** and Δd = **1,000 m**. The baseline initial and maximum masses both differ from the working start. The implementation and independent decimal result agree to under 10⁻⁹ kg/km.

Across **all** moving unloading intervals on Track Distance the ratio is −3,894.839959 kg / 10,229.89 m = −380.731363 kg/km. Vehicle Distance records additional displacement during some intervals where Track Distance holds. Its corresponding ratio is −3,958.819368 kg / 10,383.6638 m = −381.254579 kg/km. These different denominators explain the preliminary estimates. The opposed mass was 0.00180245% of the gross decrease. That percentage serves only as a cross-check.

The force record supports two intervals of inferred moving unloading and one short recovered stationary change. It cannot establish the number of physical pump operations. Battery energy and SOC inputs, autonomy hours and the declared cycle scope are independent of this payload inference. The deck continues to qualify loading/unloading inclusion as unverified. The strict legacy monotonic-transfer rows retain their prior availability.

## E. Initial regression and scenario coverage

The automated checks used the local Python 3.11.9 QA environment with Streamlit 1.49.1 and pytest 8.4.2. The original 1,411 tests ran against the unmodified checkout with the private Diesel workbook and desktop Excel enabled. **1,410 passed, 0 failed, 1 skipped.** The skip is the Electric/Hybrid soil-plot case parameterised for Diesel. The 64 new cases are in `tests/test_payload_departure.py`. The real incident test verifies the SHA-256, exercises both report generators and checks the slide and workbook. The private file can be located with `VSM_TEST_8830_CSV`. Desktop edit checks use the existing `VSM_TEST_NATIVE_EXCEL=1` convention.

Before the independent final audit, the suite collected 1,475 unique tests. **1,474 passed, 0 failed, 0 errors and 1 skipped.** Every baseline test ID retained its outcome. All 64 additions passed, including the private incident and live Excel edits. Native synthetic workbooks passed 44 checks over nine departure-edit stages and the existing 45 checks over seventeen moving-reversal stages. The two existing motor-fixture warnings also appeared on the baseline. [Test count and skip record](../outputs/payload_8830_review/verified/regression_summary.json)

Numerical rates in the scenario checks are signed and use kg/m unless indicated otherwise.

| Scenarios | Expected result and checks |
|---|---|
| 1–2, 4–5, 10. Pure loading/unloading, pauses and separate moving segments | For ±1,000 kg over 2,000 m and a 500 m connecting road, the first kilometre transfers ±500 kg. Working rate ±0.5 and route net ±0.4. A later interval with a different slope leaves the first interval's rate intact. |
| 3, 6–7, 30. Constant mass and stationary transfer | Constant positive mass with travel gives working N/A and route net zero. A 4 kg stationary transfer followed by 5 m of travel gives working N/A and route net ±0.8. With zero total travel both distance rates are N/A. |
| 8–9. Multiple or genuinely mixed operations | Unresolved opposing events give working N/A. A valid route retains observed rise/fall/net where the established guards allow them. Repeated separated abrupt empty/refill patterns use the existing observed-cycle branch with physical interpretation unverified. |
| 11–14. Opposite changes at start, middle or end | Mirrored departure fixtures give ±0.43 kg / 9 m. A recovered interior reversal retains the raw endpoint slope. An open opposing tail, however small, gives working N/A. The private Diesel regression retains −381.411436584 kg/km after a resolved late reversal. |
| 15–18. Oscillation, quantisation, spikes | A 4/5 kg alternating trace and a 4→8→4 kg spike give working N/A and zero route net. Resolved oscillations on a trend must pass mass, time and group opposition checks. Integer mass 10, 9, 8, 8, 7, 6 over 0, 3, 6, 9, 13, 17 m gives working −2/6 and route −4/17. |
| 19–21. Cumulative small transfer and limits | A 2.25 kg stationary excursion built from increments below 0.03 kg remains mixed. A small scheduled opposite transfer in direct mass stays mixed even with a large subsequent transfer. Both signs are tested below, at and above 2 kg and both 2 s leg limits. Equality to the locally measured working progress remains ambiguous. |
| 22–27. Scale, fill state, duration and cadence | Equivalent departure geometry at 0.01, 4,000 and 100,000 kg starting mass gives the analytical rate for the chosen transfer scale. Initially empty loading and unloading to empty give ±0.4 in the test window. Regular, irregular and resampled runs preserve the decision when samples resolve recovery. Coarse logging that cannot establish the time bound can give N/A. |
| 28–31. Distance resolution, repeated values and incomplete runs | Unchanged stationary holds contribute zero, moving plateaus end the first segment, and true stationary mass changes never inflate the numerator. Short resolved segments use actual span. An incomplete reversal gives N/A. A stop and restart during departure recovery also gives N/A. |
| 32–35. Invalid samples, counters and sources | Nonfinite, missing, misaligned, wrong-unit, nonmonotonic or reset inputs produce N/A with a reason or an upstream input-validation error. A supported maximum can survive an invalid distance. An all-zero inferred force has no validated payload. Direct zero mass is distinct. Negative inferred contents disable transfer rates. |
| 36. Vehicle profiles | Electric, Hybrid and Diesel use configured mappings and provenance. The two real Diesel workbooks, the Caiman Hybrid source and Electric cases cover positive, negative, unsupported and ambiguous observations. |

## F. Real reference and Office checks

Thirteen earlier CSVs were replayed under the current Sergio profiles and their legacy counterparts. Twelve produced engineering snapshots on both paths. Across these 24 snapshots, all **926 statistics, 253 profile KPIs, 709 derived-array hashes and 358 reporting rows** matched exactly. The comparison also included payload-array hashes, working windows and full reporting traces. The thirteenth source, the uncorrected 35% grade Grape Harvester, reproduced its prior invalid-clock failure under both profiles. Its corrected counterpart was tested separately. The 17,418-sample Caiman Electrification reference workbook also passed all 31 configured cell comparisons at its established tolerances.

| Reference CSV case | Working rate before and after [kg/km], current profile |
|---|---:|
| Full Size Diesel 8,500 kg, 1,000 m, LSD 07 | −499.850817 |
| Full Size Diesel 8,500 kg, Crop Field Matlab 20 kph | N/A, zero force |
| Electric 3,500 kg, Rough Crop Field 05 / Rough Grad Discharge | N/A, zero force / −499.831688 |
| Electric 3,500 kg UoL, 20% / 12.5% grade | −47.656400 / −47.655651 |
| Electric 8,500 kg 02 flat / 03 Cornwall / 03 UoL 25% | −381.466792 / −381.469187 / −381.423896 |
| Grape Harvester UoL flat / 35% corrected / 35% original | +1,110.645089 / N/A, negative contents / invalid clock |
| Caiman SP 9,300 kg Hybrid, 12×1 km | N/A, negative inferred contents |

For the incident itself, both profiles preserved every profile statistic, profile KPI, raw mass hash and derived-array hash. The two working-mass rows gained values. The working-volume row and two strict compatibility rows gained more specific explanations. Statistics C62:C71 hold maximum payload, both working mass units, raw directional route rates, working volume, net mass in both units, net volume and autonomy. The reported slide retains the first-working-segment qualification. Both generations have six worksheets and sixteen slides.

Desktop Excel performed 35 checks on the real workbook across four stages. Supplying a test density of 1.25 kg/L yielded −0.3049717693 L/m and inferred status. Increasing the initial stationary displacement by 3 kg made the mass and volume rates unavailable with the mixed-direction explanation. Restoring the raw force and blank density restored the original mass result and the density-specific volume explanation. Desktop PowerPoint opened the final 16-slide file and confirmed −381.21 kg/km on slide 8. All 27 Excel chart definitions and the 963,776 populated data-sheet values or formulas matched the baseline. Only slide 8 differed among the 16 slide XML parts, and every embedded presentation image matched.

The separately generated files are listed below.

- `C:\Users\user\Desktop\Agro Project\outputs\payload_8830_review\verified\profile_excel_report\RoboSprayer_8830Kg_Electric_03_UoL_DC_15kph_DriverPC_20pcGrad_FL-RL_Rough.xlsx`
- `C:\Users\user\Desktop\Agro Project\outputs\payload_8830_review\verified\profile_powerpoint_report\RoboSprayer_8830Kg_Electric_03_UoL_DC_15kph_DriverPC_20pcGrad_FL-RL_Rough.pptx`

Within `outputs/payload_8830_review/`, the `baseline/` reports reproduce the original failure, `final/` records the volume-status investigation, and `verified/` and `full_suite/` contain the reports and tests from the initial review. Section I records the final review and regenerated outputs. The original client files were preserved. [Independent decimal ledger](../outputs/payload_8830_review/decimal_reference.json) · [Native Excel checks](../outputs/payload_8830_review/verified/native_excel/results.json)

## G. Repository and critical review before the final audit

The implementation changes are confined to `src/vsm_postprocessing/agro_reporting.py` and `src/vsm_postprocessing/agro_excel_formulas.py`. The new regression file accompanies this engineering record. `CHANGELOG.md` has an unreleased entry, `docs/CLIENT_QUICK_START.md` explains the departure decision and `docs/PAYLOAD_WORKING_DIRECTION.md` links the historical rule to this update.

The tracked diff covers five files with 165 insertions and 29 deletions. The new 218-line regression file and this technical report are additional untracked deliverables. The checkout began on `main` at the v1.5.4 release commit. Four existing untracked validation documents and three maintenance-audit files were preserved. Generated evidence resides in the ignored outputs directory. The client distribution was left in place. No release archive was prepared for delivery, and no version increment, commit or push occurred.

| Pre-existing untracked paths | Names |
|---|---|
| `docs/` | `AGRO_CHARGE_DISCHARGE_VALIDATION.md`, `DIESEL_DISTANCE_PLOTTING_VALIDATION_2026_11_15.md`, `DIESEL_FINAL_PLOTTING_CORRECTIONS_2026_11_15.md`, `SERGIO_RELEASE_VALIDATION_2026_11_15.md` |
| `maintenance/` | `cleanup-review-2026-11-30.csv`, `cleanup_candidates.csv`, `file_cleanup_audit.md` |

The second review challenged the classifier with interrupted travel before recovery, repeated small reversals, a short first working segment preceding a much larger transfer, a true direct-mass transfer of the same shape, and live edits that remove density or reverse direction. These cases motivated the uninterrupted-travel guard, the local mass-progress check and the live volume-status correction. No per-vehicle tolerances were added.

The 2 kg and 2 s bounds are inherited engineering allowances. Applying 2 s separately to each leg is a new, explicit assumption. The CSV supplies no force uncertainty, pump signal or labelled transfer schedule to calibrate it. A genuine small stationary transfer with the same observations can qualify. The report retains that signed change and conditions the **moving** rate on the observed recovery. Coarse distance quantisation can make low-speed travel appear stationary. Coarse or rounded mass data can make continuous work appear stepped. Working segments and interpolated rates describe the recorded resolution. No estimator can recover an unobserved event or its exact in-sample timing from these inputs alone.

## H. Initial release recommendation

**READY WITH DOCUMENTED LIMITATIONS.** The independent calculation, live Excel cells and PowerPoint card agree for Sergio's exact CSV. The complete baseline suite retained its outcomes, the new departure cases passed, and the previous reference snapshots matched. Release confidence applies to the reported moving rate on the sampled signal. The startup interpretation remains conditional on force provenance, temporal and spatial resolution, and the provisional excursion limits. The missing client-specific material density keeps the volume rate unavailable.

## I. Independent final engineering audit

The review reproduced a false positive with five observations. Relative to 100 kg, the signed changes from the initial level were 0, −0.5, +0.1, +0.1 and +0.7 kg at distances 0, 0, 1, 3 and 3 m. The crossing accounted for the only moving mass change. A subsequent stationary transfer turned an unavailable result into +0.6 kg/m. Mirroring the mass trace produced −0.6 kg/m. Moving the final transfer from 3 to 5 m provides independent evidence of work, and the measured first segment still ends at 1 m.

The final classifier requires net directional progress during travel after recovery. The advance at the crossing plus that later moving progress must exceed the existing largest grouped opposing displacement. The original significance bounds, mass observations, interpolation and first-working-kilometre calculation are preserved. The workbook applies the same condition on edits. The slide carrying an accepted departure rate identifies its force basis and the unverified physical cause of the stationary change. The client configuration guide now describes the exception to the usual reversal rule.

The original 64 parameterised cases exercise 11 test functions. Eighteen vary sign, cadence and payload scale. Another eighteen cover both sides of each physical bound as well as equality. The others cover interrupted or incomplete recovery, plateaus, cumulative displacement, nearby reversals, working-window dominance, genuine operations, direct mass and reporting. The two sets of eighteen assess invariance and boundaries across shared mechanisms. The final review added six cases covering stationary-only corroboration, insufficient moving progress and a crossing that already exceeds the opposing displacement, each mirrored. The live Excel test additionally moves the same transfer between stationary and travelling intervals.

An independent synthetic sweep varied logging interval (0.125–3 s), sample phase, mass resolution (unrounded, 0.05 or 0.25 kg), transferred mass and initial load (20–100,000 kg). Across 180 mirrored conditions, both signs gave the same decision and equal rate magnitudes to numerical precision. Fifty-four conditions qualified at departure and 117 were unavailable. Nine coarse traces appeared one-directional and went through the ordinary working calculation. Physical onset and transfer timing inside one sample remain unobservable. A scheduled small transfer and a force transient can produce identical observations. A load schedule, direct mass or independent flow measurement is needed to distinguish them. [Sampling sweep](../outputs/payload_final_review/resolution_sweep.json)

Fresh snapshots matched all 12 processable historical CSVs and the invalid-clock rejection under both profile families. For the incident, all raw mass and derived-array hashes, profile statistics and profile KPIs matched the release baseline. Every source-sheet cell was compared. Only the two cached working-rate summaries and the density guidance changed. All 27 Excel chart definitions and all 61 embedded PowerPoint media files matched. Desktop Excel passed 35 incident checks across four stages. Supplying 1.25 kg/L yielded −0.3049717693 L/m. Clearing it restored the density-specific N/A. A further 66 desktop Excel checks covered 13 synthetic stages. Desktop PowerPoint displayed −381.21 kg/km on slide 8 and the qualification fitted its text box. [Report comparison](../outputs/payload_final_review/report_comparison.json) · [Excel audit](../outputs/payload_final_review/native_excel/results.json) · [PowerPoint audit](../outputs/payload_final_review/powerpoint_native.json)

The revised source and public guides fit the existing Windows file manifest. The engineering record, tests, private CSV and generated outputs are outside the client package. No public setting, profile, dependency requirement, metric ID or launcher changed. In a separate unarchived copy of the client layout, the standard setup script completed using offline, pre-cached dependencies and package-local CPython 3.11.9. Its health check reported v1.5.4 and zero failures. The optional example CSV is excluded from delivery and triggered the expected warning. The installed Streamlit app rendered its validation and report-generation controls. [Windows health check](../outputs/payload_final_review/portable/Tool/logs/doctor.log) · [Installed UI smoke test](../outputs/payload_final_review/windows_app.json)

The final collection contained 1,481 unique test IDs. **1,480 passed, 0 failed and 1 skipped.** Every baseline outcome matched. During the sharded run, a new Excel fixture reached the earlier working-window depth check before reaching the newly tested guard. Its expected diagnostic therefore failed. The corrected fixture clears that earlier check. All 70 cases in the final departure module then passed together, including the private CSV and live Office test. The totals count that run for the departure module and the full-suite results for every other module, with each test ID counted once. The existing skip covers Electric/Hybrid soil plots on Diesel. [Final regression reconciliation](../outputs/payload_final_review/regression.json)

**Recommend the reviewed changes for v1.5.5 client delivery.** The reported rate follows from original samples at 997.562 and 1,001.52 m, interpolated to the first 1,000 working metres. The qualification on slide 8 and in Statistics is part of that recommendation. Startup force alone cannot determine whether product was physically transferred. [Independent CSV calculation](../outputs/payload_final_review/decimal.json) · [Final Excel workbook](../outputs/payload_final_review/profile_excel_report/RoboSprayer_8830Kg_Electric_03_UoL_DC_15kph_DriverPC_20pcGrad_FL-RL_Rough.xlsx) · [Final PowerPoint deck](../outputs/payload_final_review/profile_powerpoint_report/RoboSprayer_8830Kg_Electric_03_UoL_DC_15kph_DriverPC_20pcGrad_FL-RL_Rough.pptx)

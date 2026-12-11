# Payload working direction

The [11 December departure investigation](PAYLOAD_DEPARTURE_VALIDATION.md) extends
the initial-direction rule for inferred mass when an observed stationary change
recovers during departure. The December 3 record below describes v1.5.4.

## Second-stage engineering review — 3 December 2026

### A. Previous implementation

The baseline is the local 1.5.3 working tree after the first correction, including the 47 original payload tests. Its corrected private workbook has SHA-256 `d8a991275516b6a9dfb6cab67887f0e9007746572f61f1c4db7cc12858eb77eb`. The first-stage record follows this review.

| Question | Inspection and regression evidence |
|---|---|
| What does the 2 kg limit measure? | Both implementations retained the starting mass for the whole excursion. Several small steps and partial recoveries were compared with that fixed mass. The cumulative-displacement and progressive-drift tests exercise this rule. |
| What does the 2 s limit measure? | Python and Excel subtracted the anchor timestamp from the current timestamp. Clock validation checks units, alignment, finiteness, strict increase and discontinuities. Diesel also rejects malformed time upstream. |
| What confirms recovery? | A sample had to cross the anchor in the working direction during positive travel. An equality, open tail, moving mass plateau or stop during the reversal could not confirm recovery. Both signs used the same arithmetic. |
| Can a partial recovery start another event? | The open state retains the original anchor. A sample nearer the anchor still belongs to the same event until the trend resumes. The established recurring abrupt emptying/refill branch has separate guards. |
| Is the source identifiable? | Reporting retains the source policy, mapped raw channel, units, provenance and gravity. Only inferred mass can use this allowance. Direct simulation mass retains strict direction validation. Direct volume and flow are separate reporting modes. |

### B. Confirmed weaknesses

- **Independent events accumulated indefinitely.** Eight 1 kg reversals each closed within 2 s, with another 2 s of forward work before the next reversal. The prior event scanner closed every event. Its route guard nevertheless rejected the series because 8 kg of summed opposition exceeded 2.10 kg of net working progress.
- **Force conversion affected an inclusive boundary.** Near 104.385 kg, conversion to force and back yielded 2.000000000000014 kg for a nominal 2 kg displacement. Direct comparison could reject the boundary. An arbitrarily small computed overshoot could also appear to confirm recovery.
- **Excel retained its export-time direction.** The previous helper embedded the selected sign. An initially mixed run could export a constant N/A formula, and its status and diagnostic cells were static. Mirroring or repairing the trace could therefore disagree with a fresh Python calculation.

### C. Improvements implemented

The classifier groups opposing increments by confirmed recovery and separation. It records the deepest event and the first unresolved event, including starting mass and time, peak time, elapsed duration, final signed displacement and recovery status. It also retains maximum observed duration and group opposition. This bounds metadata size on long runs. The hidden support sheet exposes sample-level anchors, latest recovery and opposing mass.

Eligible inferred-mass workbooks select the first observed direction from their live mass range and recompute the working rate, status and rejection reason. The diagnostic accompanying a valid rate identifies its detailed measurements as export-time evidence. A workbook exported with a structurally unavailable source or a different recurring-event model still requires regeneration after those inputs change.

### D. Final algorithm

1. Apply the existing source, mass, distance, clock, discontinuity and simulation-reset checks. Preserve the existing monotonic, direct-mass and recurring abrupt-event paths.
2. For ordinary inferred mass, use the sign of the first nonzero change as the candidate direction, `s`. A reversal must start directly after a moving interval in that direction. Retain the mass and timestamp at its anchor.
3. At each sample evaluate `s × (anchor mass − current mass)` in kg and `current time − anchor time` in seconds. Track the maximum opposing displacement. A stop, unchanged mass during the event, excessive displacement or excessive duration rejects the run. Partial recoveries keep the original anchor.
4. Confirm recovery only at an observed sample past the anchor in the original direction by more than the numerical mass margin. Equality and an open tail remain unresolved. No event timing is interpolated.
5. Accumulate opposing increments in the current group. A new group requires a confirmed recovery, **at least one full recovery horizon from that observed recovery to the next anchor**, and further mass progress beyond the recovery sample. Otherwise the opposing increments stay together. Full-run net advance in the candidate direction must exceed the **largest** group's opposition by the numerical mass margin. Every individual excursion still has to pass. There is no count limit.
6. Select the first continuous moving working segment. Retain stationary holds, moving plateau boundaries, the 1,000 m limit, shorter-segment denominator and existing endpoint interpolation. A contradictory or zero raw endpoint change on a run with accepted excursions withholds the rate. Full-route net and directional totals retain all original samples.

### E. Thresholds and uncertainty

| Quantity | Value and engineering basis |
|---|---|
| Physical opposing displacement | **2 kg**, inclusive, equivalent to 19.62 N at the configured 9.81 m/s². |
| Physical recovery horizon | **2 s**, inclusive, on the validated simulation clock. The same horizon supplies conservative evidence of separation after recovery. |
| Numerical comparison margins | **10⁻⁹ kg** and **10⁻⁹ s** cover binary conversion and Excel serialization at the tested scales, including 10,000 kg. |

Each physical limit allows its respective numerical margin. Recovery and new forward progress must exceed the mass margin. Separation requires at least the horizon minus the time margin. Consecutive increments retain their signs and accumulate even when individually smaller than the physical cap. The margins have no effect on endpoint arithmetic. All four constants are defined once in `agro_reporting.py` and imported by the Excel writer.

Reference traces supply scale and cadence, but lack calibrated force uncertainty and labelled transfer schedules. There is no independent basis for a tank-capacity percentage, unrestricted adaptive estimate, another allowance for direct mass or a per-client setting. Both physical limits and the separation interpretation remain provisional.

### F. Changed files

| File | Second-stage change |
|---|---|
| `src/vsm_postprocessing/agro_reporting.py` | Event evidence, physical and numerical comparisons, grouping, rejection causes. |
| `src/vsm_postprocessing/agro_excel_formulas.py` | Equivalent live state transitions, grouping, direction selection and diagnostic formulas. |
| `tests/test_payload_excursion_robustness.py` | Additional synthetic, private-workbook and opt-in desktop Excel tests. |
| `docs/CLIENT_QUICK_START.md` | Interpretation of separate and closely spaced reversals. |
| `CHANGELOG.md` | Unreleased change entry. |
| `docs/PAYLOAD_WORKING_DIRECTION.md` | Engineering decisions and validation evidence. |

The reviewed workbook is in `outputs/payload_direction_stage2/corrected/`. Local QA inputs, comparison snapshots, timing measurements and pytest reports are in its parent directory. The private original in Downloads and the first-stage corrected workbook are preserved.

### G. Synthetic regression

The matrix covers both signs, 100–10,000 kg starting mass, short and long runs, physical limits on either side of equality, conversion roundoff, irregular time, plateaus, staircase transfers, incomplete recovery and cumulative changes across partial recoveries. It checks group separation just below, at and above the boundary and preserves raw samples, the working kilometre and full-route net.

At 1, 2, 10 and 100 Hz, samples of the same resolved physical event support the same signed working rate. At 0.5 Hz its observed reversal and recovery span 4 s, which cannot establish recovery within 2 s. The coarse case remains unavailable. An event missed entirely between samples cannot be diagnosed from a monotonic recorded trace. Nonfinite, duplicated, backward, missing or discontinuous clocks retain the existing rejection. The synthetic vehicle and cadence results demonstrate algorithm behaviour only.

All **110 dedicated tests passed**, including the previous 47 and 63 additional cases. The three full-suite groups and the final dedicated rerun covered all 1,411 collected tests. Matching the test IDs and counting duplicates once gave **1,410 passed, 0 failed, 1 skipped**. The skip concerns a Diesel soil plot defined only for Electric and Hybrid. Two existing motor-curve fixture warnings concerned the number of same-speed checks. Four initial new assertions for malformed Diesel clocks expected a KPI result. Inspection confirmed that the Diesel loader raises a validation error earlier. The tests now verify both the loader's rejection and the KPI's clock guard.

### H. Real-data regression

All 11 CSV snapshots matched the first-stage baseline byte-for-byte, including 422 statistics, 116 profile KPIs, 340 derived channel arrays, the original mass series, reporting rows and working windows. These references include Electric, Hybrid and Diesel. The 17,418-sample Electrification reference workbook passed all 31 independent statistic comparisons.

The private 3,004-sample Diesel workbook again gave **−0.3814114365844443 kg/m** in C72, **−381.41143658444435 kg/km** in C73 and **−0.3633905859945781 kg/m** in C77. The private regression checks Python against stored workbook values using an absolute tolerance of 10⁻¹² in each cell's units and zero relative tolerance. This allows serialization roundoff well below displayed precision. Comparison with the rounded numbers in the request allows half a last quoted decimal place.

The working event opened at 2,996 s and 249.120285423 kg, peaked at 2,997 s with a 1.409785933 kg displacement and closed at 2,998 s. The closure sample was 0.029561672 kg below the pre-excursion mass. The workbook supplies the necessary time, distance and force. The unavailable original CSV prevents independent replay of the other 561 source channels.

### I. Excel and PowerPoint parity

Desktop Excel recalculated both workbook versions and validated edited inputs. A 2.5 kg displacement or 2.5 s recovery switched C72 to N/A with the corresponding reason. Restoring the inputs restored the rate. Outside formula support, cell values differed only in the two working-definition texts and the metadata evidence record. All 201,552 numeric cells on the Diesel data sheet and all 21 native chart definitions matched. The workbook scan found zero Excel error cells.

The synthetic desktop Excel parity test passed **45 cell checks across 17 recalculation stages**. It started with a rejected trace and covered both directions, physical boundaries, missing and duplicate timestamps, status and rejection reasons. The separate private-workbook edit test checked excessive duration, excessive displacement and restoration on the actual 3,004-sample trace.

Desktop PowerPoint opened the regenerated 11-slide Diesel deck and verified **−381.41 kg/km** on slide 3. All 11 slide XML parts matched the previous export.

### J. Computational performance

Python visits each opposing interval and its recovery once. Disjoint slices fill intervening state. Runtime and state storage are O(n). The three sample-aligned arrays use 24 bytes per sample on the tested 64-bit platform. Metadata size is bounded. The Excel writer replays the analysis once to seed cached helpers. Its live formulas use a fixed number of forward state columns, direct sample lookup and a fixed number of full-range guards.

| Samples | Recovered events | Previous event scan | Reviewed event scan |
|---:|---:|---:|---:|
| 10,001 | 1,250 | 3.7 ms | 12.4 ms |
| 100,001 | 12,500 | 58.6 ms | 211.6 ms |
| 1,000,001 | 125,000 | 425.4 ms | 1,595.2 ms |

These are medians from five interleaved executions on a dense synthetic trace under concurrent QA load. The reviewed scan includes grouping, sample-level caches and event diagnostics. Both versions agreed on every sample state. The client workbook grew from 3,366,036 to 3,538,988 bytes.

Three paired full exports under concurrent QA load gave median times of **12.67 s before and 16.10 s after** on Sergio's workbook-derived inputs (+3.43 s, about 27%). The unaffected Diesel reference measured **6.75 s before and 6.38 s after**. These measurements describe this machine and workload. The dense million-sample event scan was about 3.75 times slower and remained below 1.6 s.

### K. Remaining limitations

A genuine small and rapidly reversed transfer can produce the same mass and time samples as a force fluctuation. Distinguishing those causes requires independent transfer evidence. Separation near the time boundary depends on when the first unequivocal recovery sample was observed. Whole-run input discontinuity checks, direct-mass monotonicity and recurring-event eligibility continue to apply.

### L. Final release recommendation

**READY WITH MINOR LIMITATIONS.** The supported workflows passed regression, and Excel reproduced the Python decisions on the exercised traces. Release confidence applies to the preserved KPI and tested signal behaviour. The 2 kg, 2 s and separation criteria remain provisional pending independently labelled transfers and force-uncertainty data. Sergio's verification covers the exported channels, and benchmarks show additional processing time for excursion-heavy traces.

## First-stage engineering record

The following sections record the earlier fix, its original decision rules and its validation results. The second-stage review above defines current behaviour.

### A. Root cause

The 1.5.3 Diesel profile maps `HitchRear_Force_Z_VehicleCoordinates` in newtons to equivalent payload mass in kilograms using `-Fz / 9.81`. The working-rate code inspected all consecutive differences before selecting a working segment. For a run outside the existing recurring-event branch it required every difference to have the same sign or be zero. A single opposing increment anywhere in the run therefore suppressed the first-kilometre result. The Excel writer emitted `="N/A"` when Python could not select a window. On eligible runs it also guarded the live formula with strict full-run monotonicity.

The first-segment specification defines the measurement window. The production implementation also uses the full trace to decide whether there is an identifiable working direction. The correction retains both decisions, including the separate treatment of recurring abrupt emptying or replenishment.

### B. Implemented solution

Direct mass channels retain strict direction validation. For inferred mass that moves in both directions, the first nonzero change supplies a candidate direction. The net advance in that direction must exceed the sum of all opposing increments, both measured in kg. This conservative evidence rule rejects traces dominated by oscillation even when each individual excursion closes. It is an engineering choice pending confirmation with labelled cycles. Every reversal must also pass the following checks, including those after the first kilometre.

1. The immediately preceding interval must have advanced in the candidate direction while the vehicle travelled. Record the mass and simulation time at the start of the reversal.
2. Measure the opposite excursion from that fixed mass. Partial recoveries and additional small increments share the same starting point. Reject an excursion exceeding **2.0 kg** or **2.0 seconds**. Both limits are inclusive.
3. Require positive travel and changing mass throughout the excursion. Accept recovery only when an actual sample advances strictly past the recorded mass in the working direction. Ending the run at or inside the excursion leaves its direction unresolved.
4. Count accepted intervals as working travel. Keep the existing stationary holds, moving plateaus, discontinuity screens, clock checks, reset checks and interpolation. If the raw endpoint would give a contradictory sign or zero change for a window with accepted excursions, report the reason and withhold the rate.

The implementation applies the same checks to both signs. The limits are constants in `agro_reporting.py`. The hidden Excel helper records the excursion's starting sample and reevaluates cumulative excursion and elapsed time on edit. The adjacent working-interval formula uses the resulting classification. Original forces, masses and route rise/fall totals retain all samples. The working segment still uses its actual span, capped at 1,000 m, and evaluates the raw mass at the distance endpoint.

The existing jump guard uses 20 times the median nonzero absolute step when at least five such steps exist. It screens discontinuities and supplies no validated noise envelope. The new **provisional** cap of 2 kg corresponds to 19.62 N at the configured gravity. For scale, the median nonzero equivalent-mass steps are 1.417 kg in this workbook, 2.110 kg in the Cornwall Electric run and 2.466 kg in the 1 km Diesel reference. These are working changes. They provide scale only. All three have a median 1 s logging interval. A 2 s limit permits an out-and-back excursion on that cadence and applies the same elapsed-time limit to finer logs. Neither bound is a calibrated sensor uncertainty or a minimum physical transfer specification.

### C. Changed files

| File | Purpose |
|---|---|
| `src/vsm_postprocessing/agro_reporting.py` | Classify bounded inferred-mass excursions and qualify the working and legacy full-route diagnostics. |
| `src/vsm_postprocessing/agro_excel_formulas.py` | Generate equivalent live guards, interval flags, export detail and formula caches. |
| `tests/test_payload_working_direction.py` | Exercise both signs, physical boundaries, cumulative changes, working-window arithmetic, source validation and the private original workbook. |
| `docs/CLIENT_QUICK_START.md` | Explain working-rate interpretation and raw directional totals to report users. |
| `CHANGELOG.md` | Record the change under Unreleased. |
| `docs/PAYLOAD_WORKING_DIRECTION.md` | Record the calculation, evidence and limits of validation. |

The corrected workbook and local QA evidence are under `outputs/payload_rate_audit_dec03/`. The deliverable is the workbook in `corrected/`. The other files there are validation inputs, intermediate exports, scripts and comparison results. Existing changes on branch `main` predated this fix. The checkout and the supplied workbook both identify the application as 1.5.3. The Git baseline is `937c494` (tag `v1.5.2`).

### D. Sergio's workbook

The supplied workbook has SHA-256 `62e9635107d44ff465f4c2dfacf4e3679f5d21e9a3ac08939fda69323aaafd8e`. Its metadata identifies 608 original channels, of which 47 raw channels were exported. The Excel mass formula links to column AF on the Diesel data sheet and uses the reporting gravity of 9.81 m/s². The separate legacy channel with a different gravity was excluded from this calculation.

Across 3,004 samples there are 2,920 decreasing intervals, 82 unchanged intervals and one increasing interval. At 2,996 s and 10,332.9 m the mass was 249.120285423 kg. It rose to 250.530071356 kg one second later and fell to 249.090723751 kg at 2,998 s and 10,335.4 m. The 1.409785933 kg excursion recovered over 2.5 m and 2 s.

| Quantity | Original | Corrected |
|---|---:|---:|
| Initial and final equivalent payload | 3,998.654434251 / 242.649337411 kg | Same |
| Travelled distance | 10,336 m | Same |
| Statistics C72, first working km | N/A | **−0.381411436584444 kg/m** |
| Statistics C73, same window | N/A | **−381.411436584444 kg/km** |
| Statistics C77, full-route net | −0.363390585994578 kg/m | Same |
| Statistics C76, working volume | N/A | N/A, material density required |

The distance samples bracketing 1,000 m are 998.63 and 1,002.57 m. Linear interpolation between their original masses of 3,617.767584098 and 3,616.258919470 kg gives 3,617.242997666 kg. Subtracting the initial mass and dividing by 1,000 m reproduces C72. G72 now identifies the 0–1,000 m window and one recovered excursion.

### E. Regression validation

The 47 dedicated tests passed, including the supplied private workbook. Set `VSM_TEST_PAYLOAD_WORKBOOK` to the original XLSX path, or place the workbook in the private reference directory, to rerun that case. The tests also include an always-available synthetic reproduction of the four reported readings.

On the completed code, pytest collected 1,348 cases. Three isolated groups returned **1,347 passed, 0 failed, 0 errors, 1 skipped**. Their JUnit test IDs matched the complete collection exactly. The existing skipped Diesel test exercises soil plots defined only for Electric and Hybrid. Two existing motor-curve fixture warnings concern insufficient same-speed calibration points. The run used Python 3.11 and the supported Streamlit 1.49.1. An earlier run had one Streamlit AppTest exceed its three-second timeout. The same test passed individually and in the final suite with its original timeout. The intermediate suite running before the final oscillation guard was superseded and excluded from these totals.

The released 1.5.3 code reproduced the original failure when given the workbook's 47 exported raw channels. Its generated workbook matched every original ZIP part except core properties and the metadata worksheet, where the projected input has its own identity and channel inventory. The same projection through the corrected production Excel and PowerPoint entry points produced the signed working rate. The corrected copy preserves the supplied report's source metadata and records the workbook-only provenance of the correction.

Desktop Excel independently recalculated the original and corrected files. Outside the hidden formula-support sheet, recalculation changed only the two working rates, their summary cells, the density guidance and associated status and diagnostic text. All 201,550 cells numeric in both versions of the main worksheet matched exactly. All 21 native chart definitions matched byte-for-byte, as did the mapping, chart data and torque-map worksheet parts. The corrected workbook contained zero Excel error cells after recalculation. A separate native Excel edit test passed all 18 checks across both signs, including cumulative, unclosed, boundary and repeated excursions and the full-run progress criterion. On the incident workbook, extending recovery to 2.5 s or increasing the excursion to 2.5 kg each made C72 unavailable. Restoring each original input restored C72.

### F. Engineering impact

Before-and-after snapshots matched for all eight repository CSV references and three additional local exports (Cornwall Electric, UoL Electric 25% grade, and the Grape Harvester). Together these cover Electric, Hybrid and Diesel, 422 statistics, 116 profile KPIs and 340 derived channel arrays, as well as payload samples, working windows and reporting rows. Invalid inputs retained their original reasons. The projected incident report's Diesel PowerPoint contains 11 slides and shows **−381.41 kg/km** on slide 3. No configuration change is needed.

The separate 17,418-sample Electrification reference workbook passed all 31 configured cell comparisons. The historical 1,866-sample Gen80kW Hybrid workbook lacks the current profile's required distance and gradient channels. Both production versions rejected the full profile on the same dependencies. In a payload-only comparison, both kept the working rate unavailable, and all 31 available profile statistics matched.

Three interleaved pairs of full Excel exports per input gave median times of 8.70 s before and 8.41 s after for the unaffected 1 km Diesel reference. For the incident's 47-channel projection the medians were 15.36 s before and 15.36 s after. These were local wall-clock observations under concurrent QA load. The timing ranges overlapped. The corrected incident workbook grew from 3,052,221 to 3,366,036 bytes because the newly available KPI has live working-window helpers.

### G. Remaining engineering assumptions

The raw 608-channel CSV was unavailable. The workbook supplies the full time, distance and hitch-force series for this KPI. Channels omitted from the export, including any raw simulation reset signal, cannot be replayed independently. The original exporter reached the mixed-direction decision after its clock/reset checks passed.

A genuine small transfer that completes inside both limits can produce the same sampled pattern. A coarser clock can miss an excursion or fail to demonstrate recovery. Leading reversals, unresolved tails and plateaus during a reversal therefore remain conservative cases. Confirm both bounds against known transfer schedules across machines before treating them as general physical limits. The workbook establishes what the mapped force did. It cannot establish why the force changed.

### H. Release readiness

**READY WITH MINOR LIMITATIONS.** The client-visible failure is reproduced and corrected on the supplied data. Desktop Excel recalculation, the Diesel PowerPoint card, reference comparisons and the complete automated suite support the maintenance change. The raw CSV replay and cross-machine physical calibration remain open. The patch is unreleased, with the original version number, and no new client distribution was produced.

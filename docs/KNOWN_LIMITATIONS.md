# Known Limitations

Version 1.5.2 provides deterministic profile reporting for Electric, Hybrid and
Full Size Sprayer Diesel, subject to the following boundaries.

The 4 November motor-reporting release is validated with the real Electric 03
reference and its supplied motor curves. Latest motor-reporting acceptance with
real Hybrid data remains pending; synthetic Hybrid tests verify implementation
only. Earlier Caiman validation below does not establish that acceptance.
Motor curves must be entered for the current run. Missing inputs are not replaced
by synthetic defaults. PowerPoint motor brand/model fields are intentionally blank
and editable. Excel edits require report regeneration to refresh PowerPoint and
continuous-limit episode analysis.
Use a short extraction location for `VSM_Sergio_v1.5.2`; deeply nested paths plus
long VSM basenames can exceed the host's Windows path-length limit.

1. Current profiles follow the Diesel `_04` and Electric/Hybrid `_08` reporting layouts; original profiles remain explicit legacy options. Release checks use the updated Diesel `_07` CSV and Electric UoL `_04` CSV, including nonzero gearbox torque and Sergio-confirmed HV power. The available Caiman SP Hybrid reference and controlled integrations are validated, including generator activity and correct rejection of negative chemical contents. A newer client Hybrid export beyond this reference is not claimed as tested.
2. Optional source channels, including `Track_Height`, are exported only when present in the uploaded data.
3. The current automatic header/unit detection is validated against normal CSV/XLSX layouts. Unusual multi-sheet or multi-level-header exports may require explicit import settings.
4. Math channels are configured expressions, not a free-form graphical formula editor.
5. Plots are configuration-driven rather than a fully interactive chart designer.
6. Profile Excel reports use native editable scatter charts. PowerPoint and UI previews use deterministic PNG plots; legacy configurable report paths retain their own layout behavior.
7. PowerPoint report content is deterministic and template-driven. Manual annotations present in reference presentations are not automatically inferred.
8. `SETUP_VSM_TOOL.bat` performs an online first-time bootstrap when a validated Python 3.11.x runtime or Python packages are missing. The automatic runtime target is CPython 3.11.9 because it is the supported Python 3.11 Windows binary installer for this release. Company networks that block downloads may require manual Python installation or an offline wheelhouse prepared by the maintainer.
9. The release is not yet a fully standalone/offline Windows executable or MSI installer.
10. AI-assisted KPI/plot recommendations are not included in the deterministic release. If introduced later, AI must remain advisory and must not replace numerical calculations.

11. Diesel has the original Test_03 CSV validation and updated `_07` release
    validation, plus controlled boundary tests. D1/D2/D3 are implementation stages,
    not three independent field datasets.
12. Diesel rejects invalid/non-finite source data, resetting mass/distance counters,
    negative RPM/flow, and non-increasing time. Optional absence is allowed;
    current profiles explicitly mark invalid optional sources unavailable. Sampled integration estimates
    the continuous simulation and is not its internal integrator.
13. Diesel fuel mass and integrated volume are independent source measurements.
    No density, efficiency, cycle BSFC, fuel-per-distance or fuel-per-area metric
    is assumed. Composed duty cycles are outside the current Diesel profile.
    Auxiliary consumption, tyre losses and wheel power follow the configured
    Diesel template definitions. Signed torque/power and
    net energy retain overrun. Ordinary drive-cycle duration is last minus first time.
14. Optional road height and temperature availability depend on the uploaded
    source. Oil/water traces happen to be identical in the old Diesel CSV, but
    both are independently plotted. Missing temperature measurements are named
    on the current thermal slide; available temperature traces, including zeros,
    are retained. Other optional-only Diesel slides may be omitted when their
    plots are absent/all-zero. Display rounding does not alter underlying metrics.
15. Office rendering is checked with installed Windows Excel and PowerPoint,
    not every third-party viewer. Office is not required for normal generation.
16. Current profiles include live Excel integration/cumulative/statistic formulas.
    All applicable configured KPI Values have live dependency chains, with
    formula helpers and documented parameters on hidden Formula Support.
    Legacy visible MATH columns may retain Python values; KPI helpers preserve
    their original conventions. Regenerate after source changes to refresh all
    retained values, chart caches and PowerPoint. Excel and PowerPoint remain
    separate files; editing Excel does not update a prior PowerPoint.

17. Agro Capacity reports an observed maximum inferred load, not nominal tank
    capacity. Remaining chemical mass may be inferred from rear hitch force;
    this is not a certified direct mass measurement. Agro Discharge Rate uses
    net initial-minus-final mass / final cumulative km without density. Missing
    or nonphysical data shows N/A with a warning. Possible refills are warned
    about; no cumulative per-refill calculation is substituted. The separate
    legacy L/m diagnostic requires documented density or trusted volume/flow.
    Caiman's negative inferred contents invalidate its rate; no values are clamped.
18. Battery pack mass is optional manual engineering information for Electric
    and Hybrid. No pack mass is inferred from filenames, vehicle mass or capacity.
    Blank input shows N/A; supplied values are user-provided unless explicit
    confirmation/provenance is supplied. Diesel needs no battery pack input.
    Regenerate after changing source data or report inputs. The existing battery
    energy/SOC consistency warning remains valid.

Battery Autonomy uses measured energy at exactly 85% initial SOC. A known mixed
loading/unloading cycle requires interval mapping and currently yields N/A.
Unknown cycle scope is labelled. The 0.7 divisor reproduces the Househam
spreadsheet and its physical interpretation is unconfirmed. Hybrid uses net
stored-energy depletion including generator charging. A zero or increasing
energy balance gives N/A. For a positive balance, the high-sensitivity warning
flags an endpoint subtraction condition number of at least 1,000
((initial + final energy) / net depletion). This indicates at least three
decimal digits of relative sensitivity and assumes no sensor uncertainty.
Generation-time qualifications in Excel describe the imported trace. Regenerate
the reports after editing inputs to refresh those qualifications and PowerPoint.

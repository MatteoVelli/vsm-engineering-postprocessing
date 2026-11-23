# ASTAUTO VSM v1.5.2 release record

Released 23 November 2026 (Europe/Rome). The annotated Git tag is v1.5.2.

| Delivery | Verified identity |
|---|---|
| Current ZIP | `dist/Sergio_Request/VSM_Engineering_PostProcessing_v1.5.2_2026-11-23_Sergio_Ready.zip` |
| Size | 94,509,798 bytes |
| SHA-256 | `610032fcd5a13311c5415247dca4945ae960a356ecfa6b7ad68c4027b994fdd5` |
| Embedded manifest SHA-256 | `0b768ee3531933f89175d68f50b70a2b4e2f68a3da51dd7ed9b55e1fcafdd3f9` |
| Rollback ZIP | `dist/Archived_Client_Packages/2026-11-23_before_v1.5.2_delivery/VSM_Engineering_PostProcessing_v1.5.1_2026-11-23_Sergio_Ready.zip` |
| Rollback SHA-256 | `e4279c368b68d1be93163dcd41f3d77edaf36cded7cf3ed4ca7cbbbf5caa11e1` |

## Validation

The full regression suite passed 1,276 tests. One existing Diesel soil-plot case was skipped. All 126 client payload files were checked against the embedded manifest. The final ZIP is byte-identical to the clean-install candidate.

A fresh extraction on the Windows validation host bootstrapped the official app-local Python 3.11.9 runtime, installed dependencies and passed pip check and the application doctor. The setup batch wrapper completed. START_VSM_TOOL.bat returned HTTP 200 for both the application and its health endpoint. The Streamlit application also completed its test run. The doctor reports the expected optional example-source warning.

Seven Excel and PowerPoint report pairs were generated with the extracted application. Desktop Excel opened and recalculated every workbook. Desktop PowerPoint opened all seven decks and rendered slides 3 and 8. All workbook formulas and chart definitions matched v1.5.1. The existing KPI values and chart data were preserved. File metadata records the new version, source paths and generation time.

| Validation input | Autonomy on slides 3 and 8 |
|---|---:|
| Househam | 5.37 h |
| UoL | 4.44 h |
| Cornwall | 5.23 h |
| Caiman | N/A |
| Hybrid valid | 5.37 h |
| Hybrid sensitive | 18197.67 h |
| Diesel | Excluded |

Househam reproduced 5.372797952957385 h. The Caiman recording starts at 57.4% SOC. The high-sensitivity Hybrid fixture has near-zero net depletion and carries its warning above the cards. Unknown loading/unloading coverage is identified on both slides. The inherited manifest can list the configured Electric range metric when zero depletion makes that range unavailable. Autonomy is counted once per requested slide.

The package was built before the release commit. The manifest records the previous main commit as the build base and hashes each payload file. The v1.5.2 tag identifies the released source.

# ASTAUTO VSM v1.5.1 release record

The annotated Git tag `v1.5.1` identifies the source for Sergio's Windows distribution dated 2026-11-23 (Europe/Rome).

| Artifact | Identity |
| --- | --- |
| Approved ZIP | `VSM_Engineering_PostProcessing_v1.5.1_2026-11-23_Sergio_Ready.zip` |
| Size | 94,508,978 bytes |
| ZIP SHA-256 | `e4279c368b68d1be93163dcd41f3d77edaf36cded7cf3ed4ca7cbbbf5caa11e1` |
| Embedded release manifest SHA-256 | `a71736e3f6f85ce506196322ddbfd2d83bf4968ca6b6968bb61e5501073ed875` |
| Source base recorded at packaging | `561d60aec83499c4a48615eff5a94c37cbfe2aff` plus the validated working-tree changes |

## Client delivery

The current package to send is `dist/Sergio_Request/VSM_Engineering_PostProcessing_v1.5.1_2026-11-23_Sergio_Ready.zip`. Its installation guide, checksum, manifest and validation report are beside it. The annotated tag points to release commit `78d8df9e67cba275fd894f542cec703e0644b4c2`.

The previous v1.5.0 ZIP, its checksum and its original release records are preserved in `dist/Archived_Client_Packages/2026-11-23_before_v1.5.1_delivery/`. The rollback archive is `VSM_Engineering_PostProcessing_v1.5.0_20.11.26.zip`, SHA-256 `4830b666f23863c2510a69abf47c37948df9adcf483de17710f39a77771d63ce`.

## Build and validation

The approved archive predates the Git release commit. Its manifest inventories 126 payload files and records the builder hash and original build provenance. For source comparison, remove the archive's outer directory and the `Tool/` prefix. Map `README_SERGIO.txt` to `docs/SERGIO_CLIENT_README.md`. The builder generates the empty `Tool/outputs/.gitkeep` and the manifest. Compare binary resources byte for byte and account for Git's Windows line-ending conversion when comparing text blobs. A build from the release tag will record different Git provenance in its manifest. Use the ZIP hash above to identify the approved binary.

The distributed version supports Python 3.11. The Windows release check used a fresh installation and generated five Excel and PowerPoint report pairs. The original Househam NQ4 reference was 5.372797952957385 hours. The real Caiman Hybrid dataset started at 57.4% SOC and reported autonomy as unavailable. The validation suite at packaging recorded 1,275 passes and one existing skip for an Electric/Hybrid soil-plot case on the Diesel profile.

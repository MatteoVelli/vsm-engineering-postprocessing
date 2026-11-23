# ASTAUTO VSM v1.5.1 release record

The annotated Git tag `v1.5.1` identifies the source for Sergio's Windows distribution dated 2026-11-23 (Europe/Rome).

| Artifact | Identity |
| --- | --- |
| Approved ZIP | `VSM_Engineering_PostProcessing_v1.5.1_2026-11-23_Sergio_Ready.zip` |
| Size | 94,508,978 bytes |
| ZIP SHA-256 | `e4279c368b68d1be93163dcd41f3d77edaf36cded7cf3ed4ca7cbbbf5caa11e1` |
| Embedded release manifest SHA-256 | `a71736e3f6f85ce506196322ddbfd2d83bf4968ca6b6968bb61e5501073ed875` |
| Source base recorded at packaging | `561d60aec83499c4a48615eff5a94c37cbfe2aff` plus the validated working-tree changes |

The approved archive predates the Git release commit. Its manifest inventories 126 payload files and records the builder hash and original build provenance. For source comparison, remove the archive's outer directory and the `Tool/` prefix. Map `README_SERGIO.txt` to `docs/SERGIO_CLIENT_README.md`. The builder generates the empty `Tool/outputs/.gitkeep` and the manifest. Compare binary resources byte for byte and account for Git's Windows line-ending conversion when comparing text blobs. A build from the release tag will record different Git provenance in its manifest. Use the ZIP hash above to identify the approved binary.

The distributed version supports Python 3.11. The Windows release check used a fresh installation and generated five Excel and PowerPoint report pairs. The original Househam NQ4 reference was 5.372797952957385 hours. The real Caiman Hybrid dataset started at 57.4% SOC and reported autonomy as unavailable. The validation suite at packaging recorded 1,275 passes and one existing skip for an Electric/Hybrid soil-plot case on the Diesel profile.

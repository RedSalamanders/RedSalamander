# I71 real Recycle Bin quota and pane Skip

- Source commit `c78718935a059982d0aa18b5039e7e0ab443d4ca` on merged `main`
- Test-enabled x64 Release build receipt `c0f8663d67d4ba50890f0883def8e050127f0940ccb57e33a4ebaf688ae46865`
- Clean source snapshot `bc35208bc85b37976232a9795057eaa870c6cb1044508477894b35ba1f20adc6`
- RedSalamander executable SHA-256 `8ae3a95ce350641b9ef90192ad6bf705ae3e7e1643c948816ce4dea39325c6d4`
- Local provider SHA-256 `6f01dd1b6d5aa421c07ff942091bac2c8dcc26810ba2b5873bbe2582c308b1a5`

The replay used the disposable NTFS disk mounted at `R:\`. Its volume capacity was 134,082,560 bytes. The bin started empty and each probe used a fresh file. The driver read back the per-volume 1 MiB and 16 MiB settings with `NukeOnDelete=0`. Windows Shell and RedSalamander ran under the same unelevated account.

| Fixture | Windows Shell control | RedSalamander Local provider |
| --- | --- | --- |
| 32 KiB at 1 MiB | Recycled | Recycled with a committed receipt |
| 4 MiB at 1 MiB | Reported Recycle with pre-delete flags `0x282`. Removed the synthetic source without creating a bin entry. | Returned `0x80270037` with a known non-commit. The exact source path, file ID and SHA-256 stayed unchanged and the bin stayed empty. |
| 4 MiB at 16 MiB | Recycled | Recycled with a committed receipt |

For all four successful recycle probes, the driver checked the original path in the bin metadata and the payload's file ID and SHA-256. It purged only those verified entries and measured zero remaining entries.

At 1 MiB, the focused `Phase7_RecycleBinTestItemsPurged` pane case verified that the ordinary 4 MiB file was fully allocated. The pane showed one item-specific question for the oversized file. **Skip** retained the original with its file ID, size and test marker intact. The small sibling reached the bin with its exact ID and bytes and was purged. Setup, the pane case and cleanup passed with zero failures and zero skips. The 16 MiB run was the positive provider control.

The driver restored the volume's prior quota settings and detached the temporary disk. Both sandbox audits reported zero issues. The drive letter and disposable backing file were gone after cleanup.

## Retained artifacts

Host run `20261229T180117Z-62056-0b109eb7eb804582b01068b369630861`. NTFS run `20261229T180222Z-62056-e22801ac26874985ab78c8ed08b32cdc`. Raw artifacts are in the host run's `artifacts/i71-quota-disk` folder under `D:\RedSalamander.Perf\evidence\completed-runs`.

| Artifact | SHA-256 |
| --- | --- |
| `quota-result.json` | `ef023d5f5bad895851278dbb6d1ec188f6e679b9577ab8125644f83e553084e8` |
| `pane/results.json` | `7ffcb864888a72bc753625f826d417ef3fd9b4a698d2dcf6a8f723b7c7eeaaa2` |
| `pane/trace.txt` | `daac28844e362c95261ad3c096d4a160a5bd379e60e9e51d34af519ba68ad750` |
| `disk-audit.json` | `61719873aac3e1c0ada718e1b3ed8e01a388834926bc0c7b14dd326c8d27f485` |
| `host-audit.json` | `54315caf9c1e35e2daa8fcdef89e7f5d847f4066c71f20b6c302e546a565a135` |

Redirected SMB Recycle, the live SMB disconnect and Full qualification remain open. [I71 checklist](../../../../../Specs/Plans/WIP/FileOperations_ResidualsAndQualification_2026-12-25.md#open-qualification)

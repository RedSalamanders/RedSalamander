# I71 Tier 1 paired Explorer and SMB measurements

Base revision `46e481a11d2964d4e15ed97d308954bfc27c7ec2` (merged main after #573). The desktop comparison used test-enabled x64 Release receipt `06a7fdff6ef68b35ee57de0ad6c8403fa287c86df3e9cd80cf9338ad2acfa02c` from source snapshot `9baa0ec32aee8ca493dc5b8e54079a32086e7a8047b6aa6d7b578f9b8afcb2a8`. The working-tree change was confined to the SMB selection-shape self-test. The build had zero warnings and errors. The isolated desktop app used its own verified profile and the Local plugin from the receipt.

## Explorer comparison

Passed 36 trials on disposable `D:` NTFS trees under the same unelevated account. Each row uses fresh Explorer-first and Release-first fixtures. The measured interval starts at the operation key or Explorer Paste and ends at the first verified disk or refusal state. Openings, selection, and navigation precede that interval. Disk readback checked the file contents, expected source and destination inventories, applicable NTFS IDs, and leaf last-write times. The recorded interval includes UI dispatch, observed consent, and polling. It describes these two trials per surface.

| Operation | Explorer, ms in run order | RedSalamander, ms in run order | Result |
| --- | ---: | ---: | --- |
| Copy folder | 125 / 126 | 201 / 197 | Both kept the original. RedSalamander preserved the new folder's source date. Explorer assigned a current destination folder date. |
| Move folder | 133 / 110 | 220 / 242 | Both retired the source tree and kept the file ID and folder date. |
| Rename file | 202 / 228 | 333 / 352 | Both kept the file ID, bytes and last-write date. |
| Create Folder | 268 / 260 | 397 / 371 | Both created one empty folder with the same name. Explorer created the default name before ending its name editor. |
| Replace file | 429 / 366 | 352 / 319 | One Replace question on each surface. The source stayed and the destination matched its bytes and leaf date. |
| Merge folder | 103 / 144 | 255 / 237 | Both kept the destination sentinel and delivered the incoming leaf without a question. The destination folder last-write date advanced on both. |
| Recycle file | 111 / 56 | 249 / 286 | The original path cleared and the exact fixture appeared in Recycle. The driver restored that item to its owned fixture for byte/date verification and cleanup. |
| Permanent Delete, ordinary file | 248 / 298 | 505 / 536 | One confirmation per trial, followed by removal. |
| Permanent Delete, read-only file | 428 / 365 | 692 / 593 | Both retained the original. Explorer requested elevation, which the driver declined. RedSalamander reported **Access denied** after separate permanent Delete and read-only consents. |

For permanent Delete, `DELETE | READ_ATTRIBUTES` succeeded and adding `WRITE_ATTRIBUTES` returned Win32 `5`. The read-only originals retained their ID, content, timestamp and attributes. RedSalamander produced the same access refusal in both run orders, resolving the earlier indeterminate-result discrepancy for this fixture.

Every listed archive passed the sandbox audit. The Copy/Move and Rename/Create Folder archives also contain driver attempts that stopped during a later operation. The table uses the named passing trials. The initial Delete retry caught a sharing violation in the observer after the prompt had already shown Access denied. The final observer opened the preserved file with Delete sharing and verified the full disk result.

| Passing trials | Raw archive under `D:\RedSalamander.Perf\evidence\completed-runs` | Results SHA-256 |
| --- | --- | --- |
| Permanent Delete | `20261227T194644Z-28444-d8f4b4d805a94b67bd494e318f7e14e3` | `c535b2dfcec5a0ab55f9976e41a8a9a0a3cdf9600f5cc6da3aeaaa361ee9e59f` |
| Copy and Move | `20261227T194719Z-22092-9ebcf15704a04929ad8c46da961fa690` | `86a73a25f176644d80ce0dc766f80eb3da62863088d800103d46c1ff2c2dae04` |
| Rename and Create Folder | `20261227T194956Z-68848-ece27786b87248d090b750b004d1be07` | `1a1d3b81c7bb23b3ce653968912e7b2819e86ae7e9f9d78a9ae4f5643c3ca2fd` |
| Replace, Merge and Recycle | `20261227T195137Z-80904-6ec1e84c4d524b6194202a46fd0a1149` | `3a5854d85847623ab569434669395d99380c40c5311a5a4570e9fd8587a51c74` |

Each desktop archive includes the complete driver, its trace, and the results and audit under `artifacts/i71-desktop`.

## Equal-shape Copy on the registered SMB share

`FileOps_SelectionShapeSmb` passed in x64 Release with tests enabled, using receipt `458f9af1a687cfa77c9d8fb4ca50f09cb53534b09bf2cdf11baa9bfd87ddc9bf` from snapshot `4613dc5470a2a9e73b49c5b40c4e08efe0e0ab76cd99b0250c5df7dc8ac84a31`. The build had zero warnings and errors. The focused archive passed setup, the case, and teardown with zero failures, skips or audit issues. The repository verdict remains `NOT_EVALUATED`. The PR formatter subsequently adjusted alignment in the tested C++ file.

With `REDSALAMANDER_FILEOPS_COMPARE_SMB_SELECTION_ROUTES=1`, the case copied from local NTFS to disposable children of the registered SMB fixture `path.smb.primary`. Each transfer used eight 4 MiB files and one empty file at a four-worker budget. Each shape ran fresh in automatic → forced Bridge and forced Bridge → automatic order. All eight samples delivered exact bytes and inventories, preserved the originals, and reached four active transfers. The selected-leaf shape also exposed the final deterministic counts while running.

| Selection and requested route | Actual route | Elapsed, s | MiB/s | SMB-path client opens per sample |
| --- | --- | ---: | ---: | ---: |
| Folder, automatic | Native | 5.253 / 5.209 | 6.09 / 6.14 | 81 / 81 |
| Folder, forced Bridge | Bridge | 4.972 / 4.947 | 6.44 / 6.47 | 81 / 81 |
| Nine selected leaves, automatic | Bridge | 6.224 / 6.180 | 5.14 / 5.18 | 117 / 117 |
| Nine selected leaves, forced Bridge | Bridge | 6.281 / 6.246 | 5.09 / 5.12 | 117 / 117 |

The host recorded zero Bridge stage creates for Native folder Copy and nine for each Bridge sample. The initial paired run detected the automatic Bridge admission for selected leaves while asserting Native. Its archive retains the two failed route assertions and the correct file outcomes. The corrected probe verifies Native for the automatic folder baseline, verifies Bridge for forced runs, and records the admitted route for automatic selected leaves. The Native collision collector requires fixed-drive parents. Neither UNC nor an SMB-mapped drive meets that requirement. The collected Native SMB comparison stays open.

The open counts cover Windows kernel Create events initiated by the exact test process under the SMB fixture during the recorded transfer interval. They include file and directory create/open requests, including metadata opens. The count excludes fixture setup, readback and cleanup, and describes client operations at the kernel file layer. SMB2 packets, server-side requests and offload require separate evidence. The live collector calibrated two opens of an owned file, checked process ID before accessing the event payload, saved only fixture records, and ended with zero lost, unreadable or dropped events. The initial elevated calibration exposed out-of-process events despite the provider PID filter. That raw calibration trace was discarded before the run was archived.

| Evidence | Raw archive under `D:\RedSalamander.Perf\evidence\completed-runs` | SHA-256 |
| --- | --- | --- |
| Passed selection-shape case | `20261227T200139Z-47928-514ff948460a4948b7bbf69eae6d7940` | `fileops/results.json` `5a6a8f14333b8d00fdddcc8a97daed9896ae4e94c48c00de7ab6e173f49f01d4` |
| Timing and route witnesses | same run | `fileops/trace.txt` `9c20291642af099866608725432bb487b77cb2b095cd5b9ef77bad751253bc48` |
| Fixture-filtered opens | `20261227T195636Z-82384-9a8fe393c6a04f228bd62d379f51deb5` | `opens.json` `f8020a10b69ab81f3d59002e2685f82bb6b9f877160133ea9f32b71ab530e885` |
| Collector bounds and loss counts | same trace run | `capture.json` `5bad844961bcce8dc13bbc5aea11040bbb32c5aba14c2e70278ee6df7a93c9f0` |
| Initial paired route assertion | `20261227T194234Z-75544-3e84cfd56a2a4b32bce8e4bce7d89598` | `fileops/results.json` `d8ce4d2b9937eb28fbb6dfedf9049dd7fe6484969a02e4358d5d765309ea87b` |

The File Operations files sit below `artifacts/selftest/last_run`. Collector files sit below `artifacts/i71-smb-opens`. The recorded sample roots were absent when checked on the registered SMB share after both runs.

The regular case with the opt-in unset also passed on receipt `458f9af1a687cfa77c9d8fb4ca50f09cb53534b09bf2cdf11baa9bfd87ddc9bf`. Parallel Move kept the publication protected through one removal-only Retry, and the nested Move finished 13 files and six directories with verified content and directory dates. The archive is `20261227T200539Z-88924-0343ffcd600d47a7a7af31c60c4ec669`. Its `fileops/results.json` SHA-256 is `4f3dd352480c7d04ea16154b5c7b2292ec313c114b90bc8b6268b24cf2b470b7`. The run had zero failures, skips and sandbox audit issues.

## Weak-identity SMB rename and disconnect

`FileOps_SmbCorroboratedRenameProvider` passed on unchanged merged main using x64 Release receipt `7d98833b85dc2398c8ce9b2bd99084e5b1a191b224b151321d916e0bdf269793`. The fixture reached the corroborated route after exact binding returned `ERROR_NOT_SUPPORTED`. Its named cleanup saw one transient sharing violation and the fallback removed the disposable tree.

`FileOps_SmbMixedMove` passed on receipt `458f9af1a687cfa77c9d8fb4ca50f09cb53534b09bf2cdf11baa9bfd87ddc9bf`. On the registered UNC fixture it performed an actual server-backed rename and then injected the loss of the reply. The ordinary rename and each case-only hop produced one unknown receipt and one exact surviving payload. The worker attempted no retry or rollback. The two mixed-route Move cases also proved one stage, exact delivered bytes and absent originals. The attested-share branch requires a marked C-drive sandbox and attestation of the registered NAS export. That branch remained unavailable in this run.

| Scoped check | Raw archive under `D:\RedSalamander.Perf\evidence\completed-runs` | Results SHA-256 |
| --- | --- | --- |
| Corroborated Rename | `20261227T193144Z-30828-0cda9c420a6b45d28e958f74a0e328be` | `e5474736532fecbe28b3b16d67d19a2e8e34908923a2465d29a3b6b316ddb102` |
| Direct and case-only lost replies | `20261227T200355Z-69412-c6850f77929f46e59a2d66bcccb47cfc` | `a180f13192a8ec7cdb80265ffdc1823d4606347b2b11a0d4c58f32f0294257a5` |

Both focused archives had zero failures, reported skips and sandbox audit issues. The mixed-move fixture was absent on the share after teardown. The assertions for the lost replies are in `fileops/trace.txt` with SHA-256 `47d037c569544371b8de791ad85932be3d52d2e695ce0f7160b1b59741c9aab7`.

The live post-rename disconnect stays open. The registered test folder can host disposable I/O but a transport interruption to the NAS could affect other SMB work. The controlled replay leaves the connection up. Earlier mapped-drive fault-injection evidence remains linked from I71. Tier 2 and Full remain pending.

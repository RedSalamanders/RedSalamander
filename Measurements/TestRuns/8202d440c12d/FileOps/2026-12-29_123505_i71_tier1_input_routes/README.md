# I71 Tier 1 input and routing

The test-enabled x64 Release builds used `8202d440c12d6adbb95830dde5cb7eb1dd68b603`, the merged PR #583 revision. The later builds include the two focused self-test changes. All three builds completed with zero warnings and errors.

| Build | Receipt | Source snapshot | RedSalamander.exe SHA-256 | Local FileSystem.dll SHA-256 |
| --- | --- | --- | --- | --- |
| Merged main | `269d5c0e4d490eaece880ff79da96f22dd5b834e05a92f1123f7f4a699372ffe` | `5a4dab10ec1f2e4d3b70a3fb0814400034d0a9acc3e4a00465830075c3e94b4b` | `2efcc0d3ffbe29a1529a894044a113623ff86f2af08be857674bad050b73f151` | `8c35f82d7e185cb7530a60815293dc79f77eb4d78976eba04295b849044aa350` |
| First test assertions | `f89862964a79bee5eaef3ec1306854f395f3cb16c5ae8c90fb851c9382f6bf62` | `c526378e67a3e39bf8742ffe912e2123bd8b1c67d3a769af2d76d74b2170c467` | `f330a4a402f230c72d7bec498b95e318f595a1a7fd933529ee42a9c506e968d3` | `a2b1cd9419903bb95740acbd0ab48cbf8820abdc9bc2bcfbede1d67b5ec00cbb` |
| Final test assertions | `b69b2f08f373ed5f45ee459acf03222becac6a4c7494e8b328183765c747358d` | `b9465717fb8673d493cc614815aac01c2b336940b066b8683d09ae730f8869e8` | `760cb00daea35cbae45edc295d8a555f7774b307b917f20e10790404bd4321f1` | `d781dcdadf002601bb7601eb03d4b719fe1823b5036b0a285c9475256c25f1b0` |

## Merged-main pane input and localization

The three pane input cases passed using the desktop lease. They covered selection retention on the first inactive-pane press, modifier behavior, drag selection and double-click navigation. The initial selection replay timed out during foreground handoff before the case body. Its exact retry passed. All sandbox audits were clean.

| Case or check | Outcome | Run ID | Native result or output SHA-256 |
| --- | --- | --- | --- |
| `cmd_pane_folderView_activation_press_keeps_selection` | Foreground handoff failed before assertions | `20261229T123801Z-60928-9418fab3444646cfbc0392d1b6653a49` | `c564712fa2a4e7a4c92e392623bfc52cf0ff4be9bd4e072a604f68834e5a2451` |
| `cmd_pane_folderView_activation_press_modifiers` | Passed | `20261229T123855Z-53932-a58f5b95aa8f452c970c1ab7d0dd7eab` | `9107fddb4c2047debad4e48bc0db3b86cb8135033bd1c331b545df9f63318080` |
| `cmd_pane_folderView_activation_press_drag_and_double_click` | Passed | `20261229T123947Z-60540-1a9310e3dda54f2b9311d16e66e07f82` | `65b2d78647fb78f4d26929df0699b755ab54c12bf331a06718b1dd5d9bd3f049` |
| `cmd_pane_folderView_activation_press_keeps_selection` | Passed on retry | `20261229T124225Z-56228-03cbd4c062584f13b78ab4c820b0a188` | `325ceb8e7c33b1596f670c53285817738b8e4ca83ae46fc9a6a7bb77ef57b0ce` |
| `standalone.localization` | Passed | `20261229T124040Z-63828-d58f021502254b7ca4469cd18c52e12e` | `9b44a409cf9c7b55fdbc6cf3126cffe593c5352b5051680bed2075346ed1b6df` |

The localization suite covered satellite loading, fallback, resource revision and cardinal forms. A static scan of `IDS_FILEOPS_*` and `IDS_FMT_FILEOPS_*` found 501 localized strings with matching positional format arguments in all four satellites. The other seven format skeletons are documented as embedded-only in the resource inventory. Human prompt and wording reviews remain open for `cs-CZ`, `fr-FR`, `ja-JP` and `sk-SK`.

## Final x64 Release routes

- Same-folder Paste Copy kept `alpha.txt` and `beta.txt` and created only `alpha (2).txt` with the original bytes. Same-folder Paste Move produced the `E_INVALIDARG` pane refusal before admitting a task. It preserved the exact file names and bytes, clipboard sequence, source path and Move effect. The first test assertion timed out waiting for a task completion. Its trace shows `SameFolderMove` validation refused the request before admission. The corrected test checks the refusal at that boundary.
- On the owned Windows SMB 3.1 loopback, the deeper Native Copy collision asked once before any of the 64 independent files finished. At the question, the deferred, collected, Bridge directory enumeration and Bridge stage counts were zero. Replace finished with **65 copied**, matching file bytes and conflict timestamps, a 131-file fixture inventory and zero private artifacts. The direct-child Native and deeper Bridge controls each finished all 64 independent files before showing their collected question.
- Local repeated Copy and cross-volume repeated Move gave both commands separate task IDs. In each, the second waited behind the first publication. After release, the second Copy reported Exists and recorded Skip. The second Move reported the first task's already-removed source as missing. Both checks verified the published bytes and unchanged sentinel. The cross-volume Move audit was clean on both volumes.
- The Local-to-loopback SMB Copy qualified two different Local provider roots and verified the published bytes through the native route.

| Exact case | Outcome | Run ID | Native result SHA-256 | Trace SHA-256 |
| --- | --- | --- | --- | --- |
| `cmd_pane_clipboardPaste_uses_preferred_move_effect` | Initial test assertion failed | `20261229T125236Z-43620-69e8665fe95340dbab301a31061c6a96` | `0e78a83ae604587bb26ec9efd47943fff266ebbd3848a773ac77fa95f0918718` | `9044123a8d48f9f1c7fc2ff033692b02f7c17690232c51c90ccb09a9f5a8ca61` |
| `cmd_pane_clipboardPaste_uses_preferred_move_effect` | Passed | `20261229T130500Z-53444-b9661909c70149069a38129d7d47d9be` | `5dd0497a3de816af8cf9dab2b28ae399cbb97044ed395871cc4141abcd5f05f4` | `4cab76e38f271e0892ad4c9767f1dc837a6e8b33940e55fbfb2ba47211627873` |
| `FileOps_SmbBridgeNestedCopy` | Passed | `20261229T130506Z-53444-7e88a0d9d6334466ae1512956480b84f` | `69225d13c899f206b99d827fed1560bbe2c9e91fe02992a9f11ae0a280609ad1` | `82f1e04c59576f44f2dc73ef957d5a7688534080c63ef960388eedb64db7dac1` |
| `FileOps_RepeatedNonClipboardCopyStorage` | Passed | `20261229T130519Z-53444-11c7d11d88104bc9ba8983d2ba390539` | `c869e4377618d521fa75867fb26487553f258a292bd125f35089399ec8153d96` | `49546e9d1a29027709fbb76674c9ebb34ff58134047ccae68d3e394f719dfe66` |
| `FileOps_RepeatedNonClipboardMoveStorage` | Passed | `20261229T130521Z-53444-83a0dce83733410ca668ee29bf896e6d` | `8e6d151167f48487039ced1b75c05586b1584a05302355eff78aec6017fe2104` | `390eed91d7b8ec6335228a21a5dffe2bf177581d9280b94667825780df817e09` |
| `FileOps_CrossRootLocalCopy` | Passed | `20261229T130524Z-53444-ad32fcf16d8e4efbacb5ce7d1cb25620` | `c459b0be50f1731d717ac7f8b5fba640ffb6e8c93d50e2265e5208586c011a9d` | `379f9be562644125c0ca9bdd795643df57085b5c755425cc90b3e36ece620921` |

All five final cases exited successfully with zero skips and clean sandbox audits. Raw results, receipts, traces and driver records are under `D:\RedSalamander.Perf\evidence\completed-runs`.

## Recycle fixture availability

The owned 128 MiB NTFS image mounted under its marked run with 121,724,928 bytes free. The Shell query returned `S_OK`, zero items and zero bytes for the mount path, the volume GUID and the D: host volume. This gave no independent bin witness, so the probe stopped before submitting an item to Recycle. The image detached cleanly and the sandbox audit was clean. [Windows Shell bin query](https://learn.microsoft.com/en-us/windows/win32/api/shellapi/nf-shellapi-shqueryrecyclebinw)

Fixture run `20261229T123505Z-45676-31c4ab6da82147a29b1a188e2e088978`. Probe JSON SHA-256 `bed5667e803ef80b683dce0b2452b14bf307081abded0f325d70afc2d41602a2`.

The real Windows bin quota and redirected Recycle still need isolated fixtures. Wider Tier 1 routes, human translation reviews and the live weak-identity SMB disconnect remain open. Provider checks are pending Tier 1. This was focused x64 Release validation. [I71 checklist](../../../../../Specs/Plans/WIP/FileOperations_ResidualsAndQualification_2026-12-25.md)

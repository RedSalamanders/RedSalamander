# I71 Tier 1 follow-up on merged x64 Release

The test-enabled x64 Release build from `dfad78153d8be8bbff8925248080c5791dbd4ab2` completed with zero warnings and errors. The evidence uses build receipt `5859e62e1f54a58fec28c337120fb59545321c098b441c658e4c7214b36e95c1` and source snapshot `cafb3dba3c8d0f927ef9707efda65ca31d9d139a0f95e6ba8ec866fdcb88ace2`. The receipt file's SHA-256 is `09fb169b69ef029fa526f85ff48c3129265ee67305791e1c228041fa1df2267c`. The executable's SHA-256 is `7d4f9857082ea5365af46ca156bf40122a1002624af2b8a99ab01f2d1a641812`.

Raw archives are under `D:\RedSalamander.Perf\evidence\completed-runs`. Each focused harness run validated the same exact receipt. The runner reports the overall qualification gate as `NOT_EVALUATED` for focused filters. Each result here comes from the case report and its disk audit.

## Storage, conflict collection, and archives

All 11 requested filters passed with zero reported case skips, failures or sandbox audit issues. The storage batch archive is `20261227T223204Z-71320-6369fb52e869413da24293d8968f63c8`. Its `artifacts/i71-tier1-batch/replays.json` SHA-256 is `295c8378dae7841123a499b8211a3804ffdae076256f7c1321249fa7632ca0ec`.

With both collection opt-ins enabled, the 10,000-file tasks each delivered 9,990 independent files before showing one question. The one matching Skip preserved all ten conflicting occupants. These are elapsed times to the harness's first question and include the independent transfer work.

| Shape | Verify off | Verify on |
| --- | ---: | ---: |
| Folder Copy | 17.730 s | 63.021 s |
| Selected Copy | 47.166 s | 240.408 s |
| Selected Managed Move | 107.065 s | 179.279 s |

The additional four-worker Native folder Copy reached the question at 14.140 s with the same counts. Across all 12 rotating 512-file comparison samples, inventories and bytes matched. With ten collisions, collected Native and Bridge delivered 502 independent files before asking. Inline Native asked before delivering the first independent file.

The collected Copy cases exercised the record and memory caps, one matching Skip for 2,000 conflicts, a preset Skip with zero prompts, fresh inspection after a same-size and same-time replacement of an occupant, and Retry after releasing locks. All twelve staged replacement Retry cases passed. The cases covered both folder and selected Copy, a destination or source changed while Retry waited, repeated injected disk-full, recovery, Cancel, and unknown or contradictory cleanup results. The trace SHA-256 is `dee2ca16685ac56db846b96d1b40b5b372bea0e36c77758015a5c61be5a297ef`. The real disk-full Copy remains paused.

The NTFS Change Attributes replay verified cancellation after the first change, a quiet no-op, and a failed read-only restoration. The failed restoration produced one access-denied warning for the exact file and preserved its base bytes. The ZIP round trip and extraction guards verified disk outputs. Batch Rename admission stayed cancellable and the Drop contract exercised integrity guards.

| Filter | Result | Run ID | Native results SHA-256 |
| --- | --- | --- | --- |
| `FileOps_CollectedCollisions` | Passed | `20261227T223206Z-80172-877c1662a3bc40018d141d00452ac3fe` | `78f8003c1e8c6b4fe828415a410cc8b0637a274af40086b04df8bc3e31bf69ff` |
| `FileOps_SelectionShapeLocal` | Passed | `20261227T225008Z-70052-7f8efc2c017446e799116c336ce91888` | `226c564fa71a5abf68de6f700928b6918e7d33266cbf83e493aca985fa1eb6ee` |
| `FileOps_CrossVolumeMoveMetadataDenied` | Passed | `20261227T225136Z-63048-c3253faae2ac4cd49dad524566680c72` | `20e4659f7b8b564ce028d1d41b01570dd7954da1a76307d83549247c2a7ed324` |
| `FileOps_IdentityInterlockWaiting` | Passed | `20261227T225243Z-62128-46d4ff4ce94144b689f1622c3712bff7` | `f12ba3e4ad212b5a74c5d2580e67592baae5a1f67ffbd24ac9cec469e71f4966` |
| `FileOps_ChangeAttributesOutcomes` | Passed | `20261227T225424Z-52376-e253891e157545cf84a33244b56c8320` | `39f057a7b72040391e2e629e11dee0dd08b1db95a243e211a6a2b3d2d9da021a` |
| `FileOps_RepeatDecisionContracts` | Passed | `20261227T225539Z-82488-610df07582c84ce89efdcc7faa427f91` | `9584ea7f72361ca2472de7698ba8694140aacb1486b73c52e162b11f3d6da660` |
| `FileOps_ReviewRemediationContracts` | Passed | `20261227T225709Z-48904-97fe0a99fda24505a9908f5039f4c949` | `1d6518b0c1ad26ad73fb87b1640c169a20a32f7c2461c2fce317d1147083aa67` |
| `cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation` | Passed | `20261227T230020Z-25156-aec3ba190c254648bb0deaf8229bb2f5` | `c58d2130abb5f6fb93fab86a9066f7c72558f6ea0d0deaf3fe9f70c0b343fce9` |
| `cmd_guarded_output_and_unpack_policy_contracts` | Passed | `20261227T230122Z-11912-aa556bc51fad4c29a6d7c0ec822c7573` | `47216b1afb45d4c397c96fee921cad503f2ebd73c0069d5417de37be1fef24bf` |
| `cmd_pane_batchRename_admission_worker_owned_cancellable` | Passed | `20261227T230338Z-26396-8f8af390ca92430b8a7e588a47164ed6` | `6882ae513ee0a19bda406b5393ba3b56d141b662a50efdc4657e142ba105f23c` |
| `folderView_drop_integrity_guards` | Passed | `20261227T230538Z-57884-5807d1591ce24602b6b563ac2d66c062` | `8e501669a3019e5d3673f7e0f76b26db003d761c2950f14e5dad27e7b10c235c` |

## Desktop and admission witnesses

The desktop batch `20261227T231317Z-77900-5bfdf578e097472cad61abb9131f0011` had 15 passing filters and two foreground handoffs blocked by PowerToys Mouse Without Borders. Every run and the batch had zero sandbox audit issues. Its `artifacts/i71-tier1-batch/replays.json` SHA-256 is `00588615800889ba62bd57c63ae0f68e5ade554de0eb419ff9b0a5b573a9f0d2`.

The same-volume and cross-volume folder Move trials checked A–C. A preserved both conflicting files and delivered nine children. B retained the failed original, delivered eight, and kept the skip separate. C witnessed the delivered child with the original present, absent or replaced after an uncertain removal. The Keep Both race published `report (3).txt` on both volume shapes and recorded that exact path in the completion receipt and card. The [paired Explorer Delete measurement](../../../46e481a11d29/FileOps/2026-12-27_194644_i71_tier1_explorer_smb_pairs/README.md#explorer-comparison) recorded the ACL probe that denied attribute writes and the intentional difference in elevation behavior.

Compatible metadata consent used actual NTFS streams and injected destination limitations. One matching consent covered 50 files losing only Mark of the Web. The next file, which would also lose a named stream, required a new decision. The replay checked preservation and unexpected loss, hydration cancellation before content was read, and NTFS extended-attribute preservation on both Native and verified Bridge Copy.

The Local mounted archive export case checked ZIP, 7z and multipart RAR with nested paths. The actual clipboard Paste used the Move effect and the source-removal pane focused the next surviving item. The mocked case-sensitive inspection preserved distinct path identities. Confirmation and routine versus With Options commands, completed-task navigation, and Preferences Apply and Cancel passed.

The command admission baseline completed 378 admissions, with 126 cache primes and 252 measured samples at 1, 128 and 4,096 selected roots across Local, alternate-volume and loopback routes. Each measured sample preserved the complete inventory and bytes after canceling before work. The app caused zero foreground transitions. The baseline trace SHA-256 is `daabe59eab7c9742d82a7b5e9229787adae3db087dacc4b5713d5c7ff4dbf294`. The stock mounted-volume leg was unavailable in the unelevated run. Pooled whole-command p95 across the measured routes was 1.689 ms at one root, 76.348 ms at 128 roots, and 2,389.810 ms at 4,096 roots, with 84 measured samples for each size. These durations include full admission and topology work.

| Filter | Result | Run ID | Native results SHA-256 |
| --- | --- | --- | --- |
| `FileOpsFamily_ClearflowPhase01_DirectoryMerge` | Passed | `20261227T231319Z-85228-e812903752414917b0ca43b8113b4cd9` | `e0328ef1ee637b7284428201ce3687f2092571b56c54ca41b50785d67b5713fa` |
| `FileOpsFamily_Notes` | Passed | `20261227T231411Z-83952-356b868758084fafab9d94f5fafa6d0d` | `f3470fda80ae31893956cca6da426e899ca88d40dc2bbc3026e09e3d76d99bd3` |
| `Phase10_MetadataPreservationAndSourceRetention` | Passed | `20261227T231504Z-71400-2803428d32da4ae2bf1e593f266de39f` | `5937c1cf04ecdf55fa4861c481f38b81f046bfdd3edcc6dad6cdc5e3f72eec74` |
| `FileOps_QueuedAdmissionContracts` | Passed | `20261227T231555Z-52940-0be4f4a6373e40f0a136f744e46d6ca7` | `c6f97b832dba4818afcac382d943695165f2723b80d3b420c5a654d30991bff5` |
| `FileOpsFamily_DecisionMirror` | Passed | `20261227T231700Z-78864-f7285e237ab04ad49565baf8a3e683e4` | `019b65ecf698ac853e19596975866daef815eb594f0a29c1db92814b0398ca15` |
| `FileOpsFamily_ClearflowPhase04_Security` | Passed | `20261227T231838Z-48000-9b909d2ae7d7415385468309267c5d20` | `2cd0439dc535f37d8e65cab5a449ebce8bbe33449414c443bb5afe8406c0a046` |
| `FileOps_ArchiveNestedCopyLocal` | Passed | `20261227T231929Z-61876-4bed646f5a6c43b38f058b1c87a7a6d7` | `958ea485d3675b7fd5331b6dc48469571e1fddfe6921fb35bf2cb6f5fe078630` |
| `cmd_pane_clipboardPaste_uses_preferred_move_effect` | Passed | `20261227T232019Z-14128-f97b5e1d26c94de89a47f6df7a74efda` | `60cedcee77d86097b9f0007e4fcfcc2155660a21b25a59d873eb83be870cbd35` |
| `cmd_pane_fileops_move_removal_focus_selects_next_survivor` | Passed | `20261227T232110Z-79116-c6d4cf229f604026a75b7a5dca78b7f8` | `028044a1388e686c704c94cfd611fa78136cae17efe0c10d2b8446c7609b3f07` |
| `cmd_pane_fileops_conflict_remote_case_sensitive_nested_inspection` | Passed | `20261227T232334Z-19260-70bfb38da6b54996a3a69803669c3c57` | `ca71c639d449ef5010e4f71230b8acca463d1a4adfdda406df3c2f9640c5a56a` |
| `cmd_pane_fileops_confirmation_provider_paths` | Passed | `20261227T232605Z-77160-dc70901f5739415ba01b691c0129aa25` | `9e59af78de032db03e5f6a6c2e93c223fb329544d473ac461c20c3a0c29f3c73` |
| `cmd_pane_fileops_routine_and_with_options_commands` | Passed | `20261227T232753Z-48324-640ee44a6ba04ad9bc307be1e76b95ee` | `d1420d0d3d3771724ed46c589915528bc06361e8b1d86b27b229142607dfd95e` |
| `cmd_pane_fileops_completed_group_and_navigation` | Passed | `20261227T232957Z-79856-e7adf60e97144484a63275d2fa12f268` | `9fd057cf0cea5d5fc6cef3174e1f0ef3922c0d4124bc904dfe7316c20f0ed3db` |
| `cmd_preferences_dialog_confirmation_apply_cancel` | Passed | `20261227T233104Z-79028-dd7a6e8a82e243aeb04e51b0509771c4` | `4b232f2d7966a224ed818f22e9d9a0036a891f4b34016f113f7d12b565c2eca6` |
| `cmd_pane_changeCase_task_payload_truth` | Foreground blocked | `20261227T233308Z-84336-c5c1a31e29064078a6b77fea2be744f4` | `2d1a779b7e8c17634487ba4e0f3ff095ebcc8a262f02e45950c8e1d897796796` |
| `cmd_pane_createDirectory_prompt_enter_and_escape_route_ok` | Foreground blocked | `20261227T233443Z-76860-b167bff86bbb4964bd04cdf679f96611` | `cbd3ae31d6b4913bdb255a44ccf163f132abb89bd67572e69257aedc7d52c146` |
| `FileOps_AdmissionBaseline` | Passed | `20261227T233551Z-67644-d8e296b174f74ec6a8ac4e43ed8e6187` | `5a60b647eea8e5343862eea7f3ce19a0ee5bbcd86bb1a9caa2139eb257cc34d6` |

## Owned filesystem volumes

An elevated provisioner created three disposable VHDX images in the marked test root and mounted them by folder. RedSalamander ran unelevated. The fixture preflight independently verified that the ordinary account could create, read and remove its own sentinel on all three filesystems. The helper detached and removed each image with zero cleanup errors and the run audit reported zero issues.

The first driver run (`20261227T230635Z-72564-c2319cac43704d09b9f96f6b90c5eb4f`) lost foreground after the NTFS Move returned a failure. The improved observer (`20261227T230926Z-59940-e790d284ccae4ddc9a5ee18113570786`) captured the documented linked-ancestor refusal in Issues. The folder mount is a Windows reparse point. This Move path uses the no-follow ancestry guard. Admission evidence and an executed Move through a linked ancestor have separate acceptance conditions in the [transfer contract](../../../../../Specs/FileSystem/FileSystem_FileOperations.md).

FAT32 reported the per-file limit for a 4,294,967,296-byte input, kept its original with the same SHA-256, copied the independent sibling, and left no partial output. The exFAT task showed **2 copied** and produced both entries, including a 4,294,967,296-byte output. The observer had expected a different completion label and timed out before it compared hashes. The result archive's `Volumes-results.json` SHA-256 is `e1e45c792575bce01c9add04d8c2737f9a0807614b7eae5394c6dbb5b2cc68ae`. Keep the exFAT readback and the owned NTFS admission leg open until their replay completes.

## Static localization

All 12 automated resource contracts passed, including satellite coverage and positional placeholders. The run `20261227T224551Z-66536-b6524922aa3c49b5bff522aa856a1200` had zero sandbox audit issues. Its `artifacts/i71-localization/results.json` SHA-256 is `f7cb4062cd65ae5844fd9dce0bc08c611a04e0528890655ce335dd0148f41f18`. The four human translation reviews remain open.

## Focused harness follow-up

The same product revision was rebuilt with the test-only harness changes. The test-enabled x64 Release build finished with zero warnings and errors. Its receipt is `8f8fa5667d7e5c4265849d4094a6c436d07466b4531a30fd32019b7b3c7ee4f1`, source snapshot `382cbfb45e0cc91734979acada2447e7d318ff03e73aa9544981e8642f517fa8`. The receipt file's SHA-256 is `29521b6e555a7fb8e7072572af1ff8a9a398d24c7d114c589c989240e7e78efe`. The executable's SHA-256 is `40857dbb16b58cf998b5d4ff9502d0772ca7592fe58756e6749e9e1e846f13e7`.

Change Case task transport passed with the no-activation guard. The original foreground rejection remains in the merged-revision evidence. The clipboard-admission case passed its readiness, failed-clear, cancellation and retained-action assertions. The mounted ZIP, 7z and multipart RAR export case passed through the owned loopback SMB alias.

Collected Native Copy used four workers on Local NTFS with 100 occupied names. Both trials showed one question, copied every independent file before it, and preserved the original and occupant bytes. The start column is the first observation of a designated independent destination, sampled by the harness. The question and completion columns are measured from admission. The trace SHA-256 is `a5317d6808ae28eefdb912999cd8900941a9371548c3572a1e30fe613d6ef4fb`.

| Files | Independent before question | Skipped | First observed, ms | Question, ms | Completion, ms |
| ---: | ---: | ---: | ---: | ---: | ---: |
| 1,000 | 900 | 100 | 48.708 | 1,779.432 | 1,821.400 |
| 10,000 | 9,900 | 100 | 31.823 | 17,038.547 | 17,222.334 |

The 500-collision policy run applied the same-size-and-date Skip rule to 497 pairs and asked separately for each of the three changed comparisons. It kept the 500 originals and 500 occupants byte-exact. The trace SHA-256 is `2f705ffa594525754e9b2b0cc3ee27b2a474f3eafe9796fdab4272c405b111f2`.

The eight focused test-plan and source-contract checks passed. Archive `20261227T235100Z-44688-08e9ff0d76674eb187acc5310f016dfd` has zero audit issues and `artifacts/i71-harness-contracts/results.json` SHA-256 `1ae664d041ce30e1e731d4a4ee55a9f73ffab05f8a8b58a678c634c6b1e7d3c4`.

The focused admission run made 126 admissions at 1,024 selected roots, including 42 cache primes and 84 measured samples. Whole-command p95 across Local, alternate-volume and loopback routes was 559.245 ms, with a range of 81.289 to 1,131.673 ms. Every measured sample preserved the inventory and contents after Cancel. The guard observed zero app foreground transitions or cursor and input changes. The trace SHA-256 is `913205deb2ce4506e1b06ab3397d92127fac3fca2030632aee905671441fe0a0`. The policy-selection and ready-question p95 checks remain open.

All six filters passed on the harness build. The batch `20261227T235955Z-64956-d8ecf5227c9645c3a04566df4f4b6f98` had zero sandbox audit issues. Its `artifacts/i71-tier1-batch/replays.json` SHA-256 is `d472929564614f968f1fb8cdc0d6ddccb8dc858318cedf3deb74d0991bf9bb8c`.

| Filter | Result | Run ID | Native results SHA-256 |
| --- | --- | --- | --- |
| `cmd_pane_changeCase_task_payload_truth` | Passed | `20261227T235957Z-88944-4b9a2b2388fc473593bde59dfd0feab2` | `fbd546c43b0589ca05b811525156191744efd150a8bd9633c5b9c65962c46c49` |
| `FileOps_CollectedCollisions` | Passed | `20261228T000052Z-63100-4c4cdbabfaf64a2bab403c7158e2774c` | `164466d8253a8e97f818739e881e36a25da4f1c06d06cfddf78f0a7108246a97` |
| `FileOps_ReviewRemediationContracts` | Passed | `20261228T000337Z-67580-40eab83e2b3b4a159243a6e9f48336f6` | `d41813dd7e2f691ca0a440416f087a44018a03124951fe4f1ae183e84d8cc4c5` |
| `Phase10_ClipboardAdmissionAndRetainedActions` | Passed | `20261228T000616Z-18184-2e042ac0acd34d47a803351450151589` | `99388b20cd9457c3f954fc84ae01c15a116a593a86b319658d82d720952594da` |
| `FileOps_ArchiveNestedCopyUnc` | Passed | `20261228T000705Z-66916-e12ae4aaab494e829d49a543d722541c` | `bae69b3308b794f75d14a6df822108d7f48d9f8814e3ae31332b84b1b1077718` |
| `FileOps_AdmissionBaseline` | Passed | `20261228T000754Z-85020-a9dacb718b174ca2b0c26108f33a1f9e` | `f1480d5db2d9039eedc715e34995589aa522510b97b40db928f26c729c61bc8e` |

### Foreground retry

The approved desktop retry reached New Folder, Find, Compare and Viewer on the harness build. Windows declined the foreground handoff before each case body ran. New Folder had previously been blocked with Mouse Without Borders in the foreground. In the retry, the existing desktop application held foreground as the handoff timed out. These attempts leave the four desktop cases open. The batch `20261228T001230Z-16424-58ba09ac028e44c19c140c776db254c2` had zero sandbox audit issues. Its `replays.json` SHA-256 is `c1f1f00b23ba515a146e82330827fcafbfa50b78ed00b84b95a477cae309758a`.

| Filter | Result | Run ID | Native results SHA-256 |
| --- | --- | --- | --- |
| `cmd_pane_createDirectory_prompt_enter_and_escape_route_ok` | Foreground blocked | `20261228T001231Z-68344-5af733a59d284873b90f7a8e40ba4021` | `2a19ee51488640c84ea7b8497dbbef968f23f44d314cc81f7b48616b48acdd8a` |
| `cmd_pane_find_dialog_action_buttons_activate_expected_commands` | Foreground blocked | `20261228T001321Z-33040-88f51ecdc9294f2399915d451ac69e0e` | `24184cfdc1bc52ced70fd841f66a26349fe2ba18f95d0ea7cd3e114766902205` |
| `cmd_app_compare_keeps_navigation_shell_stable` | Foreground blocked | `20261228T001411Z-19896-29caaacc735e4675ae5789439828ed3b` | `c57a022fb37e49e60be83441cb97f5b9bb0a2d0205428f56a6cf5edadbe7037c` |
| `cmd_viewer_space_same_instance_reopen` | Foreground blocked | `20261228T001502Z-23428-e96c9a2e6b484d16a322bae72afef8d2` | `d65888e28a03d13407af2d602a0dc978750592bda60946fcb5f5a02eab257f95` |

## Open evidence

The FAT32 witness is complete. The exFAT checksum replay and mounted NTFS admission need a fresh handoff of the owned disks. Additional Tier 1 gaps include the desktop cases above, the collected Native SMB lane, the SMB replacing-rename reader run, independent SMB exports, an oversized or redirected Recycle fixture, the remaining route and metadata checks, the isolated performance targets, and human translation review.

The live weak-identity SMB disconnect remains on hold. Tier 2 provider checks, PrePush, native ARM64 and Full qualification remain open.

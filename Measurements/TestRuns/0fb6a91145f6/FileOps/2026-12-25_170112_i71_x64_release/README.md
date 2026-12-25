# I71 focused x64 Release checks

The worktree started from `0fb6a91145f6f382afaf134fa7c1ac62a1940d86`. The test-enabled x64 Release solution rebuilt with zero warnings and errors. The evidence below uses the candidate binaries from receipt `4ae570a3b7b4580456afd7f71e57ef1c51227699488d72d153348e9c4ef9a907`, source snapshot `68b0f422e79824bf1a1d260e0013b596eed1f0d520eb8c79ba5f4efca49f56a1`. The receipt file's SHA-256 is `ad7cde8555a1f00f83a56bc034e21af7e54fa1d08421734a5d49f2ed5ea965bb`. The contained runs verified all 195 receipt outputs and used the marked D: sandbox. The x64 Release scope excluded Full qualification.

## Native Delete and cross-volume Move

The NTFS ACL allowed Delete and denied attribute writes. The original Delete open with access mask `0x10180` returned Win32 error 5. The narrowed open with `0x10080` succeeded. The [candidate Delete contract](../../../../../Specs/FileSystem/FileSystem_FileOperations.md#delete-and-recycle) retains the no-follow, no-recall open and the same-handle read-only check.

The first candidate run `20261225T163023Z-65568-ffd27b05474943beb5c5e8f095493505` reached the cross-volume Move failure. The ordinary original was removed, the read-only original and delivered copy were intact, and one cleanup prompt led to “Stopped · 1 moved · 1 copied with originals kept.” That snapshot still returned a narrower binding as successful for the read-only file and did not report the access denial at binding time. The audit also found an old PowerShell startup cache in the sandbox root. Its bytes were verified when it was preserved under `evidence/i71-preserved-powershell-cache-f30339b7f45540adb2c877deadd370b2`.

On the final build, `20261225T164701Z-46784-1944924460164c86919c6acbe9b98477` reported “1 moved · 1 copied with originals kept.” There were two publications, one removal, one retained original, an access-denied reason, and zero prompts. The separate known-noncommit Retry removed the original with one writer invocation and an unchanged delivered copy. Permanent Delete removed both ordinary control files, including one covered by a read-only grant. It returned `0x80070005` for a read-only file before consent and again when consent could not overcome the denied attribute write. The original's bytes, ID and read-only bit survived. The same file was removed with consent after restoring permission.

The metadata-denied cross-volume run `20261225T164854Z-18616-19a6e94ff3c8430899129c581e375911` reported “1 moved · 1 failed.” The independently moved file completed. The denied original and its named stream survived. The second destination and stage were absent. Both runs passed their focused cases with zero primary sandbox audit issues.

## Non-activating Tier 1 cases

Each contained native run has its own profile, `i71-direct-witness.json`, exact result digest and sandbox audit. The 16 cases recorded 13 passes, one failure, two skips, and zero audit issues. The remediation case verified 50 matching metadata-loss copies, one wider loss mask that asked again, and the staged refusal controls. Its extended-attribute loss was simulated.

| Case | Result | Run |
| --- | --- | --- |
| `FileOps_RepeatDecisionContracts` | Passed | `20261225T165312Z-68540-fe244ec19fa84fffbd5320a57d1e489c` |
| `FileOps_ReviewRemediationContracts` | Passed | `20261225T165319Z-68540-237eca5c0adc4a72b71215af6b03f44b` |
| `FileOps_ChangeAttributesOutcomes` | Passed | `20261225T165506Z-68540-122c1630570245f7b9831f15d1e6e5cd` |
| `DiscoveryScope_LocalDirectApi` | Passed | `20261225T165509Z-68540-62b9657179304e0097c94f08b9f8bee3` |
| `DiscoveryScope_MultipleFoldersLiveProgress` | Passed | `20261225T165512Z-68540-ca5c63d592f44a4ca86a54ebeb8e467a` |
| `Delete_NasFileIdInfoUnsupportedByName` | Passed | `20261225T165524Z-68540-0e03cfbc6aa0446589ea9702255f8ee4` |
| `FileOps_SmbRecycleRefusal` | Passed | `20261225T165530Z-68540-181be46150d14064ab8a566a675a33f7` |
| `FileOps_SmbExactRenameProvider` | Skipped | `20261225T165535Z-68540-0c8904b9782a4ec69a91c0ff35cea2db` |
| `FileOps_SmbCorroboratedRenameProvider` | Passed | `20261225T165538Z-68540-f3476fac777e461a9f6d10c410c2c7a1` |
| `FileOps_SmbMixedMove` | Passed | `20261225T165640Z-68540-4db9a723e9a04b51990afff00813177d` |
| `FileOps_SmbBridgeNestedCopy` | Skipped | `20261225T165715Z-68540-ee6cd0d4179b4239930dfc1167249a5a` |
| `FileOps_SelectionShapeSmb` | Failed | `20261225T165725Z-68540-0f3eaefc4628498283a2f4ff39f80e70` |
| `FileOps_AlertOverlayUxAccessibility` | Passed | `20261225T170013Z-68540-0a30b313f9364827b7d433ec7c2e0e9b` |
| `cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation` | Passed | `20261225T170017Z-68540-cf2897aefaed46b3be1cd9608ebaae3e` |
| `cmd_guarded_output_and_unpack_policy_contracts` | Passed | `20261225T170022Z-68540-d4ba43a652da4c7bbb14f6e61aecde87` |
| `folderView_drop_integrity_guards` | Passed | `20261225T170025Z-68540-c2cdd26d084541fd864adff4d907508a` |

## Collected decisions and Local route comparison

`20261225T170115Z-41436-1fe8cdffe4f7493fba22ff149ed61250` passed `FileOps_CollectedCollisionDecisions` with `REDSALAMANDER_FILEOPS_COLLECTED_10K=1` and `REDSALAMANDER_FILEOPS_COMPARE_LOCAL_FOLDER_ROUTES=1`. The 10,000-file Copy and Managed Move scenarios delivered 9,990 and skipped 10 in the mixed comparison. The capacity witness settled 513 Skips before the changed conflict asked again. A destination change after ledger overflow withheld the matching-name removal action. The case recorded zero primary audit issues. The destination-halt and disk-full scenarios remain open.

The paired Local folder comparison passed all 12 samples, including reverse order. With 512 files and ten collisions, inline Native asked before delivering a file. Native with collection and Bridge each delivered 502 before the question. All three routes ultimately delivered 502 and skipped ten in each order.

| Route | Wall time in forward order | Wall time in reverse order |
| --- | ---: | ---: |
| Native inline | 750 ms | 862 ms |
| Native with collection | 809 ms | 777 ms |
| Bridge | 916 ms | 882 ms |

## Permanent Delete and local Recycle

`Phase10_PermanentDelete` passed in `20261225T171521Z-68120-a2387e4bee4a4cffa28c587268e27fdd`. `Phase7_RecycleBinTestItemsPurged` passed in `20261225T171610Z-55936-eab8f6535b3943ad9a51b1aebc6f2aa9`. Pane F8 recycled both exact payloads with zero prompts and preserved the read-only attribute on the read-only item. The long path stayed intact after a Skip and its short sibling reached the Recycle Bin. The case purged its five entries. Both primary audits recorded zero issues.

## Explorer comparison

The operator approved use of the desktop for disposable tests. Attempts `20261225T165010Z-41192-a2395830215948f1bd9ec96d4c9c6fb0`, `20261225T165145Z-70044-51604c9623894764913479f32f6aab24`, and `20261225T170100Z-53056-a90343507736405e967638a55edf5a5e` archived their ACL observations and driver results. The driver verified the file selection on the last attempt and stopped when it lost foreground before it could prove a confirmation or deletion. The paired Explorer result and timings remain open. The desktop attempts each had clean sandbox audits.

## SMB fixture boundaries

The registered non-loopback share supported corroborated by-name Delete, Recycle refusal recovery, corroborated Rename, and the mixed Move. Exact Rename refused before mutation because the provider could open the file but lacked exact identity on that endpoint. The nested Bridge Copy case requires a Windows loopback share with an independently readable NTFS backing directory.

In `20261225T165725Z-68540-0f3eaefc4628498283a2f4ff39f80e70`, all six folder and selected-leaf transfer shapes verified 9 files and 32 MiB at peak concurrency 4. The overall selection-shape case failed in its parallel Move safety section. New-child and Cancel passed. The injected sharing violation reached a cleanup question, and the driver could not complete its expected Retry on the registered endpoint. The nested Move did not reach a verified completion in that run. Managed cleanup exposes Retry only while it can bind the delivered revision. Keep both residuals open along with the equal-shape SMB timing and open-count comparison.

## Provider checks

`PluginContractTests` and `FileSystemCurlTests` passed in `20261225T171713Z-52104-f8cdc2aeca814278b2aeb0c0fd08a0f5` with zero audit issues. The Plugin Contract log records 237 S3 directory-transfer assertions, 72 S3 replacement-identity and lost DELETE assertions, 50 multipart assertions, 324 Microsoft Drive assertions, 61 Google Drive merge, Rename and replacement assertions, and 267 Curl assertions. The configuration-specific Debug export skips remain recorded in that log. The retained `PluginContractTests.output.log` and `FileSystemCurlTests.output.log` have SHA-256 values `eef97798659cb46de1bdc4020247315ddec5b6e6a9206add53b1f5bdbe9b7984` and `cc85669ba3041b35b1573fd08112fdbd462d036b58ed69a9243bdf27f3473900`.

| Application case | Result | Run |
| --- | --- | --- |
| `FileOps_ProviderCapabilityMatrix` | Passed | `20261225T171942Z-61060-de7b267c810f4be3ae4c3a14c2f00f9a` |
| `R0fGraph_FakeGraphReadWriteCreateRenameRecycle` | Passed | `20261225T171948Z-61060-146193a88b994d34865cc8369c8eed49` |
| `C0_CurlCommittedMutationResponseLost` | Passed | `20261225T171951Z-61060-a197756eae16446b8b0ee3021b0b40bd` |
| `FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof` | Passed | `20261225T171955Z-61060-725537326dc74ec3a14ecbfb852967fe` |
| `Phase16_RemoteSftpInlineRename` | Skipped, connection profile unavailable | `20261225T171958Z-61060-c8d7803ef12642278c44a92dd910d13e` |
| `Phase16_RemoteOneDrivePersonalInlineRename` | Skipped, connection profile unavailable | `20261225T172000Z-61060-840ef38e1e954131a63311b2fba5cc20` |

The focused MTP Compare cases exercised the fake backend and WPD test session. Disconnect preserved a competing destination, journal replay completed the rename recovery, identity checks protected recovery, a stale cached session reopened, and the watchdog reached backend cancellation. All seven attempts had zero primary audit issues.

| MTP case | Result | Run |
| --- | --- | --- |
| `mtp_capabilities_are_instance_honest` | Passed | `20261225T172217Z-70464-e3822f15797e40f2a892ae651d4d1c9c` |
| `mtp_overwrite_disconnect_preserves_competing_destination` | Passed | `20261225T172221Z-70464-5b37e64d19d34aaa86d3ce22093b5b99` |
| `mtp_overwrite_journal_recovers_rename_temp_failure` | Passed | `20261225T172224Z-70464-627fa18259164ae898dcaef8cb07472b` |
| `mtp_r0c_exact_recovery_identity` | Passed | `20261225T172225Z-70464-52b0e104ac7c4ae3a274a10955c2393f` |
| `mtp_wpd_cache_failure_reopens_session_and_refreshes_size` | Passed | `20261225T172226Z-70464-7523ae68250e41a2aa29bede7f0a034e` |
| `mtp_watchdog_requests_backend_cancel` | Passed | `20261225T172227Z-70464-e823282845ce4a84a5552516161677d8` |
| `mtp_live_device_smoke` | Skipped, device selector unavailable | `20261225T172228Z-70464-c9bdb6ae21bb46738f6ee2238e67d6a1` |

The provider results cover controlled routes. The machine manifest supplies an SMB share and an alternate local test volume. Live FTP, SFTP, SCP, S3 and OneDrive Personal remain open on this revision. Physical MTP disconnect, reconnect and stale-session checks still need the device. Live Google Drive and SharePoint remain deferred. The final D: sandbox audit recorded zero issues.

FAT32, exFAT, oversized or redirected Recycle, cross-export SMB, and a live weak-identity SMB disconnect still need applicable fixtures. Strict metadata preservation remains a settings proposal. Wider Explorer comparisons, human translation review, native ARM64 and the open qualification gates remain in [I71](../../../../../Specs/Plans/WIP/FileOperations_ResidualsAndQualification_2026-12-25.md).

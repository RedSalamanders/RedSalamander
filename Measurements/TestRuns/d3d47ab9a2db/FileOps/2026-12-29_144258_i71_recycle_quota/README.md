# I71 Recycle quota and redirected SMB

The paired quota checks used test-enabled x64 Release based on `d3d47ab9a2db40688294af9749536ee675da064c`. An owned NTFS VHDX under the marked D: test root was mounted temporarily at `R:`. The volume reported 134,082,560 bytes of capacity. The 4 MiB test files were ordinary, allocated files. Each check used a fresh file and an empty bin. The test read back the configured 1 MiB and 16 MiB limits.

## Merged-main quota reproduction

Build receipt `a91a871196ef1ea9576d97ca917b75b3502bb50bbfa0dcc7d3544bbcc8fbdd14`. Source snapshot `28ca4e38a94d7b03b76c263db1702205c47ca97cc60d0408c133e46fd8cf2d15`. RedSalamander executable SHA-256 `b3583c7b4ede3df7b6e2716bf94c39d56076b3af87f3230f06d1a689071ec401`. Local provider SHA-256 `b8e70cc2431dc1283e037249d225cf6314af6c5a51a1cbca8554b9722fec334f`.

| Fixture | Windows Shell control | Local provider on merged main |
| --- | --- | --- |
| 32 KiB at 1 MiB | Recycled | Recycled with a committed receipt |
| 4 MiB at 1 MiB | Offered Recycle with `0x282`, then removed the source with no bin item | Reported `0x80270036` and committed removal with no bin item |
| 4 MiB at 16 MiB | Recycled | Recycled with a committed receipt |

Both positive sizes preserved the file ID, bytes and original path in the bin. The probe removed only the two exact entries it verified for each file. The volume quota settings were restored, the disk detached, and both sandbox audits reported zero issues. Run `20261229T144258Z-54540-ca0fdff2a5394315846f3948cd82c47e`, `quota-result.json` SHA-256 `8a9e7a32a6797d9d78a2d68c28167c2608b362f043f5f842fca6d13d6c78c7d3`.

## Quota guard x64 Release build

The first candidate compile hit `C4365` in the volume key construction and the zero-warning gate rejected it. The corrected build completed with zero warnings and errors. The accepted receipt is `75b85670c963e3db529a7bff9c1c8aafcb7a5a27877f4bc2c08590abf1cd62bb`. Source snapshot `b2a9ce63482bb276ff92c9f9ebc8a8da58af9573d9bb6a434e7901ee78e9eeda`. RedSalamander executable SHA-256 `93acf77ba455c563370a97ae96a9b45af8bc1b51104d82bb0b9df7659affd176`. Local provider SHA-256 `f1c6b8b2728487953fb77439068f084fe9493477f6b70c79121bbec0c1362c5b`.

Windows canceled the first candidate elevation request before attaching a disk or running either test. Run `20261229T150742Z-42920-270cfcc9970a496e9f746d7b957229d5`, `quota-result.json` SHA-256 `f01853a16c6c98f8be3954f8467a47570a5a7965ed3c948a10c3feeaedd79d70`.

An unelevated check then loaded the receipt-bound Local provider with a private application registry hive in the marked D: run. The hive declared a 1 MiB quota for that volume inside the probe process. The probe held a separate handle that denied deletion of the 4 MiB test file. The provider returned `0x80270037` with a known non-commit, the same source ID and SHA-256, and no new Recycle journal entry. The host quota settings and bin counts stayed unchanged, and the sandbox audit was clean. The actual configured-bin and pane Skip replays still need the disposable mounted disk. [Process-local registry mapping](https://learn.microsoft.com/en-us/windows/win32/api/winreg/nf-winreg-regoverridepredefkey)

Private quota run `20261229T151655Z-14160-5744020f347848f79b4cb9185ed08173`, `private-quota-result.json` SHA-256 `488518a54fae90e0229256176be4638c4d0c3fa632352447a6cd45545711b879`.

## Other focused Tier 1 cases

The first three Commands requests stopped at the canonical runner's selected-project attestation. The replays used the same two-project build receipt, independently verified both binaries and used the no-activation harness. All three passed with zero skips and clean sandbox audits.

| Case | Replay run ID | Native result SHA-256 |
| --- | --- | --- |
| `cmd_pane_batchRename_admission_worker_owned_cancellable` | `20261229T151035Z-25696-a6d80d1b2ba1415380370ca98fb79d8a` | `1240c4f5b28f9e6c6a7dd4398071207a7e6f94d570ee700c9a3facf06fe51e05` |
| `cmd_directory_cache_invalidation_during_enumeration_is_retained` | `20261229T151049Z-25696-91022f68e6fe4544bacbd38c87076c1a` | `d78752291c0f5920426dd053de0a5c067462aa71d0ca342c18b7c76f4586b90c` |
| `cmd_guarded_output_and_unpack_policy_contracts` | `20261229T151052Z-25696-583b717fb74345569cc38d18cffb6546` | `f7ccc1d8b607c329e457878837a7d4bf05ccf9a0972b2448afd63f4d761f20ed` |
| `FileOps_SmbRecycleRefusal` | `20261229T151154Z-51248-3e695d860bf04f6aab779d229499b12c` | `2e3ce63dde5dc58ad0105a3296f72502db1d8cac14222a929ca9f8560eddccfa` |
| `FileOps_AlertOverlayUxAccessibility` | `20261229T151323Z-64884-e294319792a04c1e9966d5e8e9e21d74` | `c2e512ca5e284968e0abc2b7b871e0c63db917f163de20d430264252d45a57ff` |
| `FileOps_IdentityInterlockWaiting` | `20261229T151326Z-64884-2f9884f5b2ba40c59772302565fd4e78` | `46ee926e9abdc846e07d8d4109a06d7a05ab4745129ddae33f186dbd9d3c1ffc` |

The SMB replay used the registered harness subfolder on the approved NAS share. It passed with its setup and cleanup, zero skips and a clean audit. The first fixture check had incorrectly required the top-level share path and stopped before the test body. That attempt is retained as `20261229T151055Z-25696-8d22017392b24382b6082aea31cef5d3`.

## Redirected SMB fixture

Windows Sandbox build `10.0.26100.0` resolved its Documents folder to `\\127.0.0.1\I71Recycle$\redirected-documents`. The guest firewall blocked inbound and outbound traffic on its Ethernet adapter before the guest created the loopback share. The same share also hosted an ordinary unredirected folder with an equivalent 32 KiB file.

| Source | Windows Shell observation | On-disk result |
| --- | --- | --- |
| Ordinary SMB folder | `PreDeleteItem` flags `0x202` and guard refusal `0x80070032` | Exact original and bytes stayed in place. The bin remained empty. |
| Redirected Documents on SMB | `PreDeleteItem` flags `0x282` and one new bin item | The redirected folder's own `$Recycle.Bin` contained the exact 32 KiB payload, the original file ID and a metadata entry naming the original UNC source. The probe purged both verified entries. |

The redirected-folder bin query initially returned `0x80070003`. After redirection it returned `S_OK` and later measured the new entry. The ordinary folder's query also changed after the redirect, while its guarded deletion still refused Recycle. Use the actual Shell operation and on-disk witnesses to qualify each route. [Windows Shell bin query](https://learn.microsoft.com/en-us/windows/win32/api/shellapi/nf-shellapi-shqueryrecyclebinw)

The guest restored Documents and removed its temporary share. Both sandbox audits were clean. The raw Shell witness is run `20261229T145134Z-9212-34f4fb6f682a453fbeef19e26ebceda4`, `guest-result.json` SHA-256 `e65b9d738b7bd75634a612745dae4b8b4067dc4c9100d291a6630df465cc9696`. The host closed the remaining client and archived the result after the mapped folder released it. The separate closure witness is run `20261229T145719Z-21004-2c8e085b28b242cb8618b1cf2130bba1`, SHA-256 `ab48143c253a480bf987e099d1d72929364f412dc4114ba6da423f6e2b58e9a9`.

Stock guest Application Control blocked the native probe from the mapped folder and the guest's NTFS test root with error 4551. The end-to-end x64 Release check on the redirected UNC fixture remains open.

## Preserved fixture attempts

| Run ID | Outcome | `host-result.json` SHA-256 |
| --- | --- | --- |
| `20261229T142107Z-55212-8ec463f0217e4c6aa9b35b95d8c35c9f` | The hidden guest launcher did not start the native probe because of its output configuration. The disabled adapter gave no SMB path. | `c3bb2ec25a1b563ce78ca8bb9ba7b0c74af130490110cb2e826b648cef982cd1` |
| `20261229T142704Z-52256-713c618d5d954105b4e18a15a4a5e270` | Stock Application Control blocked the mapped native probe. The loopback share was unreachable with the guest adapter disabled. | `90b9cce0c2a1bf5ba0c2b04603a03f9061f4de4561a0d50d0176ace6c713963e` |
| `20261229T143353Z-41860-8276fa49c55b488f9443b8acffc46d46` | Stock Application Control blocked the locally staged native probe. Windows rejected the first guest firewall address filter, so the SMB fixture stayed unused. | `3f68018b1e2a8700767a9fcc0bdaaa79d29fe9cee6f3b05cc7824b820901f580` |
| `20261229T144504Z-8900-0f4f4d7aceed4a75aab99619f7d2a3b5` | The adapter rule was refused. Windows Shell recycled the exact file from a local Documents redirect and the driver purged its bin entries. | `566f4e1d5756a5eb136d43633f8671293f0347cefe81c3056f0a8e3a0e25d904` |

The raw reports, probe sources and Release receipts are retained under `D:\RedSalamander.Perf\evidence\completed-runs`. [I71 checklist](../../../../../Specs/Plans/WIP/FileOperations_ResidualsAndQualification_2026-12-25.md)

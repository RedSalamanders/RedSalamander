# I66 x64 Release workflow walkthrough

The test-enabled x64 Release build at `7613c36e9fedb5f015c74a9b38187e82622611e1`
completed with zero warnings and errors. The runner verified receipt
`cdc59ad9767deee413c806374f526c6ec2c32edf910d22181c84c5af92ea2f82`. All 192 source-contract
checks passed. The tables record focused Fresh selections on that build. Hosted qualification
and the remaining live routes have their own gates in the [I66 checklist](../../../../../Specs/Plans/Done/FileOperations_WorkflowAndUxCoherenceStudy_2026-11-23.md).

## Acceptance scenarios

| Scenario | Evidence |
| --- | --- |
| NAS F2 with and without persistent file IDs | Live RubyGloom used naturally missing identity. Live SINON exercised exact identity and a separate controlled missing-ID selection. The selections checked folder contents, watcher and changed-parent refusals, decoy names and cleanup. |
| Remote F2, Batch Rename and Change Case | Earlier live SFTP F2 and OneDrive Personal F2 passed. Live Windows SMB exact scheduled Rename and cancellation passed. On SFTP, Batch Rename and Change Case refused before mutation because the scheduled route requires exact-object authority. FTP, SCP, Google Drive, OneDrive Business and SharePoint remain open. [SFTP results](../../../../../Specs/TestRuns/4cb089111a23/FileOps/2026-11-27_122818_sftp_scheduled_rename_refusal/README.md) [OneDrive results](../../../../../Specs/TestRuns/4cb089111a23/FileOps/2026-11-26_221027_live_mixed_smb/README.md#existing-live-route-rechecks) |
| Rename collision and unconfirmed mutation | Live SMB checks covered occupied names and changed parents. The controlled Curl check exercised a committed operation with a lost response, and the Graph fixture exercised read, write, Create, Rename and Recycle through the provider. Each live endpoint has a separate verdict. |
| Rename commit followed by cleanup failure | The existing provider receipt cases distinguish committed Rename, cleanup leftovers and an unconfirmed primary mutation. The live routes with additional authority and authentication requirements remain in the checklist. |
| Copy-only F6, mixed transfers and options | The controlled Copy-only / Native case exercised one admission question, Cancel, exact retention and endpoint changes before dispatch. The desktop tested routine and with-options commands and retained and mixed outcomes. Earlier live Native plus Managed Move passed on both SMB shares in both destination directions. [Mixed Move evidence](../2026-11-28_173905_smb_mixed_move_destinations/README.md) |
| Remote item-menu Move and same-folder Ctrl+drag | The earlier controlled virtual-pane and Local-picker walkthroughs checked captured paths and the full Commands pass covered same-folder Ctrl+drag. [Move-picker evidence](../../../../../Specs/TestRuns/4cb089111a23/FileOps/2026-11-27_080923_restart_qualification/README.md#virtual-pane-move-folder-picker) |
| 1,000 copies with three matching clashes | One checked Keep Both prompt produced two cached applications. All 997 ordinary copies, all three kept siblings and all three original occupants matched the fixture bytes. The first test counted one aggregate diagnostic row as one application. Its failed run `20261128T200402Z-58640-e6bec24696f44a9a9227014b610f51fd` is retained. The corrected fixture sums the recorded applications. |
| Repeated retryable error and metadata loss | The earlier focused Retry, read-only replacement and metadata-preservation selections passed. The current repeat case checked the scoped Skip and metadata choices, including independent scope for unrelated items. [Prior desktop pass](../../../../../Specs/TestRuns/4cb089111a23/FileOps/2026-11-27_080923_restart_qualification/README.md#approved-conflict-and-metadata-desktop-pass) |
| Known-unavailable NAS Recycle and Local Viewer Recycle | Earlier live checks kept the independent Local Recycle action separate from the SMB permanent-delete question. The known-unavailable refusal and Local Viewer wording and referral to Recycle have their own I66 checklist witnesses. [Live SMB and Local Recycle](../../../../../Specs/TestRuns/4cb089111a23/FileOps/2026-11-27_080923_restart_qualification/README.md#live-smb-recycle-and-scheduled-rename-cancellation) |
| Overlap, Start now, and Pause all | The current interlock replay passed. Earlier focused desktop checks preserved the active interlock and the queued neighbor, then paused and resumed through the popup controls. [Queue desktop results](../../../../../Specs/TestRuns/4cb089111a23/FileOps/2026-11-27_080923_restart_qualification/README.md#completed-card-paint-and-queue-desktop-checks) |
| Wait one minute with a hidden pending decision | The interactive case kept the same owned foreground and focus, hidden popup and decision generation throughout the held minute. Explicit View restored focus to the same popup, and one Escape accepted Cancel while preserving original destination bytes. The hosted x64 rate-window case covered hidden history and stall behavior. [Prior hosted x64 result](../2026-11-28_190010_i66_corrected_hosted_qualification/README.md#x64) |
| Clear completed | The scope case passed with clean, informational, warning and failed outcomes. The desktop also checked routine and retained/mixed outcomes. |
| F7 with slow work | The live prompt checked name submission and dismissal. The deferred-exit replay used the controlled slow provider and checked the original pane refresh and changed navigation protections. |
| Pack and Unpack | The non-activating worker case ran real ZIP and 7z Pack cancellation, stored and deflated ZIP Unpack cancellation, stage retirement, round trip and exact cleanup/refusal. Both archive dialogs passed their live controls. Exact ZIP and 7z directory cleanup was proved separately in #384. [Directory cleanup evidence](../../../../../Specs/TestRuns/4cb089111a23/FileOps/2026-11-27_080923_restart_qualification/README.md#exact-pack-directory-cleanup) |

## Retained native results

### Without activation

| Selection | Sandbox run | Passed / failed / skipped | Case time (ms) | Native results SHA-256 |
| --- | --- | ---: | ---: | --- |
| `FileOps_RepeatDecisionContracts` | `20261128T201708Z-14668-1c18581b6de9440ab5a0651659e8a91a` | 3/0/0 | 6407 | `C7DAF7D230B35074DEDC437D0E04208B4B7876851D4B44199D8FDC19BFBD8B50` |
| `cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation` | `20261128T201801Z-14668-0357c6f249514f59a6ab4a7d7f014120` | 1/0/0 | 3299 | `62B40D514B5F19C9A5037E9F94E37473945A97A45EA34BE316A8700315894484` |
| `FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof` | `20261128T201848Z-14668-6c98b246d7864b7a89d9406b6c75ad62` | 3/0/0 | 297 | `7E05C5903749E7590C3F1F7246839ABB6DCDC9997DB1D7E2482EB3DE1394B637` |
| `FileOps_IdentityInterlockWaiting` | `20261128T201936Z-14668-bc88a3cc0b5b4b6ea1006ef572153a8e` | 3/0/0 | 22484 | `45622069F21FB5FA41CB97960FB14AE9C8FFB29DDD07F05A1D7671CFC0278F26` |
| `FileOps_PopupIdleCadence` | `20261128T202050Z-14668-6dcdb73e909345079db0e19e01718daf` | 3/0/0 | 37016 | `4EB4119BBA6CB517765D59785AC7615053EA6C681C697ABA57A6E236A2E0510D` |
| `FileOps_ClearCompletedScope` | `20261128T202209Z-14668-21338e2cc6cf4e46a42cfa4518428513` | 3/0/0 | 125 | `98275B4F2254CDDB80BFDC7E75D488838DF9095312232757F45D1D1337FD67F8` |
| `FileOps_ReviewRemediationContracts` | `20261128T202254Z-14668-8693c5285c9e44f7a2b5deccd219233e` | 3/0/0 | 95062 | `0DC09B8D1FEB67C51922A3C2DF63EAF7978829FAC3064839A0192AB0162FB52D` |
| `FileOps_ProviderCapabilityMatrix` | `20261128T202511Z-14668-9aaa75e3522c42849187359d09de7181` | 3/0/0 | 2421 | `427B53645DDDD90E4212F6AFCF800DB87DE5C242099FCAFBC0E8540ED8BC9A83` |
| `C0_CurlCommittedMutationResponseLost` | `20261128T202554Z-14668-cf7776b5182043bc998e71faa5d89c0e` | 3/0/0 | 1547 | `D9DADFB39015040A98E4EC27400FAB244B5CBB9F4B289EEF3D06AC0A6273CE1F` |
| `R0fGraph_FakeGraphReadWriteCreateRenameRecycle` | `20261128T202639Z-14668-2cc00d27a5fb4a678c998ded8771afc4` | 3/0/0 | 578 | `46F59A7C0AFCC8E8CF2B4A48BECEBB722B5F9179A1124D88301314311A3700AC` |
| `FileOps_DeferredExitRefusesNewWork` | `20261128T203530Z-55456-1c5d0dc71067406aa5bcb215257a5c38` | 3/0/0 | 20282 | `140C9BC9C9FA112A58C40FCCE6B7D3C4A09876AAE2D55F69701CB1DF7B7C28E6` |

### Desktop

The seven selected cases passed with zero failures or skips. The contained runner released the desktop at 21:35:05 CET. The one-minute case itself ran for 67,691 ms and recorded the extended wait marker.

| Selection | Sandbox run | Passed / failed / skipped | Case time (ms) | Native results SHA-256 |
| --- | --- | ---: | ---: | --- |
| `cmd_pane_pack_prompt_uses_dxui_unique_archive_and_packer_extensions` | `20261128T202736Z-66256-2a9540aed0344cf3a73d5fdad5b483be` | 1/0/0 | 301 | `CE4935656DDF57DEEC9035547E30398D175D76C4A76CFAEC71C795F30B7F8E80` |
| `cmd_pane_unpack_prompt_uses_dxui_destination_unpacker_and_mask` | `20261128T202831Z-39172-1ccc465e2e9f4126823fa797b42887e3` | 1/0/0 | 557 | `6BFEC20F2C21753E04AF6ED86EB6AE58D3AABDA6DAC6480F202807CAA5A47E45` |
| `cmd_pane_fileops_routine_and_with_options_commands` | `20261128T202928Z-89888-604096ba382e456182432f6ae9901000` | 1/0/0 | 1273 | `689AD92D6D45A140A6E8336FFAAF6F2596772198552EC90CCA09F2F8354042DF` |
| `cmd_pane_fileops_retained_source_and_mixed_journeys` | `20261128T203020Z-70104-efaa5be78f444a24beea207f4f8f3663` | 1/0/0 | 2436 | `4122E96D96D354219D44056B5C3361A5E33CD3AB18F1199BD805CEE4BFA3795E` |
| `cmd_pane_fileops_decision_mirror_real_focus` | `20261128T203113Z-71720-5b6de9a02ab9400a9dd189e715b81b5c` | 1/0/0 | 1755 | `152AE1C593F23450B0F69506CC3AF4DF3B8C07C2610D6CA7F24F387C921C8989` |
| `cmd_pane_fileops_conflict_close_hides_escape_cancels_snapshot` | `20261128T203204Z-70700-a703d9469e264ef59049995308ccda33` | 1/0/0 | 67691 | `B2ACD8A60D3071B38E7D536FAAC41CDA6646B1B0732EFEE385B70D3482B40182` |
| `cmd_pane_createDirectory_prompt_live_dx_interaction` | `20261128T203403Z-63072-102db088ce6a44aeb70695c3a91dbe19` | 1/0/0 | 333 | `3CFAF759A3C58065506E893F99CAE9D3241BAD52920A5B6F3707598BE788E3CD` |

### Live SMB Rename

RubyGloom and SINON used their registered fixture roots. Each selected case cleaned its fixture. The C and Z resource registries matched their original SHA-256 after every selection.

| Route | Sandbox run | Passed / failed / skipped | Case time (ms) | Native results SHA-256 |
| --- | --- | ---: | ---: | --- |
| Samba natural missing file IDs | `20261128T203659Z-81364-a31ad3f73e79486bbfb28f5ef1334347` | 3/0/0 | 41000 | `879CCC7E8546515B29F4B277BCED07545EC2574E082EF8E178F3F5265BBAF0DC` |
| Windows SMB controlled missing file IDs | `20261128T203855Z-93168-ccb6b569c0f84633861e32373e053a6e` | 3/0/0 | 2828 | `22793AEC256AD925A79EE9AC41BB636007CCEF0D0B748CB3BE7B90AD6C45DC2D` |
| Windows SMB exact identity | `20261128T203952Z-55456-cb93b23cda584e1f9e88fd40d61f0ffe` | 3/0/0 | 1907 | `B19B0A44623A7DFE00428A4073A5AAAFCE0693DA6B890B6C4C74CBA282C0BC22` |

### Collector archives

| Collector | Marked sandbox | Run | SHA-256 |
| --- | --- | --- | --- |
| Without activation | C | `20261128T201708Z-14668-e975ea72b2824ee9b3dd53017f17d99b` | `26202F97067DBCAF3DCB3EF43F3B9CC28CF7A3AA67AC8E3978876EAC80EC849C` |
| Slow provider and deferred exit | C | `20261128T203530Z-55456-9aff439aa4774cebb3a31f3b06973e44` | `EA3EF1455042EA727C027056FF72FE29893320EB196F53DF626D42D4A9A44008` |
| Desktop | Z | `20261128T202734Z-88264-ed62c3b8a4d049eb8d0ebb21e84e84a5` | `069E52D3CF0D5B91D5C8633FDA078B4786618FAECB67875EA2AD0DC96C5F9EA8` |
| Live SMB | C | `20261128T203644Z-55456-357c8eee799f44ba9c5fcecf00d11f28` | `31F9DE89988FCCA0946B3F6CDE56C884F10D1EC8AC1AA98D1B97933930A9894C` |

# I66 mixed Move hosted qualification

[Run 46171615800](https://github.com/RedSalamanders/RedSalamander/actions/runs/46171615800) admitted
`880ca46ee3e77d90bfffcdc74f4465ff6f8b12ae` and Release version `7.0.1145`. Both test-enabled
Release builds passed. Both native regressions failed. The combined test gate and production
jobs were skipped.

## x64

The overall regression recorded 3,051 passes, one original failure and 71 skips. Original
Commands recorded 964 passes, one failure and five opt-in skips. The ViewerSpace hover case
failed its first static-cache warmup after 11,614 ms with zero records, bytes, hits and misses.
The isolated retry passed in 81,063 ms. All three full shuffles passed the hover case and failed
other Commands cases. The runner retained a blocking order/isolation classification. [x64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46171615800/job/141092781695)

| Commands attempt | Passed / failed / skipped | Outcome |
| --- | ---: | --- |
| Original | 964/1/5 | ViewerSpace static-cache baseline failed. |
| Isolated retry | 1/0/0 | ViewerSpace hover passed. |
| First shuffle | 964/1/5 | Function Bar shell-stability toggle failed. |
| Second shuffle | 964/1/5 | Preferences Keyboard assign filter failed to settle. |
| Third shuffle | 954/11/5 | Two File Operations persistence checks, six Connection Manager close or connect cases, General backdrop persistence, Compare Directories options and main-menu geometry failed. |

File Operations passed 294 cases with zero failures and 36 skips. The mixed live SMB case skipped
because the hosted resource file lacks `path.smb.primary`. The live Samba and Windows SMB evidence
remains in the [mixed Move record](../2026-11-28_173905_smb_mixed_move_destinations/README.md).
The x64 archive worker, both archive dialogs, Viewer PE, Viewer SQLite and both Viewer Text dialog
entries passed. The original and four classification attempts are retained under
`artifacts/archive/3c40d786c73b/Commands` in native run
`20261128T200816Z-7040-76caf7f1670f46b986b5f3e63c6d0db6`.

## ARM64

The original Commands report contains 963 passes, two failures and five opt-in skips. The File
Operations throughput disclosure case opened the expected read-only path detail with exact text and
retained the app's keyboard focus during path-detail cycle 31. The foreground changed from the
popup on PID 3632 to a `ConsoleWindowClass` window on PID 10656. The ViewerSpace hover test
recorded a valid pointer position over a `ConsoleWindowClass` window, with ViewerSpace failing
the actual pointer-owner check and its tooltip remaining unpainted.

During retirement the guard refused to restore over a later console on PID 972. The held-instance
observation identifies that window and leaves its creator and exact job membership unproved. The
original Commands report and retirement failure leave the subsequent broad desktop coverage pending
on ARM64. [ARM64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46171615800/job/141092781692)

The same Commands result contains the following passing archive and workflow controls.

| Selection | Time (ms) |
| --- | ---: |
| `cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation` | 10846 |
| `cmd_pane_pack_prompt_uses_dxui_unique_archive_and_packer_extensions` | 669 |
| `cmd_pane_unpack_prompt_uses_dxui_destination_unpacker_and_mask` | 1240 |
| `cmd_pane_fileops_conflict_close_hides_escape_cancels_snapshot` | 13737 |
| `cmd_pane_createDirectory_prompt_live_dx_interaction` | 296 |

## Targeted x64 desktop replays

The focused selections used x64 Release `7613c36e9fedb5f015c74a9b38187e82622611e1` at verified
receipt `cdc59ad9767deee413c806374f526c6ec2c32edf910d22181c84c5af92ea2f82`. Both original
assertions passed. The contained runner cleared the desktop at 22:55:33 CET. A clean hosted
ARM64 attempt remains required.

| Selection | Sandbox run | Passed / failed / skipped | Time (ms) | Native result SHA-256 |
| --- | --- | ---: | ---: | --- |
| `cmd_pane_fileops_popup_throughput_disclosure` | `20261128T215146Z-14484-e37e79f848104eb1adf6d119684d6a29` | 1/0/0 | 25932 | `CBEA68D179781695861AD3E5832201030A2B7677CC78EFC2E48A4818AF52900E` |
| `cmd_viewer_space_hover_does_not_rebuild_static_cache` | `20261128T215317Z-60380-2c10d4714402407992afe4b3838b81a6` | 1/0/0 | 76155 | `A0FC844BC4D026FF5E5087C7ADCAA9FC6871656A802F02883B0148E3BBF3C06B` |

## ViewerSpace cache-readiness repair

ViewerSpace records its idle cache only after scan and layout settle and while the header, tile and tooltip are clear. The former fixture left the physical pointer wherever the preceding case ended. A pointer over the new ViewerSpace client could suppress the first recording. The hosted original report retained the empty cache counters. The fixture now parks on its owned non-client area, clears any retained hover and waits for actual cache readiness with message pumping.

The x64 Release build on `0d2ee65652de49264632a9f705ae99ccaafe1c1b` passed with zero warnings and errors. Verified receipt `ac7e096e0f9eb2242895ea78405054559b2da11d7368f661bb460d12301c26e7`. Two hover repetitions and seven adjacent or affected checks passed using the hosted timeout multiplier. The hover artifact includes 200 successful handler-to-submission samples, with nearest-rank p50 235 microseconds and p95 450 microseconds. Its SHA-256 is `17464B6220CACC93C32A4AB843DE4D14159D9C89B7443E63160B9D5CC4A4CD31`.

| Local Commands selection | Sandbox run | Passed / failed / skipped | Native result SHA-256 |
| --- | --- | ---: | --- |
| `cmd_viewer_space_hover_does_not_rebuild_static_cache` | `20261128T230752Z-60124-c6da7c45516046f5bc716579b61b34c4` | 2/0/0 | `19E99EFC3B05D35B3255067C08AE769071E2003F899E466AEB6C34CAB126C284` |
| `cmd_viewer_space_renderer_recovers_from_forced_device_loss` | `20261128T231118Z-64760-839ca6a116c942a2a97e9e8c3ca14bc1` | 1/0/0 | `1070865556BC8B88BE3CCD0C812AFD0E8BA16F23C4304E17FFAFD1C225E49178` |
| `cmd_pane_fileops_popup_throughput_disclosure` | `20261128T231214Z-45828-cef285c00af240a38e2945e997caedcd` | 1/0/0 | `8A1148CD255CB2E86409BBF72C716FEA110DF731E32B14F72FAF93AD177B6F7F` |
| `cmd_pane_fileops_popup_footer_menu_action_routes` | `20261128T231328Z-27484-57ae3da8f0bc4ddeb58b23d19e2c77cc` | 1/0/0 | `536E01DD4FA79C7FCB4E6B2144F5E137C213C895FB0FF128CCCEAA59C603FBFA` |
| `cmd_app_toggleUiChrome_keeps_navigation_shell_stable` | `20261128T231419Z-80616-c7b8efadf95e4c33a6aaa029724e97b0` | 1/0/0 | `2BC42AD7F0C087FADF5BB7C78D34619D8A564C470698A0EB45AFEC2B6DEEFA4B` |
| `cmd_preferences_dialog_keyboard_assign_live_dx_interaction` | `20261128T231511Z-91832-cc2eaf73e09645e1b3c717676b802270` | 1/0/0 | `809057826C049CAE691D4A8B3F42D38D537AF4490E9EF9FB2D6B4159A9B0B93B` |
| `cmd_connection_manager_window_live_dx_interaction` | `20261128T231602Z-65816-600d5ca2132e40a9a19522465b49c895` | 1/0/0 | `DDFBC9CCD08DC861D25F8FF780CAE81551B1D8DE6CA16F483BB4DE3353F93D20` |
| `cmd_compare_directories_options_live_dx_body_interaction` | `20261128T231653Z-90804-4008a9f82a3a4b62bde6d735c9f6af95` | 1/0/0 | `584D4075974750E41970CB5C0EAF32A5B214ABBDCC7E7932271B35E63A229F54` |

The desktop cleared at 00:18:13 CET. The collector is `20261128T230750Z-89848-6feafd7304794cc0bad57c8857f35d96`, SHA-256 `016D039A1A495BDF6FB3CB7FAE2533FB66F186D3A13A62AD7C018FC964699995`.

A focused pass leaves the hosted shuffle and native acceptance gates open.

## Archived evidence

| Artifact | Marked Z sandbox archive | SHA-256 |
| --- | --- | --- |
| Admission ZIP 15278002937 | `20261128T215306Z-66980-4fc9d2f1687644fb97ef86443fa62a37` | `0E2F2BAECF9AE3FF3CE128F1E438839D6035A664AB0E346BD932071EB18E85EF` |
| ARM64 job log | `20261128T214927Z-80012-082a427319b246bd8685365e07fbc2f2` | `BAD8612C0F52B50C063318ADE4B82ECFFF59CFA3DF98EC85C13DD86BE6104BA5` |
| ARM64 native ZIP 15282920626 | `20261128T214941Z-76604-771f591d2b5c467c94a8fec309f2594f` | `5FEB3F60D3536E41B1301BA44B524957512364E3D3CD0478747B4E5B3735AA6E` |
| ARM64 workspace ZIP 15282716521 | `20261128T214941Z-72908-59d7814c1f1449e1bcbe4cb2e159d5c9` | `0094746044183FC0DED86E2A4F50283DE0CF17D78E79614389ACFC440EEC24B4` |
| x64 job log | `20261128T225247Z-54704-863d67a1c6764ba3b25a5a3f61822333` | `D1F651D7A32A0F34E9DBE1613D354C086C879A2222C5163348C6CB123582B0FA` |
| x64 native ZIP 15284493061 | `20261128T225301Z-83364-492d554d96ab479ab8d2745f007b6c83` | `159F455D77D47DF43769ED9A630686433C9EBE458B5B2F557355CDA6DD92FD2C` |
| x64 workspace ZIP 15285260603 | `20261128T225301Z-57532-aa7e77e178414defa1f4666af237d2ab` | `E54605DB7A1E5CB9168AFECC6844DDE33121FCEFFA511A9E138BC5375D2B91B4` |
| Local x64 desktop collector | `20261128T215143Z-62008-116954bca38e49058e4d76560851b753` | `7E455CFB813597F1DDFBC83AB378CC2E6489221C467D9C4B40D30709E41B37B0` |

The ARM64 Commands report and trace are under `artifacts/selftest/last_run/commands` in native run
`20261128T201138Z-5160-7af6fc2fa2ea47ff99020a6250c69518`. The archive retains both the in-case
observations and the later desktop retirement error.

[Post-walkthrough run 46189181860](https://github.com/RedSalamanders/RedSalamander/actions/runs/46189181860)
on `027b3b31b` skipped native execution. The admitted [replacement 46197308735](https://github.com/RedSalamanders/RedSalamander/actions/runs/46197308735)
on `cc1ac2755` started both architecture jobs. The [I66 plan](../../../../../Specs/Plans/Done/FileOperations_WorkflowAndUxCoherenceStudy_2026-11-23.md)
retains the native and live-provider gates.

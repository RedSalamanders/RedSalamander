# I66 mixed Move hosted qualification

[Run 46171615800](https://github.com/RedSalamanders/RedSalamander/actions/runs/46171615800) admitted
`880ca46ee3e77d90bfffcdc74f4465ff6f8b12ae` and Release version `7.0.1145`. Both test-enabled
Release builds passed. ARM64 failed its native regression step. The x64 regression remains active
at the 23:21 CET checkpoint.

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

## Archived evidence

| Artifact | Marked Z sandbox archive | SHA-256 |
| --- | --- | --- |
| Admission ZIP 15278002937 | `20261128T215306Z-66980-4fc9d2f1687644fb97ef86443fa62a37` | `0E2F2BAECF9AE3FF3CE128F1E438839D6035A664AB0E346BD932071EB18E85EF` |
| ARM64 job log | `20261128T214927Z-80012-082a427319b246bd8685365e07fbc2f2` | `BAD8612C0F52B50C063318ADE4B82ECFFF59CFA3DF98EC85C13DD86BE6104BA5` |
| ARM64 native ZIP 15282920626 | `20261128T214941Z-76604-771f591d2b5c467c94a8fec309f2594f` | `5FEB3F60D3536E41B1301BA44B524957512364E3D3CD0478747B4E5B3735AA6E` |
| ARM64 workspace ZIP 15282716521 | `20261128T214941Z-72908-59d7814c1f1449e1bcbe4cb2e159d5c9` | `0094746044183FC0DED86E2A4F50283DE0CF17D78E79614389ACFC440EEC24B4` |
| Local x64 desktop collector | `20261128T215143Z-62008-116954bca38e49058e4d76560851b753` | `7E455CFB813597F1DDFBC83AB378CC2E6489221C467D9C4B40D30709E41B37B0` |

The ARM64 Commands report and trace are under `artifacts/selftest/last_run/commands` in native run
`20261128T201138Z-5160-7af6fc2fa2ea47ff99020a6250c69518`. The archive retains both the in-case
observations and the later desktop retirement error.

[Post-walkthrough run 46189181860](https://github.com/RedSalamanders/RedSalamander/actions/runs/46189181860)
is queued on `027b3b31b8c0c4edd06f64f02a4c28247fed9dc0`. The [I66 plan](../../../../../Specs/Plans/WIP/FileOperations_WorkflowAndUxCoherenceStudy_2026-11-23.md)
retains the native and live-provider gates.

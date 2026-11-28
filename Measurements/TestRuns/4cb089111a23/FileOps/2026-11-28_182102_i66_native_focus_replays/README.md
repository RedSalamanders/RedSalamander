# I66 hosted focus failures and x64 Release replays

[Earlier hosted run](https://github.com/RedSalamanders/RedSalamander/actions/runs/46155902490)
executed `5e321cf955cc3f372e370f0e70e465bce3a6a4e3` before the restart and dense Rename fixture repairs.

- [x64](https://github.com/RedSalamanders/RedSalamander/actions/runs/46155902490/job/141017668052)
  reported 3,044 passes, two failures and 77 skips. The throughput restart and dense scheduled Rename
  cases both reproduced their earlier fixture failures and remained classified as regressions.
- [ARM64](https://github.com/RedSalamanders/RedSalamander/actions/runs/46155902490/job/141017668092)
  reported 961 passes, four failures and five skips in Commands. The restart failed on the old settings
  filename. The other failures were the first Compare Directories options toggle taking focus,
  foreground preservation after closing throughput detail, and hiding the conflict popup after
  a UI Automation inspection. The latter trace records foreground PID 1316 while the app PID was
  5912. A different console, PID 5988, blocked desktop retirement. The final WSL observation had a
  third PID, 10068. Console launch ownership remains unproved.

| Archived evidence | Marked-sandbox run | SHA-256 |
| --- | --- | --- |
| x64 job log | `20261128T165939Z-82652-fc4ad16c75ad4af2a590356a94203343` | `91B1E589B7EE0EF68505388C74835C192C1F6D26F87517C9EA5771389D80CA01` |
| x64 native ZIP 15272198570 | `20261128T165955Z-26736-2c28afabeb654b0186ae8d97e7e5085d` | `33F0CCBFCB88A0E66AEA2F42A6F0A89AB61EF0D5B24EC576395A33FE67CD3A93` |
| ARM64 job log | `20261128T171733Z-79380-bb068813a6c04bba8e08c68af333bbe8` | `147206BDEBA423290E858ECEF71D6B063871140B12F8CAB520312E50422F4328` |
| ARM64 native ZIP 15272499749 | `20261128T171745Z-61528-5a6965c7e8cd40d4b758985979ebfb2c` | `B9CFC7D3B2D0584B31C52A44BF3A2847B0E14E907628463C7023A61A621F4E8F` |

The three focus cases each passed `1 / 0 / 0` through `Tools/Run-AllTests.ps1 -Suite Commands`
with the exact case filter and the canonical interactive desktop lease. The source was
`ab6b2396a52bea3b027ed5ba8cc041f25ff93f0a` and the test-enabled x64 Release build receipt was
`62cf413a084572e4d26a09412327f619be63897b179b7e809fb1fd81e3e4d73f`. The test case deadline was
18:31 CET. The final contained process drained at 18:24:32 CET.

| Case | Exact local run | Case time | Native result SHA-256 |
| --- | --- | ---: | --- |
| `cmd_compare_directories_options_tab_traversal_live_dx_interaction` | `20261128T172103Z-52788-f4b20ab8101e45838c8bc54a121f738b` | 713 ms | `E46160E0AF3B929F2E3119F1EC6DDDE7AC7274E3057C82B06DD0B005D3BB4BDF` |
| `cmd_pane_fileops_popup_throughput_disclosure` | `20261128T172202Z-59884-139c42ab058c49f0b7f96c5e5eade466` | 24,197 ms | `2B6DE294C63A945C11145ED2E6DED4A439D5F65C6BD09E71D465D4864E0EDFEA` |
| `cmd_pane_fileops_conflict_close_hides_escape_cancels_snapshot` | `20261128T172325Z-10844-b7d52076b5204f46941f11b3282c49ae` | 6,267 ms | `4FA7F568B311E35036EE1652A59A8DA20225C4B21F6A731E95F509F45E4BE83A` |

Each local selection retained `NOT_EVALUATED` for the repository verdict with exit 2.
[The corrected hosted run](https://github.com/RedSalamanders/RedSalamander/actions/runs/46161608596)
admitted `5a4ea33791a35a6d27c47413af6295ae53e8e407` and was building both test-enabled Release
profiles at this checkpoint.

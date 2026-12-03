# I68 D-4 SMB Recycle consent

Test-enabled x64 Release on the working tree based at `6f37ce73c244289c749e2cae3a5402240bd570e3`.
Source snapshot `27b7a439ed69e81de6e5c3d143173378a11290b918a27fb8eeea775c3f609338` and build
receipt `54570094b7a09a48dc94dca70b49fccd5f4b1e19bc647b5422024de599fc08ea`. The native build
reported zero warnings and errors. The executable SHA-256 was
`6fc0ddb3e7ccb4dff8afa0073661c84747d3292247008d47c9347fce32801746`. The Local provider DLL
SHA-256 was `1993c02b982111cff4571b4943af0fca2281c07480bb96b911c6d2cb14634820`.

Each run selected its exact case without desktop activation. The passing counts include setup and
cleanup. The filtered runner records repository qualification as `NOT_EVALUATED`.

| Case | Archived runner ID | Passed / failed / skipped | Native results SHA-256 |
| --- | --- | --- | --- |
| `FileOps_SmbRecycleRefusal` | `20261203T194007Z-75608-abe5291afac94187981db7883fef2a9a` | 3 / 0 / 0 | `037705b626e63d5fc16015622b45f621109ab3b91d88b172ec53740edfefd054` |
| `FileOps_RepeatDecisionContracts` | `20261203T194802Z-76348-0ffbb706d8884df099743cd23a83c582` | 3 / 0 / 0 | `7ad1ee34911509414c062fee9859bfd3f4203521dd6942ed524ce154e9de5ce8` |
| `FileOps_ReviewRemediationContracts` | `20261203T194859Z-76348-e4237231f2ee4e6baea73f0aef88ed42` | 3 / 0 / 0 | `b27a32871bd489e934aa960fe5464ab34b97138b712e2bcadcb3ad17fb1f8598` |

The registered SMB fixture used corroborated by-name authority. Its guarded Shell refusals were
real. The positive admission and late-refusal witnesses injected the explicit signals at the Local
provider boundary on that same share. The following times measure from admission to the first
visible decision. The raw SMB performance log SHA-256 is
`0311ae387150d8f32c654705775d9a3c7fbf5c14c3105061b04f59de903d328d`.

| SMB witness | Selected items | Questions | Time to first consent |
| --- | --- | --- | --- |
| Guarded SMB refusal and Skip | 1 | 1 | 192.972 ms |
| Guarded SMB refusal alongside Local Recycle | 2 | 1 | 120.894 ms |
| Initial Permanent subset alongside Local Recycle | 2 | 1 | 104.821 ms |
| Late verified refusal, per-item executor | 3 | 2 | 42.709 ms |
| Late verified refusal, bulk executor | 3 | 2 | 43.255 ms |

Both late witnesses prompted for the Local and SMB endpoints separately, reused the SMB grant once,
and verified all three final removals. Each fixture was removed. The Move controls verified grant
reuse by another worker, separate Keep source decisions for oversized items, Cancel with both
sources retained, and retention after source modification or destination aliasing.

Localization and specification Pester checks passed 100 / 0 / 0 in
`20261203T192121Z-38632-79605f649aab432ca5e86f49acd77410`. The result list SHA-256 is
`ca86edc1e7c3daf816e6d68d4765abfc44734b994303cc7af35825a9e5416215`.

The initial SMB attempt `20261203T193535Z-76364-4d00fcd7628045d58134a4ec891f27c1` passed the two
guarded witnesses and failed at the expected admission prompt because the harness auto-accepted
it. The assertion failure was archived and its empty fixture was checked and removed. The passing
retry drives the visible consent with the harness override disabled. Paired SMB tree measurements,
live redirected and oversized controls, and wider profile qualification remain open.

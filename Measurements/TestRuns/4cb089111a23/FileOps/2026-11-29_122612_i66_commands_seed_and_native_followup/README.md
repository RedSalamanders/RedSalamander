# I66 Commands shuffle and hosted follow-up

## Hosted native results

Both qualification runs completed their x64 and ARM64 test-enabled Release builds.
Both x64 regressions discovered and executed 3,052 checks, with zero failures or
unexpected skips and 71 expected skips. Both passed the Release assertion probe.
The ARM64 regression failed in each run, so the combined test gate and production
jobs were skipped.

| Hosted run | Frozen source | Version | Original ARM64 Commands | x64 |
| --- | --- | --- | --- | --- |
| [46197308735](https://github.com/RedSalamanders/RedSalamander/actions/runs/46197308735) | `cc1ac275535177f2454326e099788b107c9642aa` | `7.0.1154` | 964 passed, 1 failed, 5 skipped | 3,052 passed |
| [46202023036](https://github.com/RedSalamanders/RedSalamander/actions/runs/46202023036) | `40e1d100ed00597a59f85c8348282fb29f7fb1d2` | `7.0.1157` | 964 passed, 1 failed, 5 skipped | 3,052 passed |

The first ARM64 run failed ViewerSpace hover while the physical pointer was over
a console. Its one-case retry failed at hover sample 38 with a different missed
tile observation. [First ARM64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46197308735/job/141146509641)

The second ARM64 run includes the ViewerSpace readiness repair. The original
ViewerSpace hover case passed. Three private settings-save children passed. The
session-end child reached its Commands input-settling boundary and failed before
body dispatch. Its observed foreground was a `ConsoleWindowClass` window on
PID 9004. The child expected its own main window on PID 1448. Outer desktop
retirement then observed a separate console on PID 8912 and refused to replace
it. Exact test-job membership and the console creator were unproved. The
session-end child and the outer desktop retirement are separate failures.
[Second ARM64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46202023036/job/141180618253)

### Preserved hosted evidence

| Run | Evidence | Local archive ID | SHA-256 |
| --- | --- | --- | --- |
| 46197308735 | [ARM64 ZIP 15289126043](https://github.com/RedSalamanders/RedSalamander/actions/runs/46197308735/artifacts/15289126043) | `20261129T112612Z-16420-dea41b136c65493ca1ab0c24d906788a` | `86A5D40095A460F15DB9CF706337513FA0A6AF625A5CB9E9CE0A5A84198980B8` |
| 46197308735 | ARM64 job 141146509641 log | `20261129T112612Z-47528-b555d872e9a748db8dbd526275bc892e` | `E26E70C1202527AC056EF41F352CCC546A93865D973F2FED68809DC5F2E5CFDD` |
| 46197308735 | [x64 regression receipt 15288584251](https://github.com/RedSalamanders/RedSalamander/actions/runs/46197308735/artifacts/15288584251) | `20261129T112612Z-51044-d1ee5b333f7646929b33cde1a32a70ad` | `24B619C3471398B36FEBE9A632F30BE7B7AF81D02DB4940B6ADEE8961C3CA0C3` |
| 46202023036 | [ARM64 ZIP 15292958212](https://github.com/RedSalamanders/RedSalamander/actions/runs/46202023036/artifacts/15292958212) | `20261129T112612Z-40424-79a38bd8fd674771b2a54e5b94ae3dfd` | `63D73CE906AC35C05739B12770CC7FB62380872B70650C8396A3A4B7F39A2FB6` |
| 46202023036 | ARM64 job 141180618253 log | `20261129T112612Z-41800-6dc066afc6fc4228a95f770146cdd8a3` | `44124B48805D41464F8D9774AB2ADA878A63DDE74FB20BB6E44C6E79134EB15E` |
| 46202023036 | [x64 regression receipt 15293023004](https://github.com/RedSalamanders/RedSalamander/actions/runs/46202023036/artifacts/15293023004) | `20261129T112613Z-51044-d1ef45e00b7e4cbf8d48a00590a95cc5` | `AD9A69612D25C7F16FEE44C6D2D7C78AA8D2D044FE9359513CDA4862E7B2A416` |

## Original local seed

The local test-enabled x64 Release replay used seed `1426073894` and timeout
multiplier 2 on `0d2ee65652de49264632a9f705ae99ccaafe1c1b`, receipt
`ac7e096e0f9eb2242895ea78405054559b2da11d7368f661bb460d12301c26e7`.
The native run returned 953 passes, 12 failures and five skips. It reproduced all
11 failures from the corresponding hosted x64 shuffle. A twelfth local failure
combined the expected reflow target, foreground and native focus in the
two-pending-task File Operations case. ViewerSpace hover passed.

| Local failure group | Count |
| --- | ---: |
| File Operations throughput and footer settings persistence | 2 |
| Connection Manager close, connect and profile save | 6 |
| General backdrop settings and Compare Directories options | 2 |
| Top-level main-menu geometry | 1 |
| Two-pending-task File Operations focus | 1 |

Native run `20261128T232156Z-89492-df60c121273c4c33a17deb1479cf7a21`. Native
result SHA-256 `4C8581DC76BD766E916423CDFE492FCD14ECBD7659CFCF6CA3A6EF01595B1945`.
The original transcript is in collector archive
`20261128T232156Z-89492-54c0a9faf1fc47799bbdb884b5486f2e`. The verified
results and trace copies are in archive
`20261128T235200Z-90332-e6f0885ed48a4847b71d2e2331c4e1a2`. Desktop work
cleared at 00:48:49 CET.

## Rebuilt test profile

The interrupted profile and its shared dependency phase required the matching
pinned x64 repair followed by a full-solution rebuild. The first full rebuild of
`c0482b1111da05638e8d043492ee5987db241ef0` stopped on an unqualified snapshot
type in the test-only settings coordinator. MSBuild recorded zero warnings and
11 related errors. Its log SHA-256 is
`EBE1F17A4343186E546E068826773D820E9967AFE6A75873F03D4E7DA8E05603`.

The corrected `2a75235731ffc10794168fadb55cc70396c46347` test-enabled x64
Release rebuild succeeded with zero warnings and errors. The verified receipt is
`f36b8f89867badd429b7248c8f86b9d49d8940c8239f91bcebf7b97991f1c32c`.

## Focused checks on the corrected x64 Release build

Each selected case passed with zero failures or skips. The Copy links case
exercised the real Preferences Apply and Cancel flow and a sandboxed settings
checkpoint. It accepted a runtime snapshot from before an earlier queued
internal save after restoring the file and save lineage. It rejected a stale
save after an independent file revision and preserved that revision.

| Selection | Native run ID |
| --- | --- |
| Copy links Apply and Cancel, with the settings rollback witness | `20261129T114640Z-57388-48fe0c5fc48a4469bb9bb527c5004c38` |
| File Operations throughput disclosure | `20261129T114850Z-62684-fe5a5a5f420f4bbda9e540bea0f545cc` |
| File Operations footer menu | `20261129T115000Z-63352-99e3c1f41731468a91098fdd384f45cc` |
| Connection Manager modeless interaction | `20261129T115049Z-736-318643eaa84c48bd9b1e98818e47e99f` |
| General window backdrop Apply | `20261129T115139Z-62932-4b66e5723261414da7eddc94294dd3e9` |
| Compare Directories live options | `20261129T115228Z-57484-0abf1a10a8ec4f7596b7e90001f29e4b` |
| Two-pending-task File Operations focus | `20261129T115345Z-62932-5678fc3235cf4ec9a33a16d1c70cc1f4` |
| Top-level menu geometry | `20261129T115438Z-11328-96665daf78a449aca173c184d265d113` |

Group `20261129T114639Z-59636-d8d273ce9afa4223ab4245c0ca552d72` retains all
eight result digests. Group log SHA-256
`45175B4C70FA5E4AB45DBF8E8D4C3211EBB57923F977FAC6E6C8BFE378ADE6DF`.
The desktop cleared at 12:55:23 CET. This was focused coverage.

## Corrected seed on the settings and menu candidate

Seed `1426073894` repeated on the same `2a7523573` build with timeout
multiplier 2. The two native reports contained the same 970 case names in the
same order and the same five skip identities. The corrected run returned
**964 passed, one failed and five skipped**. The ten settings and prompt-close
failures and the top-level menu geometry failure passed. ViewerSpace hover
passed. The two-pending-task File Operations case reproduced its earlier
failure. The replay recorded zero new failing case names.

Native run `20261129T115537Z-51036-382d82acf5404fafba3592536481c73d` contains
the exact result SHA-256
`702BC336B5491D077CFF2DC2CB7A2BCF1D59FDD9EF0907A8225945A1391D5C24`.
Collector `20261129T115536Z-56996-8c25cb98e0c1488bac70806b1385f8d2` summary
SHA-256 `AE961CA55BD35F46551D6C0A5215811A0C3EB968AB427781D9D9FA7D2972D7C1`.
The desktop cleared at 13:21:10 CET.

The remaining assertion combined three facts in one condition. It required a
visible accessibility rectangle for the replacement disclosure alongside
retained identity and native focus. The popup contract permits the retained
disclosure to be offscreen to preserve list scroll. The original trace
does not identify the failing predicate.

## Integrated private settings children and background focus

Test-enabled x64 Release `25c919e09b1ff78803057590e1f6b6bd3d3ca427` built
with zero warnings or errors. Receipt
`7677a77f640a6b1415494bfebad55c018ae2aecf19dcaa9ca41f5dfc3978d289`.

The parent settings queue check and its ordering, owned shutdown, teardown and
session-end children each passed with zero failures or skips. All four children
recorded body dispatch under the no-activation guard. The session-end trace
records entry and return for the real `WM_ENDSESSION` message. Parent native
run `20261129T123006Z-22268-a962b11d842045c3842cafc9cdea4e99` result SHA-256
`552066B9AE49FBB8A5105E2A0BA7730DC6755B8C0D7C5F638599ADF103DB8501`. All
244 source checks passed. This is x64 evidence.

The first background-focus candidate deliberately shortened the viewport. The
focused result measured the exact task B disclosure, its UIA provider,
scroll `0 -> 0` and unchanged foreground and native focus. The fixture
also expected an offscreen flag. UIA reported the disclosure visible, so the
case failed that extra assertion. Native run
`20261129T122914Z-65652-89165ef85ec440009efe5fb0dc11b1f7` result SHA-256
`FB3105ABB2240B0D5949388C9ADB73D138224A55A4FD6C1B77721470736377C6`.
The desktop cleared at 13:30:57 CET. The correction uses visibility as a
recorded observation while verifying the required focus and scroll conditions.

## Focused confirmation after the background fixture correction

Test-enabled x64 Release `e45ab1ba0e2a351e892b55d9793772c4595cf2e6` built
with zero warnings and errors. Receipt
`5ed81227c3ed10b71bc41a9e8e02505938a1442f78ec321d19dad7dd093ab3e9`.
Both selections passed with zero failures or skips. The background fallback
recorded the expected task B automation ID and provider, scroll `0 -> 0`,
and unchanged foreground and native focus. Its visibility observation was
`offscreen=false`. The retained geometry controls, disabled bindings and
global Options fallback each passed. The parent settings queue case and all
four private children passed again, including the actual session-end save.

| Selection | Native run ID | Result SHA-256 |
| --- | --- | --- |
| Two-pending-task focus | `20261129T124007Z-31736-9fe8512aba5e47a0ae81bd9c7b31f42e` | `7FF28ED45E8CAACBA23CE03566E431D195D092BE4CE54ADA7B86D16AD674B898` |
| Private settings-save children | `20261129T124103Z-61712-20d000acfbdb4beda79652acdd33cd81` | `7093F52BD5A2E41766590293D834DB1F12377A119B1CB659D0DEF5BCA6A0FA52` |

The desktop cleared at 13:42:00 CET.

## Seed with all original failures resolved

The exact integrated `e45ab1ba0` replay recorded 964 passes, one failure and
five skips. All 970 case names and the five skip names matched the original
seed. Every one of the twelve original failures passed. The trace confirms
B's exact disclosure and UIA provider, unchanged scroll and unchanged native
foreground and focus after background replacement.

The new failure was `folderView_perf_scroll_render_stress`. A repeated right
boundary request in Brief mode measured one full-client product paint and
1,862,475 dirty pixels. This case had passed both earlier exact replays. The
raw perf stream shows queued icon work after the previous changing gesture
during the measured no-op interval. The synchronous boundary handler returns
before invalidation for an unchanged horizontal offset. The correction
settles the preceding gesture before sampling the repeated request and
retains the unchanged viewport and zero-paint assertions.

Native run `20261129T124230Z-23240-4c7ccfba368f4536bd097c7693af863a`.
Result SHA-256 `B99D0212ED9780B24677A13CBA735534D5664376C1278545D4B26CE3EDC2A3E1`.
Trace SHA-256 `27B7844AD760678C607202A0EE86C0873E2B2839B2367751DC841F5A208D6805`.
Perf stream SHA-256 `BA6D854B9E7AF51D83098CB3073F74002EBC8E9E7A4A4A55B4414533E7786AE0`.
Collector `20261129T124229Z-33852-3f4b53c4ceba428ba9102026a522e233` summary
SHA-256 `08871F95F9CBEE594341C3A3AFD9EEF6CC641F37AAD150543658E09D29EB2797`.
Desktop cleared at 14:08:03 CET.

## Focused FolderView boundary measurements

Test-enabled x64 Release `df25de35d31196e5c5b83a00cede30b83cd4cc2c` built with
zero warnings and errors. Build receipt
`d57d9be94dc087c4c3d282cf4b58ea8d17d9d67f56fee18f0a8523abf3211004`.
It includes reviewed main `0cbe2ae354b90e370780486c6e0457d115038c22` and
its pinned shared engine `73bae6d3f59f309217e10d0ae4df49c7c3a6da46`.

All three independent runs passed. Each used the 1,600-item fixture in Brief,
Detailed and Extra Detailed modes. Each reported 18 repeated left/right
requests with unchanged viewport, zero product paints, zero full-client
paints and zero dirty pixels. Each recorded 71 changing gestures with
actual product paints. The pause to settle the preceding gesture runs before
the measured input interval. This verifies the test protocol.

| Native run ID | Repeated requests | Maximum paints on changing requests | Metrics SHA-256 |
| --- | ---: | ---: | --- |
| `20261129T131637Z-51252-e4568495033e427f95712d1ba7badc1d` | 18 | 2 | `46790A6ADB3C127578AA553A726104F9DB38C3750ADD9201BF4D02310088AF5B` |
| `20261129T131742Z-67972-49fa92ba660045df9de6c9defcc86792` | 18 | 1 | `4C2B032EE57623B5DFEDFCDB85B1C90B9B78E12E600606E2337A484B6F413C7F` |
| `20261129T131842Z-31876-3ef10da3d1d0487d893509deb9ef0db2` | 18 | 1 | `68AADC113EECFAB051836A2D039CEB7AD3F2ED7B32AFA6EFA33BC2151F95EA2C` |

The earlier passing `2a7523573` seed retained 18 equivalent boundary
samples in its metrics digest
`9B74A8677B20B41F596E5D0D92395F47D2AE6159D752DF0B35718859D8C7BC8A`.
The three focused runs cleared the desktop at 14:19:45 CET.

## Seed on the reviewed main base

Commands seed `1426073894` on `df25de35d` returned 963 passed, two failed
and five skipped in the same 970-case order and with the same skip names as
the shutdown run. All twelve original failure cases passed again. The
FolderView stress case passed in its original order position with 18
repeated requests, unchanged viewports, zero product paints and 71 changing
gestures that still recorded product paints.

The reduced-motion theme case failed to acquire stable main FolderView
focus before its body. The nonstandard navigation case observed only
`0:File System Dummy` at the root where it expected a Common Folders submenu.
Both had passed the three earlier same-order runs. The seeded result is
a failure. Individual replays investigate the two new failures.

Native run `20261129T132005Z-38080-d2e3cb1e2bc84521aa4efa98eeedf1fa`.
Result SHA-256 `440C840F1C68CE6CE651209774113ADA1139A7D67F9B1CF57901DC356B4ACCB1`.
Trace SHA-256 `5175988AEFE5152CDECFA5181F80F217358D90E1007C9D28DF1116375445B190`.
FolderView metrics SHA-256 `5A1F06FC5610EE3247FE3F6CFC0233A64198942DB53009435335FA23BA7990E4`.
Collector `20261129T132004Z-66348-28ee38fb102f40108bd73781db166f40` summary
SHA-256 `1733232D071615A807CC587211FCD29F8656785E4A3A8BB959A8B78ABD5CD81F`.
Desktop cleared at 14:46:14 CET.

### Isolation replays

Both new failures passed in two independent x64 Release processes each on
the same receipt. Each selection ran one case with zero failures or skips.
The filtered runner left the rest of its plan unevaluated and returned
exit 2 in all four invocations. The seeded verdict above remains a failure.

| Case | Native run ID | Duration | Result SHA-256 |
| --- | --- | ---: | --- |
| Reduced-motion theme overlay | `20261129T134835Z-58876-9c666289f5534519ac8ee594e5e3f55d` | 66 ms | `7D7EF73C79EA94AF7F80E6369A16B12860BEEF57157D5FBF7B47D83452ACAF82` |
| Reduced-motion theme overlay | `20261129T134929Z-69744-49bdd2c5b74849c8882049c56402d45f` | 121 ms | `1F1E03032FDB617F2F7B7B182D96D337AA1EC71CDD008E6420BE7FAD7BE04A0C` |
| Nonstandard Common Folders menu | `20261129T135024Z-3836-0e030f85d591490886a997f5f2f0b016` | 361 ms | `E31692532623174926A0A1B33D21E7B92EF665DAA8ED0ADB80FE72A18D91B881` |
| Nonstandard Common Folders menu | `20261129T135120Z-66824-08e50d67600d4395a8d0bfe4656c007a` | 377 ms | `C893638472633E2CFC0DDACBEC7A6E6A8F7BA2BB1FC2D435EE23BECC8F844FD6` |

The final focused runner ended at 14:52:12 CET and the application had
drained when checked at 14:52:43 CET.

## Unattended PrePush and ViewerSpace lifecycle

Unattended x64 Release PrePush began on receipt
`d57d9be94dc087c4c3d282cf4b58ea8d17d9d67f56fee18f0a8523abf3211004`.
All 35 toolchain tests passed. The artifact-changing suite triggered the
governed re-attestation of the same source. That rebuild had zero warnings
and errors and produced receipt
`af89c790c9e0ed49f63f818f34aa5095a3d62be76a3dd05ca8754f5743c8e6da`.
All 1,524 repository tooling checks passed. The filtered run accepted 13
of its 14 entries and reported 1,823 passes, one failure and 30 skips.
The native result is `FAILED`. Its interactive desktop entries were outside
this invocation.

Native run `20261129T135247Z-68924-086b09d531094ea9a53df32b759b8bcb`.
Result SHA-256 `9384AF36D28E591D428C0AC0BF46D00DA468E7D97CEFC87D5E094FFC503CC303`.
Collector `20261129T135244Z-7676-e17a47c346c44e2a84519e9074451db4`.
Collector stdout SHA-256 `9FCE723BF1C265635599DF38D8DAB1E3F06DC3ACCE2CDF9D6C47D31F37D2DFFE`.

`ViewerPETests.Noninteractive` failed on `TestViewerSpaceLifecycleCaptures`.
Its initial and partial-scan pictures passed the foreground and image
witnesses. The initial settled Done wait failed after 15 seconds. The
callback and window retired. The harness displayed a reserved dump path
and the run contained no dump at that path. The retained ViewerPE log is
under `artifacts/selftest/previous_run` and has SHA-256
`A5E218B650CDF3C9C6114BBBEAD86895FDB9E582E28FE25B90E8C47E9C46DEC1`.
The 144-DPI partial-scan provenance recorded 384 bytes, two files, three
analysis rows and one in-flight callback. Its SHA-256 is
`875E368E0FED8218F606D6321759D0833189C2249B03CA6022262D7B5E962AEF`.

Two isolated non-activating replays used the byte-identical ViewerPE executable
and ViewerSpace plugin from that run. Both exited 1.

| Native run | Captures | Failed witness | Transcript SHA-256 |
| --- | ---: | --- | --- |
| `20261129T144142Z-67344-5ebd7599afd444ab87250e86f150548f` | 10 | Initial Done passed. The later Done-cache wait saw status 5005, present S_OK, cache bytes 0, one prior record, and hover and tooltip node 1073741826. Layout and its timer were idle. | `8857E9ED4AF6A34D257296A2699EE55ED7E5492414933F816D07CD885E0FCBE9` |
| `20261129T144155Z-67344-91439d39c8614628b809084cc41c5b78` | 2 | Initial settled Done wait failed again. | `40172BB3A8B68AC40A5AB91DA1BBE8566E0DF051F30228719C8CE3F1FE9BCBE4` |

ViewerPETests.exe SHA-256 `962D4C464280A6F2FA39DCAB940175D31844311ABAD9B0731AE1C5E13F603CA6`.
ViewerSpace.dll SHA-256 `056DEB6767E84A091F9C9F40F854A9847583F5209362865B804643847B3A27BE`.

The idle bitmap excludes hover and tooltip state. The lifecycle fixture's
one-time leave message could be followed by more mouse movement into its
visible window. Candidate `43bdc619f` uses the existing Win32 window
procedure hook on the fixture-owned ViewerSpace child for `WM_MOUSEMOVE`.
An exact tile move checks that hover remains clear. The original Done,
presented bitmap, selection, F5, WGC and close predicates remain in force.

### Lifecycle repair focused results

Test-enabled x64 Release `43bdc619fb6a4bedc21021d0050d3d6ee7a61678` built
with zero warnings and errors. Receipt
`661de17ed4370d9dc7d1d9f2f0672891c5cd07cbb0312d926d49ac90c92803af`.
Build log `msbuild-20261129_154639_745-pid14940-5f88a9d1.log`.

Both exact ViewerPE runs exited 0. Each recorded the initial Done state,
the directed tile movement without hover, the real selection and F5
controls and the Done bitmap before the refusal. Each emitted all 13
non-activating provenance records at 144 DPI. Every record was valid,
preserved the guarded foreground witness and matched both binary digests.

| Native run | Valid captures | Transcript SHA-256 |
| --- | ---: | --- |
| `20261129T145435Z-72284-1462bdfb80f845f088423d9a37c71694` | 13 | `F842ECA8FBC36A3B7B1D3276251103609DD08217D0084899756F54A07BEFE245` |
| `20261129T145441Z-72284-0690d82f07bf43359b435cd821731033` | 13 | `7198E43F24BE4EE935A06E3973B91ABB0AC41D3529FCDAFA84A7F91F138737B9` |

The private collector returned 2 because it checked the test guide's
outdated count of 11. The archived native exits are both 0. The two sets
include every numbered scenario from 01 through 13. The guide now records
the actual count.

### Affected ViewerPE group

The affected plan selected `viewer-pe.noninteractive` for the fixture
repair. The canonical scoped invocation executed the complete
non-activating group on the same rebuilt receipt. It passed its one
selected entry with zero failures or skips. The entry was accepted,
the change verdict was `PASSED`, and the repository verdict remained
`NOT_EVALUATED` because this was a scoped run.

Native run `20261129T145527Z-65180-c0eb7c87b49848faa0260a3b5bd749cb` ended
at 15:57:49 CET. Result SHA-256
`D3AA01BF88B310AD5357DFFC67450646952E2CC35415B95675ECA216D8B8D1BB`.
ViewerPE output SHA-256
`C4D7F15DC7FE6E27BF4906B015AFFB6352CA85537635D28C7FD19222E6DE1C8E`.
Collector `20261129T145525Z-68148-aae3d042d84f4bb5881ac99054a8c617`
transcript SHA-256
`072E6FD7D07A0EBF5D59826718C667955466F5ED7CC2F7DCA4EEEDC1555FA114`.

## Post-merge native qualification

[PR #438](https://github.com/RedSalamanders/RedSalamander/pull/438) passed
all five protected checks and merged at
`d4b8a257312a9057a7d73c6aad821744f23fc0af`. The published tree matches
reviewed source `2d898d7e56d4c61585f1324e1709f6add63d6244` exactly.
The [merged-source native run](https://github.com/RedSalamanders/RedSalamander/actions/runs/46276927454)
admitted the exact merge and started both test-enabled Release builds.

On the earlier source `0cbe2ae354b90e370780486c6e0457d115038c22`,
hosted [x64 Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/46263074530/job/141347101867)
passed 3,051 executed checks and the Release assertion probe. It recorded
72 expected skips, zero failures and zero unexpected skips at version
`7.0.1159`. The job completed at 16:11:33 CET. The paired ARM64 job failed.

The x64 log archive is `20261129T151210Z-72112-d36898fcad6148d18ffdf377f55c6435`,
SHA-256 `DD71C33C7E735ECB1B83E324DFD2661E4B19918997F7B5F3284C7BE71018C6C0`.
The [verified regression artifact](https://github.com/RedSalamanders/RedSalamander/actions/runs/46263074530/artifacts/15316017197)
is archived as `20261129T151210Z-59496-bfc5b216e08b4e55900b0fa4bc85a8b8`,
SHA-256 `AF28B2749EACDA5D126BAA65A3DFE24145283B547F13CB80DC2A7A9EB4FCBA1B`.

[Fold PR #439](https://github.com/RedSalamanders/RedSalamander/pull/439)
passed its five checks and merged at `60d4ecad1f89ed74f5c4b6f104d634d0ae95eb90`
after the x64 and ARM64 jobs were admitted. The fold changes only the
generated changelog and the eight admitted fragments.

### Earlier hosted ARM64 verdict

[ARM64 Release on `0cbe2ae3`](https://github.com/RedSalamanders/RedSalamander/actions/runs/46263074530/job/141347101892)
built successfully. Its original Commands ran 965 passes and five skips
with zero failures. File Operations reported 11 passes, one failure and
318 skips. The one failure was `FileOps_OwnedProductionShutdown`.

The owned child exited 0 in 3.432 seconds. Its receipt recorded both real
close attempts, deferred close, successful settings save, quiet before
normal destruction, exactly one canceled completion and a 2 MiB stage
with a digest. The before and after inventories matched all three files by size and BLAKE3 digest. The parent then reported `parent foreground/quiet point changed`.
The combined predicate did not identify the failing side. On retirement,
the outer guard refused restoration over `ConsoleWindowClass` PID 8064.
The diagnostic did not establish exact job membership or producer identity.
The ARM64 regression failed and the combined test gate and production
jobs were skipped.

ARM64 log archive `20261129T152708Z-68508-2eec673963b14c7ea0c50cc1d887cc15`,
SHA-256 `EC244EFA495C8846876C477AB3780B534AE285A60ACDDF7F7BF3C6EF12842958`.
[Raw ARM64 evidence](https://github.com/RedSalamanders/RedSalamander/actions/runs/46263074530/artifacts/15317132062)
archived as `20261129T152707Z-5456-619efb2570b545c3b037fead62d5eee6`,
SHA-256 `8ACA1A1B6D0484DE522C10FFB9A5F86FF90ABA3B9F15549A891F0A53933CB921`.

The stock-preparation audit records `C:\Windows\System32\wsl.exe` as the
image for PID 10944. It validated the four startup arguments and retired
that process at 17:27:55 UTC. The later refusal recorded PID 9756, created
at 17:28:25.7126595 UTC during the Commands retry. Its SHA-256 digest
`95a9bdfa9774cbec665bce075b37ff65cb5cf6f70e0286eabad32eb453fdfbd1`
matches the UTF-16LE bytes of the exact audited WSL executable path. The
later process had a different PID and an unavailable parent handle.
Its command line, creator and exact test-job membership remain
unverified. The pointer obstruction and outer retirement still have
separate window observations.

The original Commands result SHA-256 is
`4A1611F8CF5CF29BE4CE1685188590F58FF3458EDE1D37FFF193DDDBAA833780`,
File Operations result SHA-256
`7EBB1B1C4198EAB27708CC41718F9DC3E3698326E03A90E585BFE7849A77EDE8`,
and child shutdown receipt SHA-256
`83E2C8568BE28C18C5679CF922498FEE9C75FBA1618FA3DBF2A0DE7871E2EE29`.

## Final combined-source Commands seed

Seed `1426073894` on exact x64 Release source `43bdc619f` returned
965 passed, zero failed and five skipped. All 970 names, their order and
the five skip identities matched the shutdown baseline. Both previously
intermittent cases passed at their original positions. The FolderView
case recorded 18 repeated boundary requests with unchanged viewports and
zero product paints. Its 71 changing gestures still recorded product paints.

Native run `20261129T150113Z-65472-7ffa50cddb47483aaf9a075930bb0c0c`.
Result SHA-256 `3D20198DCE0EA1A8D7EF74612229A0AFECD47AA972554B5FD34F445A6D167323`.
Trace SHA-256 `4F35D0B0201AAF4369F253A72416F3468E3FE6C1529F3E4CE5BDCFF224ACF961`.
FolderView metrics SHA-256 `C467EA83850E2927FD414843C3A89C0B4A2FB9C26303A896BB300B62E4337564`.
Collector `20261129T150112Z-3872-8387287c695748bc8494bffb213f854f` summary
SHA-256 `3850F277BE430F1B266EEA6E587F882BFED7F15E1561803A2D2F932D294132CC`.
The Commands selection passed and the runner returned 2 for the broader
unevaluated plan. Desktop cleared at 16:27:10 CET.

## Focused x64 owned shutdown

`FileOps_OwnedProductionShutdown` passed setup, the selected case and
cleanup with zero failures or skips on `43bdc619f`. The child drove
actual `WM_CLOSE`, normal settings save and `WM_DESTROY` before
natural process exit. The parent verified its quiet/foreground check and
retained the same external fixture inventory. Its exact positive witness
keeps the earlier hosted ARM64 failure open on that separate run.

Native run `20261129T153201Z-58772-93ff3f54447b42a5aa9802dc56d71ae1`.
Result SHA-256 `E107CCA840D767E92CEE9BF98210BF29BA4AF90D7D9FB430ECE0436B47D205FA`.
Child shutdown receipt SHA-256
`D0E30D90F87EE5BD7BDC0F9EF07B3343413A140A3B8F0C2BA740897F584D1DCE`.
Collector `20261129T153159Z-54572-9103bcd357c64543b5fcdb35b1ede553`
transcript SHA-256 `A1AFAB7A5DD32AE0B3ADCC948DB68BB2C6729AB4F4EA78CB54992518B7624D3F`.
The scoped runner returned 2 and the desktop cleared at 16:32:52 CET.

## Hosted qualification on the fixture merge

[Run 46276927454](https://github.com/RedSalamanders/RedSalamander/actions/runs/46276927454)
froze source `d4b8a257312a9057a7d73c6aad821744f23fc0af`, version
`7.0.1171`, and native-input digest
`a1acec8844cfd9bbddef01d12422bcfb4bfa9d67fa47653d313e86985f716ce8`.
The verified admission artifact is `15317330657` with ZIP SHA-256
`C1E0DF60D6837AB614165ED5FA65D5B128465F25F9A20D9777583F929AD4FCF5`.
The x64 build completed at 17:08:23 CET and the ARM64 build at
17:10:26 CET. Both builds passed.

[ARM64 regression](https://github.com/RedSalamanders/RedSalamander/actions/runs/46276927454/job/141395186074)
ended in failure at 18:34:30 CET. The original Commands selection
recorded 963 passed, one failed and six skipped. The extra skip was the
Preferences category churn case after the desktop foreground changed.
`cmd_viewer_space_hover_does_not_rebuild_static_cache` failed at hover
sample 29. Its isolated retry failed at sample 93. Both recorded zero
hover and tooltip identity and a `ConsoleWindowClass` window at the
physical pointer. The isolated retry passed the initial idle-cache
witness before this failure.

The settings parent and all four private children passed, each selected
child at 1/0/0. The repaired non-activating ViewerSpace lifecycle child
also exited 0 and verified the initial Done model, the directed
mouse-move isolation and the presented Done bitmap before refusal.

Before the hover retry, stock preparation closed a positively identified
WSL startup process and verified its retirement. The outer guard later
refused foreground replacement over an unclassified console PID 9756.
The console path digest matched the earlier unidentified console. Its
exact test-job membership and producer were still unavailable. The
pointer observation identifies a window class. The later console's
identity alone cannot bind that pointer observation to the same window.
File Operations and the remaining interactive viewer suites did not
qualify in this ARM64 job.

ARM64 log archive `20261129T173618Z-52904-fbcfd8b90ae14bdfb20dfc376f710b8a`,
SHA-256 `EC08DD0F1EDB19C502A7227049E5E046EF4CBD0695B817F4C4019A54B953956F`.
[Raw ARM64 artifact](https://github.com/RedSalamanders/RedSalamander/actions/runs/46276927454/artifacts/15320594730)
archived as `20261129T173634Z-58072-437a7aae4cee4b01b69f4a01dd7fb865`,
SHA-256 `D8D2A037635DEE0E30FF76B90D4BDEB1DA4795F51C44EDEB0AC6F1ACA9926FBB`.

The stock-preparation audit records `C:\Windows\System32\wsl.exe` as the
image for PID 10944. It validated the four startup arguments and retired
that process at 17:27:55 UTC. The later refusal recorded PID 9756, created
at 17:28:25.7126595 UTC during the Commands retry. Its SHA-256 digest
`95a9bdfa9774cbec665bce075b37ff65cb5cf6f70e0286eabad32eb453fdfbd1`
matches the UTF-16LE bytes of the exact audited WSL executable path. The
later process had a different PID and an unavailable parent handle.
Its command line, creator and exact test-job membership remain
unverified. The pointer obstruction and outer retirement still have
separate window observations.

The original Commands result SHA-256 is
`8F0318159926615EEC671DD0CEAEE56EDEAC147C84CC0919C9CCEB4B68903CE4`.
The isolated hover result SHA-256 is
`2DBA99010B31B5DF689CDF4318261D05972FBB7F1F412CBBDBF40D8759074415`.
## Hosted x64 regression and replays

[Native run 46276927454](https://github.com/RedSalamanders/RedSalamander/actions/runs/46276927454)
tested `d4b8a257312a9057a7d73c6aad821744f23fc0af`. The
[x64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46276927454/job/141395186077)
built test-enabled Release and reached a terminal regression failure.
The native run recorded 3,051 passed, one failed and 71 skipped. The
original Commands order recorded 964 passed, one failed and five skipped.
`cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation` failed while
reopening the exact published archive through the archive provider. It passed
the isolated retry and all three shuffled orders. The runner still classified
the Commands entry as a blocking isolation/order regression because the
shuffles had other failures.

| Commands attempt | Passed | Failed | Skipped | Failed witnesses |
| --- | ---: | ---: | ---: | --- |
| Original | 964 | 1 | 5 | Pack archive reopen |
| Isolated retry | 1 | 0 | 0 | None |
| Seed `1546250464` | 963 | 2 | 5 | Keyboard Assign setup, queued FolderView paint timer after warm quiescence |
| Seed `1941029980` | 951 | 14 | 5 | Keyboard Assign setup and 13 other Commands cases |
| Seed `426157067` | 963 | 2 | 5 | Keyboard Assign setup, Find persisted sort setup with zero files scanned |

File Operations recorded 294 passed, zero failed and 36 skipped. Viewer PE,
Viewer SQLite, and the Viewer Text Find and Go To desktop checks passed.
The combined native test gate and production jobs were skipped.

The x64 job log is archived as
`20261129T185053Z-64048-2398dbebfe9f44b9abb1facba7daeaba` with SHA-256
`961D11D94B2AF9F47E6B16E37A5EC2A40D043B5DA99421D09E7640E94C261EE0`.
[Raw x64 artifact](https://github.com/RedSalamanders/RedSalamander/actions/runs/46276927454/artifacts/15323689037)
is archived as `20261129T185052Z-44092-5b6ff8eda972444a81ca471f9e573f62`
with ZIP SHA-256
`21DD1098150A07FDD4638C825D3C9BB66D59E3F5730AE69FC46CEE8A62202AEB`.

| Commands trace in artifact | SHA-256 |
| --- | --- |
| Original `2026-11-29_165004` | `C44D5DC6167D1AA8F22B2B2613BAF3157FB1F9C0C86E8A89984F0719C6BFDB0B` |
| Isolated `2026-11-29_165012` | `4B1A906648996276FAA4558F5EC2185DE070E02EEE61E88609314DB8DC2D35F4` |
| Seed `1546250464`, `2026-11-29_171419` | `37729A814DE3952515F271A206315F66B45EB494A840168665D4DA0FA4EFFA39` |
| Seed `1941029980`, `2026-11-29_173923` | `8CF33EC5BDA18E94FAD04598A849627EC64739BE8ADA6D01B59D41F16540D49D` |
| Seed `426157067`, `2026-11-29_180345` | `52AFE1AC30A97B01108A4235FF358A98CB5D1135EF13EF274F52B81911ACFE99` |

The local x64 Release focused selections ran on
`43bdc619fb6a4bedc21021d0050d3d6ee7a61678`, the tested combined fixture
source integrated by `d4b8a2573`. Receipt SHA-256 was
`661de17ed4370d9dc7d1d9f2f0672891c5cd07cbb0312d926d49ac90c92803af`.

| Local selection | Verdict | Native run | Collector | Native result SHA-256 |
| --- | --- | --- | --- | --- |
| Pack archive reopen | 3 passed, zero failed or skipped, non-activating | `20261129T185227Z-53988-577ac7b632cf441199511429d7278c7c` | `20261129T185225Z-75840-b1d566200b354edc8247293d9de1cda8` | `67F7E5417A4D7797C32116906FBBC79BAAA560604474FA09FC4F08CABA080E5B` |
| Keyboard Assign | 2 passed, zero failed or skipped, focused | `20261129T185419Z-46420-e740d82de49c4511b91eef62b09055c5` | `20261129T185417Z-75332-aec22b3da758479298f0df9e50a9dd23` | `ED32FC0A19F5180D1D4E1B07D920920AFEEE3BA014F2EEDD83D0F4B82E932B6C` |

The focused selections exited 2 under the canonical scoped runner and
left the repository verdict unevaluated.
### Local replay of hosted seed 1546250464

The local replay completed on the same test-enabled x64 Release receipt.
It returned 963 passed, two failed and five skipped. All 970 case names
and both the order and identities of the five skips matched the original
hosted seed. Keyboard Assign failed the same filtered single-row setup
witness. FolderView warm quiescence and the Pack round trip passed.
The local address-bar Paste command left its selected text unchanged
despite unchanged owned focus, full edit selection and the seeded clipboard
text being present immediately before dispatch. That case passed in the
hosted seed.

The hosted self-test trace records FolderView probe trial 4 with quiet
return, a pending timer, zero recorded paints and zero product render
delta. The following independent late probe was not reached in that
hosted attempt.

Native run `20261129T185547Z-23596-631fafd87b274d869c6a947c1b12f489`,
collector `20261129T185546Z-67756-27e741f52ca94d7198497298bd8a478c`.
The canonical runner exited 1 and the contained desktop replay drained
at 20:23:57 CET.

| Local seed artifact | SHA-256 |
| --- | --- |
| Native result | `CAD3EBA56A956A8A07E9543CB743F487D672DA4B8E6EDD114ED007CC096A7E6F` |
| Commands trace | `22C802E2D5A9C9F213CA885E75BCE542AD0FDBE5FAA3D12EAE121C9C9893A019` |
| Collector summary | `7C49F66FEDA69E9ACA281FA49FAE90025344ACA31E5359FD0ECA02184F73842E` |
The two focused address-bar Paste repetitions passed on the original
receipt with zero failures or skips. Native run
`20261129T192413Z-81840-3fc3ddb7f3824ef399722dd567b4d692`,
collector `20261129T192411Z-73712-70fccfafb8074469b71fe364cb4ce40c`.
Result SHA-256 `D463790CBAFE10B6976172F41F030D1E52C64FEF6E55425D9B2D575AE106266A`.
The canonical scoped runner exited 2 and the desktop cleared at 20:25:09 CET.
## Corrected Commands fixtures

Test-enabled x64 Release `9e3d52416078386d1ed0e9c447f8a8f0791b8c31`
rebuilt with zero warnings and errors. The initial candidate at
`314df1932` had a Pack witness variable-shadowing warning. The corrected
build verified receipt
`8b832905547f33044fbce656053a824ef8d68776f4cea8f749f21e1a7a68c829`.

The Pack round-trip fixture now checks the archive provider and exact
mounted path for each non-cancelled tree scenario. All three
non-activating repetitions passed with zero failures or skips. Native run
`20261129T194320Z-79616-d66ecf22baaf468b995e94322ecd1419` and collector
`20261129T194319Z-12244-63da23b495334967b5c867de2344c9c9`.
Native result SHA-256
`4F5CF6698A32F958FF9F8AEAE076D00CA5584F0891728E5F26F76A8473934187`.
Canonical scoped exit 2 and natural drain at 20:44:26 CET.
Keyboard Assign now seeds and restores the synthetic shortcut settings.
It records the final category, search, row and capture state on failure.
The FolderView fixture observes a real queued timer at each sampling
point and requires paint before the helper returns. Both cases passed
three focused repetitions with zero failures or skips. The recorded
FolderView witnesses cover 15 observation trials and three independent
commit trials. Each recorded a queued timer, one observed paint, a
positive render delta, zero timer/wait errors and an empty timer queue at
return.

Native run `20261129T194438Z-81424-39821f23b14040a5927e610963644275`,
collector `20261129T194436Z-70232-8e233368409e4395958c285d251c9a5f`.
Native result SHA-256
`4471BA0A39EE576F88C10BD112D8F1886FDBB933DF5A1DCCA70E6FCE1660D2D0`.
Global trace SHA-256
`EEEA1070EA60FF284E464835B279AE5B92DF5B104EDDF17C030184822CC15097`.
Canonical scoped exit 2 and natural drain at 20:45:43 CET.
### Corrected exact-order replay

Local x64 Release `9e3d52416` replayed `1546250464` with all 970 case
positions and five skip identities identical to the hosted shuffle. It
recorded 964 passed, one failed and five skipped. The global trace
recorded two inherited Find Function Bar bindings at Keyboard Assign.
The fixture's private default shortcut settings restored the expected
single row and the case passed. Both Pack and address-bar Paste passed.
All six warm-quiescence probes observed one real paint before return.

The remaining failure was `folder_view_focus_invariant_generic_rebuild`
at the Filter removal `GenericSuccessor` reason witness. The focus
and visible model reached the expected `c.txt` checkpoint. A later
enumeration can record the surviving identity before a pumping wait
returns. The filter witness now uses the same enumeration-completion
boundary that the case already used for Hide Selected.

Native run `20261129T194603Z-4128-cb6df53e1ffd47e28441093e8300a419`,
collector `20261129T194601Z-77680-601cdedfb2434996807ee8ef2d371618`.
Runner exit 1 and natural desktop drain at 21:13:18 CET.

| Corrected seed artifact | SHA-256 |
| --- | --- |
| Native result | `325651D3AF294033E855D117D8763CC0A15607C38A9F40F5AE7C371BE95E40E7` |
| Commands trace | `431570BA27ADE4F5CBFD1430A4ADE76019D604A1A881DBC9802EE2661AEA51E2` |
| Global trace | `EC353F5329A121FFDCBE548555B38126633274F011A4365F8D2ACF758F41880F` |
| Collector summary | `A5EB0C9336AEB84A1384C00333DE7941B779A8D33353A05880000065ED059C9E` |
### Final filter repair and combined focused checks

Exact `902538ecdbc31e0045e6b94f2c0632c20e8ff339` completed a full
test-enabled x64 Release build with zero warnings and errors. Verified
receipt `e511d801bd923f9a88481a726ae1df737e9201e1922c0fb04f0c2f6f2ed2906a`.

| Selection | Result | Native run | Collector | Native result SHA-256 |
| --- | --- | --- | --- | --- |
| Filter repair, timer drain and Keyboard Assign | 9 passed, zero failed or skipped | `20261129T202152Z-69804-9dc6b6e40f8743979df76091463767e7` | `20261129T202151Z-75548-abcbbcacb54d42a3a52e35cf03b35d08` | `58ACAD9AD1AEFDC164F320F7D71390F7F4B756CB6A96F11A774BF0DE774ED732` |
| Pack mount and ZIP/7z round trip, non-activating | 3 passed, zero failed or skipped | `20261129T202314Z-83152-ec0b337828114ce79f79042ef3fb8b84` | `20261129T202313Z-59724-0944fd000c514f55aec5f13136b16715` | `8C1EA0A50E9501FA026B289E0BEDD0F2A8D06B1D35799B899867F06D5EBADAC3` |

The filter-repair callback captured `GenericSuccessor` on the first
matching completed enumeration in each repetition. The settled reason
also matched in these focused runs. All 18 timer probes saw one paint
and a positive render delta before the helper returned. Focused
global trace SHA-256
`C066B7B5F2E910E1F1C22490F60AE744864CB100E834FE7899B9E4B059737A21`.
Both canonical selections exited 2 with repository qualification
unevaluated. The desktop checks drained at 21:22:57 CET. The separate
non-activating runner drained at 21:24:09 CET.
## Hosted qualification after the fixture corrections

[PR #444](https://github.com/RedSalamanders/RedSalamander/pull/444) merged
at `9a1ab1f901ea2c2b74b07bfa43143bd47ec32e85`. The reviewed head
`12bcca0edd7988aaf966960d67aab068c5b1385a` passed all five protected
checks. Its native inputs match the focused build's `902538ecd` source.
The [CI coordinator](https://github.com/RedSalamanders/RedSalamander/actions/runs/46306783219)
dispatched [Qualify main Release 46307344812](https://github.com/RedSalamanders/RedSalamander/actions/runs/46307344812)
for that exact merge.

Native admission froze version `7.0.1186` and native input SHA-256
`5115dad69c446a7b297de549583d7f272f6552ea0537493b6f57a0b84705ac7b`.
The [admission artifact](https://github.com/RedSalamanders/RedSalamander/actions/runs/46307344812/artifacts/15328258083)
is archived as `20261129T203717Z-33312-e35d2e76a01f4ee5a24725f508434012`.
The ZIP SHA-256 is
`59C398BD0778CCCA6193D8B8DC0214D8AD3DC4F4F7C954DF55A1278E7E0404B4`.

The x64 regression job is
[141485855664](https://github.com/RedSalamanders/RedSalamander/actions/runs/46307344812/job/141485855664).
The ARM64 regression job is
[141485855679](https://github.com/RedSalamanders/RedSalamander/actions/runs/46307344812/job/141485855679).
Both started at 21:36:08 CET. The [changelog fold](https://github.com/RedSalamanders/RedSalamander/pull/445)
merged at `630920d91f9b6cfbcd7564c085c4d6006cba42ec` after the source
was admitted, with only the generated changelog and three fragment
deletions.
The x64 test-enabled Release build passed at 22:09:59 CET. Its combined
regression and Release assertion probe step started at 22:10 CET.
The ARM64 test-enabled Release build passed at 22:12:58 CET and entered
its combined regression and Release assertion probe step at that time.
### Hosted x64 regression passed

The x64 regression and Release assertion probe succeeded at 23:35:44 CET.
The exact [x64 result artifact](https://github.com/RedSalamanders/RedSalamander/actions/runs/46307344812/artifacts/15333211252)
binds `9a1ab1f901ea2c2b74b07bfa43143bd47ec32e85`, Release
`7.0.1186` and the admitted native input digest. It reports 3,123
registered, 3,052 executed, zero failed or unexpectedly skipped, 71
expected skips and a passing assertion probe. The archive is
`20261129T223621Z-70420-98cbaca3aa3e40e9981ade8c1472d891`, ZIP SHA-256
`CD10C86715B66613EF92D2EB25C5623E592B207A4FE6E241B6096F1491277B76`.
The terminal x64 job concluded success. The canonical Commands trace
contains one attempt with 970 cases, zero failures and five expected
skips. Pack archive reopening, Keyboard Assign, FolderView warm
quiescence and FolderView filter repair all passed in the original
hosted order.

The terminal job log is archived as
`20261129T223939Z-68276-d14f1e1b24bf4aaaa605965c3cb19d77`, SHA-256
`B8BFEA7D0282299CD44234C77833A5D988EB7FCAEC1DF342983BABB12DBD57AF`.
The [full x64 evidence](https://github.com/RedSalamanders/RedSalamander/actions/runs/46307344812/artifacts/15332873299)
is archived as `20261129T223938Z-80604-8697a9e5702e47468a5b274ecb1da12c`,
ZIP SHA-256 `EA3C84B9EE511997A5982B397993D04AC25E1E7B111AB476EE318C83AD15DE5B`.
### Subsequent integrated source

Main then incorporated [PR #435](https://github.com/RedSalamanders/RedSalamander/pull/435)
at `cd52431c06fa1dfeaef6a6a12244288e83fa287b` and
[PR #443](https://github.com/RedSalamanders/RedSalamander/pull/443)
at `64a44b62b7c299b638cf743c77369593e6d9d646`. The integrated delta
includes non-activating File Operations input and additional Keyboard
Assign fixture changes. [Native run 46315157596](https://github.com/RedSalamanders/RedSalamander/actions/runs/46315157596)
on that exact later source is pending in the serial main qualification
queue. The recorded x64 acceptance above belongs to `9a1ab1f90`.
### Hosted ARM64 retirement failure

[Native qualification 46307344812](https://github.com/RedSalamanders/RedSalamander/actions/runs/46307344812)
completed with x64 success and ARM64 failure. ARM64 Commands exited 0
with 965 passed, zero failed and five skipped. Its original attempt
passed Pack archive reopening, Keyboard Assign, warm quiescence and
FolderView filter repair.

The contained File Operations child exited 0 at 00:45:25 CET on
2026-11-30 with 293 passed, zero failed and 37 skipped. The extra skip
compared with x64 was `Fairstream_StorageKindProbed` because the volume
reported unknown storage kind. The subsequent hosted desktop retirement
refused to replace the new foreground owned by PID 7244. The image
digest
`95a9bdfa9774cbec665bce075b37ff65cb5cf6f70e0286eabad32eb453fdfbd1`
matches the audited `C:\Windows\System32\wsl.exe` path.

The preparation audit separately verified the startup arguments and
retirement of WSL PID 3856 before File Operations. PID 7244 was created
at 00:44:33 CET, after that preparation. The later command line, creator
and exact test-job membership remain unverified. The boundary refused
foreground replacement at 00:45:25 CET. Later interactive viewer tests
and the ARM64 assertion probe did not qualify. The combined test gate
and production jobs were skipped.

The terminal ARM64 log is archived as
`20261129T235317Z-69768-a35ce33ba8af4256a52a36fdc7aca3b3` with SHA-256
`5D652E23EF8B65939E7681FF2FEB2DD629FDFCD5CEC1FCBF9096192BE7FBCFFE`.
[Full ARM64 evidence](https://github.com/RedSalamanders/RedSalamander/actions/runs/46307344812/artifacts/15336235426)
is archived as `20261129T235330Z-76588-5708269af9104d8d8f116d9bf6622a79`,
ZIP SHA-256 `09981EC9343D03F54C9A3F929D6D9F5D16735F1FABE385013938734B621ADAC7`.

### Admission of the subsequent combined source

[PR #447](https://github.com/RedSalamanders/RedSalamander/pull/447)
recorded the x64 result in `a813d8ef98e477ca907edc02e2b277c4b3d5a0dc`.
The shared input reader measured identical SHA-256
`e80a8d2c2b571fb93227a0ddafcf72401bac5ac33da97e7f0b7aa40c294b1419`
across 1,433 native inputs on `64a44b62b` and `a813d8ef9`.
The earlier queued `46315157596` reported
`superseded` at admission after main advanced.

[Qualification 46322076068](https://github.com/RedSalamanders/RedSalamander/actions/runs/46322076068)
admitted exact `a813d8ef9` at 00:54:18 CET for Release `7.0.1207`.
ARM64 job `141544221972` and x64 job `141544222085` are running.
The [admission artifact](https://github.com/RedSalamanders/RedSalamander/actions/runs/46322076068/artifacts/15335626877)
is archived as `20261129T235557Z-20664-d9454e0711f348678bfe045db25f7fa9`,
ZIP SHA-256 `3B8A54B14B1CD01379B1DB33ABD87BDFEA1F8D7A40856C351C227E652ED211CE`.
The [grouped changelog fold](https://github.com/RedSalamanders/RedSalamander/pull/446)
merged at `ca94569735a223f899c6a2c2e325450b8f9c1eb0` after admission.
Its reviewed head passed all five protected checks. The projected tree
and published tree matched, with only the generated changelog and four
fragment deletions.
### Terminal qualification of the combined source

[Run 46322076068](https://github.com/RedSalamanders/RedSalamander/actions/runs/46322076068)
finished with x64 success and ARM64 failure on exact
`a813d8ef98e477ca907edc02e2b277c4b3d5a0dc`, version `7.0.1207`.
The x64 build passed at 01:28:49 CET and the ARM64 build at 01:29:54 CET.
The exact [x64 receipt](https://github.com/RedSalamanders/RedSalamander/actions/runs/46322076068/artifacts/15341230843)
reported 3,052 executed, zero failures and unexpected skips, 71
expected skips and a passing Release assertion probe.

Both native Commands traces recorded 965 passes, zero failures and
five skips. Pack archive reopen, Keyboard Assign, warm quiescence and
filter repair passed in the original case order on both architectures.
The owned ARM64 Commands process exited 0 at 02:47:59 CET. The
outer desktop guard refused foreground replacement over PID 1580 at
retirement. The image digest matches the Windows WSL executable path
recorded in the earlier audit. The process was created at 02:47:06 CET.
Its command line, creator and exact test-job relation were unavailable.
The ARM64 File Operations and later viewer entries remained unexecuted
and the Release assertion probe did not qualify. The combined test
gate and production jobs were skipped.

| Archived output | Archive identifier | SHA-256 |
| --- | --- | --- |
| [x64 receipt](https://github.com/RedSalamanders/RedSalamander/actions/runs/46322076068/artifacts/15341230843) | `20261130T015540Z-72652-ce14944f15034cc9a9d0e1c774bcd732` | `E97D10B630180550DAA55B82A0CE4E1D00152B73412DC23DB8DA3AA3AC69E16E` |
| [x64 test artifact](https://github.com/RedSalamanders/RedSalamander/actions/runs/46322076068/artifacts/15340602085) | `20261130T015700Z-85644-7a9b4309decd4ce9a5efa8ec4d3c94e8` | `BB9C63C4F10961C2243D723958ECF025E917069886628FB5A6C834E117C601A1` |
| [x64 job log](https://github.com/RedSalamanders/RedSalamander/actions/runs/46322076068/job/141544222085) | `20261130T015701Z-77116-2dfd646f0bbb46f39d43b248735f8548` | `4D6E5D250033EDD20A98FEE8ABC597D7B05E416E98859D0417F72D9CBEADB24E` |
| [ARM64 test artifact](https://github.com/RedSalamanders/RedSalamander/actions/runs/46322076068/artifacts/15340936429) | `20261130T015700Z-68888-f28dcf3d10c64095b820e85c1e287963` | `D176E3B63983BA1C13D9E0C0B89F2E2F003B60463D8CFDDA53B0034D1BCD017B` |
| [ARM64 job log](https://github.com/RedSalamanders/RedSalamander/actions/runs/46322076068/job/141544221972) | `20261130T015701Z-5848-cba954d9ed5d4efe9390094537dd8b47` | `3F8668F698BC87B120AF1F1BFF2B83637B3B91642816C933ADB4671C5EE6D1B7` |

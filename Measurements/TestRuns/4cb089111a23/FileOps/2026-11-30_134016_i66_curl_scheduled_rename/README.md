# I66 live FTP, SFTP and SCP Rename

The test-enabled local x64 Release build at
`be75bda8669ad4b8e610fb786d749b2c104adac7` passed with zero warnings and errors.
Every live launch verified receipt
`8cd0281e551ad00cc54568286851240db95f20a09d0321381a39065a38ee8711`.
The runner used fresh non-activating selections in the registered test sandbox.

| Selection | Owned run | Passed / failed / skipped |
| --- | --- | --- |
| SFTP `Phase16_RemoteSftpInlineRename` | `20261130T123710Z-128664-2ac37b8f554a4197a4f59ddca26067f4` | 3 / 0 / 0, including setup and cleanup |
| FTP `remote_ftp_native_rename` | `20261130T123812Z-128664-b730938c53f148908d19df003e60e804` | 1 / 0 / 0 |
| SCP `remote_scp_native_rename` | `20261130T123917Z-128664-c01a24d41a964741a709df5413dce197` | 1 / 0 / 0 |
| FTP `remote_ftp_continue_on_error_partial` | `20261130T124016Z-128664-bf27b5538a33461e8ec1970efcc716e1` | 1 / 0 / 0 |
| SMB `FileOps_SmbMixedMove` | `20261130T124132Z-74860-8790271d6d244491817c7982c25a918d` | 3 / 0 / 0, including setup and cleanup |
| Standalone FileSystemCurl | `20261130T124231Z-74860-42b277047d8049f38632d9678f257dc2` | 1 runner entry passed, exit 0 |

FTP and SCP each passed their native Rename assertions and the shared File Operations
scenario. The File Operations checks covered inline file, case-only and folder Rename,
two-row Batch Rename, and recursive Change Case of a file, folder and child. They also
verified occupied-name refusal with both payloads intact, cancellation before dispatch,
and refusal of a vanished or changed source. The fixture checked the returned typed
results, exact spellings and payloads, and removed its known files and directories.
The last FTP replay returned the expected partial result for Copy, Move and Rename.
A separate read of the approved backing share found no generated FTP partial or Curl
Rename fixture directories. Each run verified the installed settings digest and retired
its isolated definition before archival. The focused runner returned its partial-scope
exit code 2. The case reports above establish the local live results.

## Observed timing and failure recovery

The SFTP trace records 131,282 microseconds for two successful Batch Rename rows and
191,216 microseconds for three successful Change Case rows through the central plan.
The known occupied target returned success from the exact-name attribute probe and
failed preflight before the scheduler. The SFTP fixture's exercise and cleanup took
2,060,388 microseconds. These are diagnostic measurements on one live fixture.

Before the caller-side resolution change, two owned snapshots placed the window thread
in the bulk scheduler wait and the authenticated partial case timed out.
[Original hang and retired fixtures](../2026-11-30_093439_i66_bulk_ftp_hang/README.md)
The first live scheduled attempts preserved all fixtures on occupied-name refusal but
failed a test assertion about the no-mutation result. The next SFTP run
`20261130T122250Z-113912-d0d4916bc2e94543b41eef82e8441161` passed two Batch Rename rows
then reached an invalid path during recursive Change Case. Its trace showed the host had
probed the enclosing directory because the typed Curl route omitted the backslash that
Windows appended. The corrected route normalizes both separators and keeps the selected
parent through preparation and execution.

## Hosted fixture follow-up

[Hosted run 46390117438](https://github.com/RedSalamanders/RedSalamander/actions/runs/46390117438)
passed x64. The recovered ARM64 Commands report contains 964 passes, one failure and five skips.
`cmd_viewer_space_hover_does_not_rebuild_static_cache` found a console window under the pointer.
The hidden-console follow-up merged in [PR #458](https://github.com/RedSalamanders/RedSalamander/pull/458)
and its baseline is [run 46419419739](https://github.com/RedSalamanders/RedSalamander/actions/runs/46419419739).
The same earlier log contains Git line-ending warnings from fixture setup. The validation test
repositories now choose LF through their own Git configuration.
The local suite at `a82cc84e89983e67cdbe7eaebf1f4463ac1c8b17` passed all 31
validation fingerprint checks with zero line-ending diagnostics under an isolated
global Git config enabling automatic CRLF conversion and CRLF checkout. Raw Pester
evidence is in `20261130T122426Z-128732-ab9571658dc548bbb20cd9a756e5b01e`.
Integrated hosted native acceptance remains open.

## Integrated local PrePush

The x64 Release non-activating PrePush on `7ad38efe0df23afef88a7c91437d507c61540259`
recorded 1,835 passes, one failure and 32 skips across 14 entries. The terminal run is
`20261130T125417Z-137180-b42de59744d044eeadd49cc509a6d272` with the post-toolchain build
receipt `d7e10e12e7d32e6adc13eb997a160a2c01c30f1095981215f731ff7a88606332`.
The sole failing Pester case was
“keeps stock baseline snapshots minimal and enriches only the captured Unknown refusal
with unchanged authority.” The source assertion predates PR #458's observation-only
`HiddenWsl` classification and rejected the expanded list. The correction names that
classification in the exact list and retains the existing diagnostic and refusal
assertions. The report contains no local interactive desktop coverage.
The corrected group passed six checks with no failures or skips in focused Pester
run `20261130T135501Z-90272-76082844965845ad80953888a198efd6`.

The preceding hosted x64 CI on `852fbfa8e` also failed that sole stale assertion.
Its complete report has 3,063 passes, one failure and 73 skips in
`20261130T131040Z-4948-4b6074ca31a3441785f83ac9d932077b`. The corrected
assertion and the Curl route landed together in [PR #460](https://github.com/RedSalamanders/RedSalamander/pull/460).
[Preceding x64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46419419739/job/141850783244)

All protected PR checks passed. The published merge `907088a0e` has the exact
candidate tree. [Integrated qualification](https://github.com/RedSalamanders/RedSalamander/actions/runs/46438009307)

The corrected local run `20261130T135620Z-67756-8b0696ba7e704e32ad444998fe58531e`
executed 14 non-activating entries on `1ad7fcb67` with 1,836 passes, zero test
failures and 32 skips. General tooling passed all 1,536 checks. The final
aggregate was FAILED with no promoted entries. The archived initial workspace
snapshot used comparison base `6ad517446` and included 37 changed paths.
A fetch in the other worktree advanced the shared `origin/main` ref.
The final workspace snapshot still named the same tested HEAD and engine but used
merge base `1ad7fcb67` and had an empty change set. The exact merged replay
uses the immutable comparison SHA to hold the scope through finalization.

The exact merged replay on `907088a0ec34ea299481f1524da4f593bc8a0790` used
`6ad517446e91fabf3848b084dc4a5863dfe0f2dc` as the immutable comparison base.
Run `20261130T150734Z-94512-7554460d1068410eadac3ddb64258644` recorded
1,836 passes, zero failures and 32 skips. All 14 selected entries promoted and the
change verdict was PASSED. The initial and final workspace snapshots have the same
identity. The final build receipt is
`008b79091c16eb7afbe93fc0efd1ff7c2823652287b3bc474157c76e95ab5455`.
The four desktop entries are outside this local selection. The repository verdict is
NOT_EVALUATED and exit code 2 is the expected restricted-scope result.

## Preceding hosted ARM64 timeout

The ARM64 job on `852fbfa8e` built test-enabled Release and entered the native
runner. The retained Commands report recorded 962 passes, three failures and five
skips. The host-services test lacked the active pane filesystem or path it needed
to dispatch the missing-viewer request. The throughput detail test recorded a
foreign console in the foreground before Enter. ViewerSpace hover recorded a
console under the pointer. Neither record identifies the console owner sufficiently
to attribute it to WSL. The old general tooling entry also failed on this tree.

The outer PowerShell invocation reached its 18,000-second deadline with the
File Operations entry still running. The retained parent ledger
`20261130T131804Z-10968-2e9aa702bb994ecc9e412e6684b5a947` has no terminal native aggregate
and does not identify a stalled File Operations case. These are results for the
preceding baseline. [ARM64 job and evidence](https://github.com/RedSalamanders/RedSalamander/actions/runs/46419419739/job/141850783286)

The [next run](https://github.com/RedSalamanders/RedSalamander/actions/runs/46438009307)
admitted exact `907088a0e`. The generated changelog fold in
[PR #462](https://github.com/RedSalamanders/RedSalamander/pull/462) merged at
`2ab3cce38` after that admission.

[PR #464](https://github.com/RedSalamanders/RedSalamander/pull/464) repaired the
older host-services case. The test owns its Local
filesystem and sandbox path for the missing-viewer request on `4f1ea29f2`.
The test-enabled x64 Release build had zero warnings and errors. The exact
focused run `20261130T183614Z-61056-450e2dda077041808920dafd548c355e` passed
one case with zero failures or skips and normal child exit. Its build receipt is
`7041db7ac558fde21337166af0d2df53da29ca8027ed072deaadab23fe7d36cb`.
Formatting changed only whitespace and `eb59247c1` rebuilt with zero warnings
and errors. The protected merge is `3d4f6ad05`.
The integrated hosted run continues to test the previously admitted source.

## Integrated hosted x64

The [x64 job on exact merge `907088a0e`](https://github.com/RedSalamanders/RedSalamander/actions/runs/46438009307/job/142075476446)
completed native CI with 3,061 passes, two failures and 74 skips. Commands and
File Operations each reproduced their original case failure in one isolated retry.
The [canonical archived report](https://github.com/RedSalamanders/RedSalamander/actions/runs/46438009307/artifacts/15422267726)
is under `20261130T191304Z-3736-70b3f395fbda4d53827eea56a471ca5d`.

- `file_operations_phase0_typed_contract_source_guard` matched an exact single-space
  declaration of the default `RenamePlan::origin`. The added aligned field changed the
  spacing. The check now reads the actual typed default and the existing matrix retains
  its real unspecified-origin rejection test.
- `FileOps_ProviderCapabilityMatrix` expected FTP to advertise slash alone. The shared
  FTP, SFTP and SCP assertion now expects slash and backslash, with slash preferred,
  as documented and exercised in the live pane path witness.

The hosted hidden-WSL source assertion passed. The added skip relative to the preceding
x64 report was the Fairstream storage-kind probe on an unknown virtual medium. ARM64
remains separate from this x64 result.

The test-only correction `88982aa4731709f0b0a9e736fcb2126e05d201c9` built
test-enabled x64 Release with zero warnings and errors. Both focused replays
used receipt `a62fba3d30e8c12ec8069c1ac27e79388fa4763d8dc33f287855f11ba1baadd9`.

| Selection | Run | Passed / failed / skipped |
|---|---|---|
| Commands typed source guard | `20261130T210718Z-118904-cb3ed822bf9a4922af890d3dc37aded6` | 1 / 0 / 0 |
| Provider capability matrix | `20261130T210820Z-118904-f14908b579df4d5daddeb808ebf43939` | 3 / 0 / 0, including setup and cleanup |

Both runners returned their focused-scope exit code 2. The protected
[PR #465](https://github.com/RedSalamanders/RedSalamander/pull/465) merge is
`b13ca3287`. Its hosted result is still separate from the older x64 witness.

## Integrated hosted ARM64

The [ARM64 job on `907088a0e`](https://github.com/RedSalamanders/RedSalamander/actions/runs/46438009307/job/142075476457)
finished with 2,321 passes, three failures and 63 skips. The original Commands entry
recorded 219 passes before its coverage check failed. The retained entry retry
finished 963/2/5 and reported a foreign console at ViewerSpace hover sample 37
and the stale typed-default assertion since corrected by #465. File Operations
reproduced the slash-only matrix expectation also corrected by #465.

The ViewerSpace child inside interactive Viewer PE exited with its expected zero
status and the owned job was empty. The outer desktop guard observed a different
foreground process and changed input, refused restoration, and stopped the suite.
The [archived ARM64 evidence](https://github.com/RedSalamanders/RedSalamander/actions/runs/46438009307/artifacts/15426501704)
uses run `20261130T190434Z-924-5f18934468834882aa428b93caaf3a96`.

The [corrected run 46515012061](https://github.com/RedSalamanders/RedSalamander/actions/runs/46515012061)
admitted exact `b13ca328721f017b2c158e50ce452362d6e58ed8` and started x64
and ARM64 regression jobs. Their terminal results follow.

## Hosted rerun on the Curl capability correction

[Run 46515012061](https://github.com/RedSalamanders/RedSalamander/actions/runs/46515012061)
tested exact `b13ca328721f017b2c158e50ce452362d6e58ed8`.
Both native Release builds passed. Both regression jobs failed, so the shared test gate
and production jobs were skipped. Counts are from the canonical archived reports.

| Profile | CI passed / failed / skipped | File Operations passed / failed / skipped | Commands passed / failed / skipped |
|---|---:|---:|---:|
| [x64 Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/46515012061/artifacts/15439450314) | 3,061 / 2 / 74 | 293 / 0 / 37 | 965 / 0 / 5 |
| [ARM64 Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/46515012061/artifacts/15439745907) | 3,058 / 6 / 73 | 294 / 0 / 36 | 962 / 3 / 5 |

The canonical x64 and ARM64 run IDs are
`20261130T222938Z-5132-46c40737cce942ae8efdf0945287e313` and
`20261130T222000Z-8196-65559963df48466eadce6c74efe82bdc`.
Both Pester failures reproduced. The R0e exact-case test refused the new Curl
separator assertion. The archive-failure test hit the same refusal before it reached
its injected archive error. The measured prefix and timing predicate matched the
previous reviewed source byte for byte. The change is in the untimed suffix.

The ARM64 ViewerSpace hover produced the expected tooltip and still owned the pointer
at sample 155, but the viewer had lost foreground. Its isolated replay also failed
at sample 128 when a `ConsoleWindowClass` window owned the pointer. The original
hover failure did not identify the foreground process.

The Filter bar reported that the mask left `a.txt` visible. Its wait could return
as soon as it saw `b.log`, which was already visible before the refresh. The
settings-save case reported exit `0xffffffff`. The original parent trace identifies
the failed child as mode `ordering` with PID 5324 and a signaled wait. The retained
four-child retry completed with zero exit and its own trace. Both isolated cases
passed. The original settings-save exit cause remains open.

The ARM64 interactive Viewer PE entry stopped after the Viewer Text combo child had
exited successfully and its job was empty. The outer guard observed foreign foreground
with unchanged input and declined restoration. The retry stopped on foreign
foreground and changed input after the ViewerSpace Escape case. The retirement
audit identifies the exact foreground HWND, thread and process from both failures
as the System32 WSL updater with verified process creation time and update arguments.
It recorded successful retirement of both windows after the native tests had returned
failure. The separate Viewer Text Find and Go To entries passed.
[Runner image issue](https://github.com/actions/runner-images/issues/14264)
[Proposed image fix](https://github.com/actions/runner-images/pull/15362)

The reviewed R0e source admission passed all 20 owning Pester checks on
`af82c357fa037bc6d81e3ca48c9bbfb0f81d1bc1`, including the two original failures
and altered-separator rejection. The approved local archive is
`20261201T065034Z-27156-2753c20d6fd24e0885d17811c41f31f0`.
[Focused tooling PR](https://github.com/RedSalamanders/RedSalamander/pull/467)
[Grouped native candidate](https://github.com/RedSalamanders/RedSalamander/pull/463)

## Local filter and Settings replays

The local test-enabled x64 Release solution at exact
`4eef280d73fbb329bdfd8ca3f993d66cb5c1ea52` built with zero warnings and errors.
It uses the same filter outcome check as the grouped change through the existing
pane-display helper. Both focused Commands runs used the verified build receipt
`a0124f557db9a6f23f78fc9048a0311a3734f08f76546a6d9d8ba1436cd2d24e`.

| Selection | Canonical run | Passed / failed / skipped |
|---|---|---|
| Inline Filter bar | `20261201T070356Z-34244-10236631d1014246bc475d362303178d` | 1 / 0 / 0 |
| Settings Save queue | `20261201T070450Z-34244-e48d465028994789b714d9b073d0a3e2` | 1 / 0 / 0 |

The runner used the normal desktop lease for these two selections and drained
at 08:05:35 CET. Both canonical results preserved the focused-scope exit code
2 and a `NOT_EVALUATED` repository verdict. Settings Save retained all four child
reports and the session-end metric. These local runs leave the ARM64 original
ordering-child exit cause and full native qualification open.

## Grouped candidate admission and merge

The [isolated run 46595253018](https://github.com/RedSalamanders/RedSalamander/actions/runs/46595253018)
froze exact `95cfe5b2c1beedd4d12f778b40bef41dc402ab7c` on controller `7d09f11a1`
and pinned engine `73bae6d`. Both native lanes stopped while rechecking the frozen
candidate. The engine step could not resolve `Resolve-CiCommit`, before either
compiler setup or regression. This is a shared shadow workflow failure.

[PR #463](https://github.com/RedSalamanders/RedSalamander/pull/463) merged through
the ordinary protected path at `7d9d893e498f53fec703bdd82e1d246ba705c349`. It includes
the R0e preflight, settled filter observation and hosted ARM64 hover diagnostics
and ordering. The merge tree is the frozen tree
`902ccbbc5cbe80347b1f028c10573426bbd5aaf7`. Main native qualification remains open.

## Hosted ARM64 WSL prerequisite

[PR #468](https://github.com/RedSalamanders/RedSalamander/pull/468) prepares the signed
Microsoft WSL 3.0.5.0 ARM64 package in the ephemeral hosted lane when the image needs it.
The test gate requires the installed version and an unchanged desktop ownership policy.
Both the package readiness verdict and actual Commands and Viewer PE results are required.

Read-only local checks verified the Microsoft Authenticode signature and the official
SHA-256 `0596d4e3f4df1d7c78eed39ac83576863a9fd663c90fac35f76ba7d2c8d79157`.
The MSI file table lists `wsl.exe` version `3.0.5.0`.
Archive IDs are `20261201T070441Z-57424-25254680184b43d08f3802e847445ea8` and
`20261201T071146Z-61548-d89a16c6b70a4b5ca7bfb2860fa268cd`.
All 136 owning tooling checks passed on `1b7558f70` in
`20261201T071330Z-55096-c8e3ac85a37742ae806e952e5e66f1c9`.
The compiler-free adapter, changelog validator and all protected PR checks passed.
The protected merge is `b694d33faf30ee98a4307e6c3b5219331157d043`.
The earlier [main run 46596771906](https://github.com/RedSalamanders/RedSalamander/actions/runs/46596771906)
passed both Release builds at exact `7d9d893e4` and entered both regression jobs.
That run precedes the WSL prerequisite.

## Local PrePush on the WSL prerequisite merge

The exact `b694d33faf30ee98a4307e6c3b5219331157d043` non-activating x64 Release
PrePush used immutable comparison base `7d09f11a1860cfd4f40f3243a1b8db7b8b8e5824`.
It built with zero warnings and errors and produced receipt
`38281ee0e7d9612c9575b5592da99a41694764bfa9159aeda95a58ac49a81bf7`.
The preserved run `20261201T072022Z-35980-62a06550af524d47b17a60171ecdd5a8`
reported 1,842 passes, one failure and 32 skips. Thirteen selected entries passed.
Four desktop entries were pending by design.

The one failed Pester case was `requests report-free specification validation in the actual Static phase`.
Its synthetic checkout had no `R0ePairedValidation.psm1`, which the grouped change added to
the executed Static branch. The fixture stopped before verifying report-free specification
validation. The previously failing two R0e tests passed in this run.

[PR #470](https://github.com/RedSalamanders/RedSalamander/pull/470) stages the
actual verifier and its startup module imports together with the reviewed native case.
The original report-free assertions and Static call remain in use. The Release Workflow
Policy and R0e selections passed all 63 tests on `479055fc54a55356e08b47d89723794f266ccccb`.
The focused archived run is `20261201T082145Z-39884-401c07b33b784daf80bd5306c8c6b47b`.
The compiler-free check asked for the three new derived fixture consumers to be
registered in the Tools inventory. The corrected head `9850bfc7e9bad6cb6f838b4d72b2fc7791c4225a`
passed inventory validation and all 63 selected cases in
`20261201T082619Z-64884-a5a7aab283c24d0ca5f490c8e5bb9db8`.
The checked merge is `7e5f8e4a60b72ea769836eaa4c3a155d34e2ad82`, which is
a queued hosted qualification source.

## Static fixture isolation

The exact `7e5f8e4a60b72ea769836eaa4c3a155d34e2ad82` x64 Release build passed
with zero warnings and errors. Non-activating PrePush archive
`20261201T083007Z-52720-c62476ccec6b445d85ecb889603f197b` used build receipt
`4ad54ea2805d30190ea98da25b7ba506db5ca063864886809c089f9eeefe396a`.
It reported 1,838 passes, five failures and 32 skips. The Static error from the
earlier run cleared.

The shared Pester session retained the fixture's module copies. Its later
TestSandbox and ValidationFingerprint checks reported multiple loaded modules.
Three Git capture checks also observed empty launch-audit rows. Keep this failure
separate from both the earlier missing-input error and hosted desktop interference.

[PR #472](https://github.com/RedSalamanders/RedSalamander/pull/472) executes the
real Static branch in a separate PowerShell runspace and verifies the parent
session's module paths before and after the call. Exact `0f5967347` passed
143 tests together from Release Workflow Policy, R0e, TestSandbox containment,
Tool Inventory and Validation Fingerprint, including all five failures.
The replay archive is `20261201T093316Z-32520-9494a53ef50340538719a5d358eb1bdc`.
The canonical Tools Pester selection passed all 1,543 cases with zero failures or
skips in `20261201T093530Z-27136-ae59d9d84fc24e51b4e208786c8d8247` on the same head.
The selected verdict passed and repository coverage remained `NOT_EVALUATED`.
[PR #472](https://github.com/RedSalamanders/RedSalamander/pull/472) merged at
`105c8af49f52dcb6065fe3c696baafb19954575d` after that pass and the protected checks.

## Grouped main run before WSL preparation

The [x64 Release archive from run 46596771906](https://github.com/RedSalamanders/RedSalamander/actions/runs/46596771906/artifacts/15473437238)
on exact `7d9d893e4` recorded 3,062 passes, one failure and 74 skips in
`20261201T080747Z-9448-a39bf3aaa7dd426db236e9f187625b50`. Commands passed
965/0/5, File Operations passed 293/0/37, and interactive Viewer PE passed 1/0/0.
The sole failure and its isolated entry retry both stopped at the missing
`R0ePairedValidation.psm1` in the Static-phase fixture. Both original R0e cases
passed.

The [ARM64 Release archive from the same run](https://github.com/RedSalamanders/RedSalamander/actions/runs/46596771906/artifacts/15489297118)
recorded 3,054 passes, three failures and 80 skips in
`20261201T075812Z-848-078c90385f9643a997c248e2fbf78c90`. Commands recorded
964/0/6. Settings Save, Filter bar, ViewerSpace hover and the mouse-opened menu
passed. The Preferences churn measurement skipped when its foreground changed.
Five opt-in ViewerSpace benchmarks accounted for the other Commands skips.

File Operations recorded 287/1/42. The secondary owner was destroyed after one
successful callback. The primary window, its state, source and destination bytes
were preserved. The sole failed comparison was foreground identity. The trace
did not identify the foreground process. The isolated retry passed every witness.
Seeds `1162952397`, `377653432` and `1651165616` passed the secondary-owner
witness and failed Terminal Facts and localized Completed text. Terminal Facts
assumed no existing application popup. Recording the localized marker exercised
production's bounded Completed history and could evict synthetic rows added to
the already-populated live history. The first and third seeds also failed the
stable hosted tree comparison of foreground or native focus.

Interactive Viewer PE failed during the outer desktop restoration checks after
the VLC Tab child and the ViewerSpace Escape retry. Both children exited zero.
The stock-retirement audit identifies the two observed foreign windows as the
WSL startup console, with process/window pairs `7300/0xFD037C` and
`10464/0x1FE0374`. Console launch ownership remains unproven. Viewer SQLite
and both Viewer Text dialogs passed. The older Static fixture failure reproduced,
and the combined test gate and production jobs were skipped.

[Run 46624194797](https://github.com/RedSalamanders/RedSalamander/actions/runs/46624194797)
admitted exact `105c8af49` with WSL package readiness and both Static fixture
repairs and started its x64 and ARM64 Release lanes. The generated [fold #473](https://github.com/RedSalamanders/RedSalamander/pull/473)
merged at `a7170eccb` after admission and all protected checks. Its tree changes
only the generated changelog and its five consumed fragments.

## Local seeded File Operations replay

Exact PR #474 head `ee463a675` built test-enabled x64 Release with zero warnings
or errors and receipt `cc5ba41739e5a9a8f6705c537eeb89e59a1261ed539503ae806785d824de1081`.
Seed `1162952397`, timeout scale 2 and no activation recorded 299 passes, two
failures and 29 skips in `20261201T130645Z-65832-c7efd75b88394d3f914d539b21110108`.
Terminal Facts, secondary-owner completion and stable hosted-tree focus all
passed. Within the Conflict Message Text case, the raw Completed popup checks
passed all 15 results in each language. The following diagnostic producer witness
failed its shared-history precondition because a fixture ID already belonged to
a retained completion. Exact `c64abb7a6` isolates that diagnostic ring, history
and Issues pane for the replay. The other failure was the independent-volume
control because this invocation omitted the sanctioned alternate-volume switch.
The marked `C:\RedSalamander.Perf` and `Z:\RedSalamander.Perf` roots were
rechecked as distinct local volumes for the next run. The desktop lease drained
at 14:43:46 CET.

Exact `c64abb7a6` built test-enabled x64 Release with zero warnings and errors.
Its accepted receipt is `9c6422ac0973c4c634f324cdb0447341196e0a97a571f46463e29d5d72e5ec59`.
The focused no-activation selection `20261201T135524Z-87120-a5a4f50f96c14816ba7bb54e0ff66c11`
passed setup, the whole Conflict Message Text case and cleanup. It verified
all producer sentences, including the real clipboard admission diagnostic,
in each language. Restricted coverage kept the repository verdict
`NOT_EVALUATED`. The corrected replay `20261201T135703Z-25608-736b15dfa33e47debdec10abcbc70edc`
uses the same seed and both approved local volumes.

[PR #474](https://github.com/RedSalamanders/RedSalamander/pull/474) passed protected
checks and merged at `99e863c60f04e741bf6b8f46d909411f17a5f437`. Its tree is
`bc5a01404100ba24d61ff01107e5e8751fdc725d`, identical to the focused head.
[Hosted run 46662284392](https://github.com/RedSalamanders/RedSalamander/actions/runs/46662284392)
is pending behind the earlier WSL-prepared run.

The corrected no-activation seed finished in 48 minutes and recorded 305 passes,
one failure and 24 skips. Terminal Facts, the whole Conflict Message Text case,
secondary-owner completion, stable hosted-tree focus, the independent-volume
control and ancestry marker proof all passed. Its sole failed case was
`Beeline_SameVolumeTreeMoveIsRename`. The instrumented successful submission
spent 12,058.829 ms in `fileops.plan.construct_us`, followed by 0.291 ms in
admission and no queue wait. The end-to-end assertion measured 12,125 ms for
Move and 1,984 ms for Copy. The worker's selected-root readiness took 46.457 ms
and the trace recorded one mutation with zero transfer bytes. The exact blocking
operation within construction was not captured. The same seed recorded a second
12,056.430 ms plan construction during the bridge Copy portion of the discovery
closure case. That case passed. The focused run's nine accepted plans peaked at
2.661 ms in construction.

The same source and verified binaries passed all three focused repetitions
in `20261201T144651Z-13980-8899e8984c9f4f8eb37f7a00d7cc3b77`. In run order, the
2,000-file controls recorded Copy/Move of 1,437/31, 1,484/16 and 1,453/31 ms.
Setup, case and cleanup passed on each repetition. This result preserves the
original seeded failure and limits the focused claim to those repetitions.
The last desktop runner cleared at 15:47:52 CET. The three local sandbox audits
had identical sets of 120 historical findings, with path/category digest
`9618385A164148C4E2100680AF6FF2729BA47BE83CB913088C2EF84DA19DF6A0`.

## Hosted WSL-prepared baseline

[Run 46624194797](https://github.com/RedSalamanders/RedSalamander/actions/runs/46624194797)
admitted exact `105c8af49f52dcb6065fe3c696baafb19954575d`. Its x64 ReleaseTest
receipt binds native digest
`dc3b4f1e334ce1cb4a3a6578cf0694bd186f48493cf9260a3fa638b787286c06`,
attempt 1, 3,144 registered cases and a passing Release assertion probe.
It executed 3,070 cases with zero failures and 74 expected skips.
There were zero unexpected skips. Tools Pester passed all 1,543 cases.
Commands, File Operations, interactive Viewer PE, Viewer SQLite and both
Viewer Text dialog entries passed. The File Operations result included
Beeline Move timing, Terminal Facts, Conflict Message Text, secondary-owner
teardown and stable hosted-tree focus. This earlier source precedes PR #474.
[Canonical x64 cases](https://github.com/RedSalamanders/RedSalamander/actions/runs/46624194797/artifacts/15503068338)
[ReleaseTest receipt](https://github.com/RedSalamanders/RedSalamander/actions/runs/46624194797/artifacts/15503317947)

The [ARM64 native archive](https://github.com/RedSalamanders/RedSalamander/actions/runs/46624194797/artifacts/15514900507)
recorded 3,070 passes, one failure and 73 skips in
`20261201T133257Z-5448-34cef76aea9743549c8a20f4d2dc2c0c`. Its
`red-salamander.hosted-arm64-wsl-package.v1` readiness report on the same
source and attempt records a missing prior package, the pinned SHA-256,
installer exit 0, installed version 3.0.5.0 and `verified=true`.
The earlier ViewerSpace hover, Settings Save, Filter bar and interactive Viewer PE
cases passed. Tools passed all 1,543 Pester cases and File Operations passed
294 with 36 skips. Secondary-owner completion, stable hosted-tree focus and
the Move timing comparator passed during that entry. Viewer SQLite and both
Viewer Text dialog entries passed.

The original Commands case `cmd_app_rereadAssociations_reloads_actions_and_refreshes_panes`
failed before the qualified-path refresh. Its initial ZIP directory payload
returned `0x80004003` with zero rows. The subsequent refresh delivered one
successful record. The isolated retry and shuffle seed `1926250948` passed.
Seed `1163937117` failed Pane Menu Escape focus. Seed `1053351702`
recorded fourteen failures, starting with the Connection Manager null-owner
success check using its cancellation recovery. They did not reproduce the
original archive enumeration error. The combined test gate and production jobs
were skipped. The exact [fixture-isolation run 46662284392](https://github.com/RedSalamanders/RedSalamander/actions/runs/46662284392)
then admitted `99e863c60`, after which the generated [fold #475](https://github.com/RedSalamanders/RedSalamander/pull/475)
merged at `0bc8a9098`.

## Local replay of the hosted Commands cases

The original ARM64 metric `DirectoryInfoCache.ReadDirectoryInfo` recorded
`E_POINTER` in 1 microsecond on the archive root. The preceding navigation's
first icon extraction took 586.559 ms. The archive lacks the provider identity
at the failed cache lookup and leaves the cause open. No larger wait would
change the recorded failure payload.

The following focused test-enabled x64 Release selections used exact
`c64abb7a6`, build receipt
`9c6422ac0973c4c634f324cdb0447341196e0a97a571f46463e29d5d72e5ec59`.

| Case | Executed and passed | Blocked before case | Archive |
| --- | ---: | ---: | --- |
| Reread Associations | 3 | 1 | `20261201T170853Z-66656-efc77680ce1d418f8d12ddc886be1e03` |
| Pane Menu Escape | 2 | 1 | `20261201T170948Z-29332-20175240f9a146ba965532701995a788` |
| Host services and Connection Manager | 2 | 1 | `20261201T171039Z-76956-50b170d49c7f47f88f38ed626a1b0083` |
| Copy links Apply and Cancel | 1 | 1 | `20261201T171133Z-79396-edc0e017ede14931a41f038cfd4bdef9` |

All four original local verdicts are retained. The notified foreground handoff
timed out before the first case in each process while the same PowerToys Mouse
Without Borders helper held foreground. The later case bodies ran independently
and passed. This local result leaves the hosted ARM64 cause and final native
gate open. The desktop window cleared at 18:12:23 CET.

## Hosted fixture-isolation merge

[Run 46662284392](https://github.com/RedSalamanders/RedSalamander/actions/runs/46662284392)
admitted exact `99e863c60f04e741bf6b8f46d909411f17a5f437`. Both test-enabled
Release builds passed. The x64 receipt verifies native digest
`3319282303889f3c7763b6f1f83aedb0e95067ce13ad17f5714304e6848c821a`,
attempt 1, 3,144 registered cases, 3,071 executed, 73 expected skips, no
unexpected skips or failures, and a passing Release assertion probe.

The x64 report records Commands 965/0/5, File Operations 294/0/36 and Tools
Pester 1,543/0/0. Reread Associations, Pane Menu Escape, Connection Manager,
Copy links, Terminal Facts, localized diagnostics, secondary-owner completion,
stable hosted-tree focus and Beeline Move all passed. The two interactive viewers
and both Viewer Text dialogs passed. ARM64 regression was running on the same
source when the owner accepted x64 Release as the I66 native closeout gate.
The hosted workflow retains its standard ARM64 and production gates.
[Canonical x64 cases](https://github.com/RedSalamanders/RedSalamander/actions/runs/46662284392/artifacts/15526388225)
[ReleaseTest receipt](https://github.com/RedSalamanders/RedSalamander/actions/runs/46662284392/artifacts/15526023353)

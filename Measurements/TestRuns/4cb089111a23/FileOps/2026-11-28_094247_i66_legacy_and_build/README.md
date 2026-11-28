# I66 live legacy Rename, guarded publication and Release build qualification

Local profile `4cb089111a23` and hosted Windows x64 and ARM64 Release. This record preserves the 2026-11-28 captured build, provider and self-test results for I66. Source commits, receipts and supported claims are given with each selection.

### Guarded-output build and live legacy Rename

Exact `b618093c466aede952e78a23602c7e8b6871647f` built the test-enabled x64 Release profile with zero warnings and errors, receipt `b216bff5df3356165b278683f41df4f68720eea5a454c9f45f40dee8b5de3e87`. The earlier integrated build found seven implicit special-member warnings in main's settings guard and fixture, plus an unqualified task type in the new Cut witness. The guarded-output merge replaced the original settings guard. Its next build exposed the WIL wrapper-address type mismatch in the recovery record call and an implicit-constructor warning in the guarded replacement state. The corrected candidate uses the address of the owning wrapper and explicit state construction.

All three live Windows SMB selections passed setup, the exact Rename case and cleanup without activation. Each performed the blocking watcher, independent binding and content verification, both normal scheduled origins, and cancellation before dispatch. The destination-scoped Ex hook fired three times per run, for occupied-name refusal, free-name publication and exact case-only publication using the legacy no-replace API. The provider recorded 108 legacy attempts per run, including the three forced controls. Each selection restored the original C configuration byte for byte.

| Windows SMB run | Native results SHA-256 | Raw performance SHA-256 |
|---|---|---|
| `20261128T094247Z-38864-21e5136e3e524fd78b260325ac14e92d` | `a6cf0b14b4c4278264cc3538aa86a3948bd0e729e0d1f4bbe99bb9e743f41bd6` | `5f62fe2a3a6f5d1b134c3385702aab7892635622b174ae58b6bf0a8633e2cd23` |
| `20261128T094333Z-38864-1b25a80d2be244d3b998b2a3da9bdc25` | `42d0ed5fa1abf8bb03dd3e6d133ea2db8da6c8e5dd0ea5151c863d5382b40145` | `68cb374a201a292a7b25ddecc93dc32794f5efd3b7725c176fc65789b360ae66` |
| `20261128T094416Z-38864-7e3c7117e3794b7398217840fae6e0d3` | `e7104af57f1da4f37b809158c214838b2ce4dfb0b9240590a129a177ecbc8901` | `747233768ea1866f3031af5a091b723f02a9612c6ec8148c2da21b50025b5a9d` |

| Matched fixture observation | First | Second | Third |
|---|---:|---:|---:|
| One exact Rename with independent rebind verification | 3,322 µs | 3,550 µs | 3,591 µs |
| 100 exact Renames with independent rebind verification | 371,344 µs | 331,888 µs | 340,152 µs |
| Legacy occupied-name refusal | 4,364 µs | 3,758 µs | 4,390 µs |
| Legacy free-name publication | 2,831 µs | 3,148 µs | 3,159 µs |
| Legacy case-only publication | 2,602 µs | 2,897 µs | 3,455 µs |
| Scheduled cancel request to callback | 49,643 µs | 62,961 µs | 52,197 µs |
| One item and 100 items, before → sampled process handle peak | 2,645 → 2,647 | 2,645 → 2,647 | 2,645 → 2,647 |

These handle samples include the source, publication and independent rebind while their owners remain live. A transient handle can fall between the sample points. Samba run `20261128T094459Z-38864-5ae4e8c4ba2d4062b721408cfaa81797` passed setup and cleanup with one exact-binding skip. The provider opened the owned source and established its exact binding limit. Both scheduled origins refused before mutation and preserved the fixtures. Results SHA-256 `ba6a920e43942416d7b27296f30582ed1da7f9f8bafd3086e61ff0bf74a49221`. The scoped repository verdict for these runs was `NOT_EVALUATED`.

### Copy-only Cut and staged metadata

Exact x64 Release `b618093c4` ran `FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof` three times without activation. Each queued admission presented one Copy/Cancel question with the Cut warning. Two declines on the same synthetic Cut generation left the consumption callback unused and preserved the task order. The same case exercised the accepted Copy-only transfer, late writer proof, the guarded changed endpoint, and mixed Native and Copy-only outcomes. All nine setup, selected and cleanup cases passed with zero failures and skips. Selected case times were 250, 218 and 235 ms.

Native run `20261128T094541Z-38864-ec73557c15c846ca90bb8622576bc86b`, results SHA-256 `1c69aa00288740b4add00c1a7ea162413d64fb34c4a1f660c3ccdf2d441072ef`, trace SHA-256 `b344f4b1500500542462c28f0a8e128cc12805b6dbddc1f19318e28ac5e34a4e`. This is the controlled admission witness. The real Windows clipboard and task execution have separate [desktop evidence in the earlier archive](../../../../../Specs/TestRuns/4cb089111a23/FileOps/2026-11-27_080923_restart_qualification/README.md).

The staged Skip baseline passed setup, the selected case and cleanup without activation. It preserved both file contents and both source streams and retired the unpublished stage after one metadata-loss decision. The explicit metric check caught a coverage gap. `FileOps.Metadata.StageSkipped` recorded mask 6 for Mark of the Web and the named stream. The test-only presence override ran before backup inspection cleared the stream feature bits, so the simulated extended-attribute bit never reached the decision.

Native run `20261128T094627Z-38864-0b7c0bbe72f34667adca0169adba0b8e`, results SHA-256 `9c27373d5b1ced0b2eaf87eb10d388b423ceeda02e61c711e5041bedf205b64f`, raw performance SHA-256 `efe2b84d1069d2a5834fc09f482e6fc0a85a5b33f92348870ef324b9eb967d13`. Both sandbox resource registries matched their original hashes after the selections.

The correction applies the test-only presence mask after the actual backup-stream scan. Exact source `877f278c519d793634bd39c47b2fc25e1f8167cd` built x64 Release with zero warnings and errors, receipt `2d8f5e38f7408493a1aeffa63a1db845243014f4d103ebd61c0f32589590b5d2`. The non-activating replay passed 3/0/0 and confirmed the preserved files and streams and the removed stage. Exactly one `FileOps.Metadata.StageSkipped` row reported mask 14 for the combined loss, with the extended-attribute bit supplied by the test hook. The selected case took 87,453 ms, including its other remediation controls.

Native run `20261128T095900Z-83640-223ac72abeb34d8baf9f7a53055878aa`, results SHA-256 `a38de9b213ba2895f148a12111cc318d837c817d0a785764a9a1b446cd28c572`, trace SHA-256 `f25c95bd8f6c4b73fc702c1f31966306ad00144171fd4536f2943cb1a3896da2`, raw performance SHA-256 `0753205c2b2fee643a1dbd98eecf3bc576b9ff35e8b7347f8e355105754e7a62`. The focused repository verdict was `NOT_EVALUATED`.

### Guarded Pack and Unpack recheck

The exact guarded-output x64 Release build `b618093c4` passed all three non-activating repetitions of `cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation`, at 2,729, 2,456 and 2,469 ms. Native run `20261128T094906Z-73864-a1e648b9179b43fcbf68697962c261c0`, results SHA-256 `facd9964db574b58d1bb41909c084837028e0d30b662e166eacd3efacc724795`. The scoped repository verdict was `NOT_EVALUATED`.

### Hosted guarded-settings build gate

Run `46129343995` admitted exact `1e05fafbc7ee8f97083df6c6cc1d89f7f67f6903`. Both Release jobs stopped at the build gate with the same seven warnings and zero errors. The settings publish guard triggered four warnings for implicitly deleted construction and assignment. Its legacy-fallback fixture triggered three more. Both jobs stopped before native regression. [Hosted x64 build](https://github.com/RedSalamanders/RedSalamander/actions/runs/46129343995/job/140933400082) [Hosted ARM64 build](https://github.com/RedSalamanders/RedSalamander/actions/runs/46129343995/job/140933400142)

The local build had reproduced those warnings. The subsequent guarded-output main merge replaced the old settings guard. The corrected x64 Release candidate explicitly constructs the newer save and displacement state, passes the owning WIL wrapper address and gives the test fixture its own path. That build completed with zero warnings and errors.

| Original job log | Local archive | SHA-256 |
|---|---|---|
| x64 | `20261128T101715Z-64280-44a0cfdc5bbf4ed0a884f351ec82a8cf` | `4e493416a6b7571ba510cde16b5b3ae9435e73e8a8219e652c04cb5b677d038c` |
| ARM64 | `20261128T100456Z-13664-0fefc9a123ef4ebd907e7fc0f2e29dd9` | `42bc90c807c071d556069c91c46054ed3c11a3a0fb4d496c8d842c025f29a49f` |

### Hosted standard-preprocessor build gate

Run `46133779153` admitted main `d0d61c5ccdc09364b76943df4bc737ace0aa372a` with the new CI engine and the standard MSVC preprocessor. Both test-enabled Release jobs stopped before native regression. Each logged one C2664 error and five warnings. The settings recovery record passed `void**` where `Commit` requires `wil::unique_hfile*`, because the WIL owner overloads address-of. The warnings came from implicit special members in `PendingSave` and `Displacement`. [Hosted x64 build](https://github.com/RedSalamanders/RedSalamander/actions/runs/46133779153/job/140946508411) [Hosted ARM64 build](https://github.com/RedSalamanders/RedSalamander/actions/runs/46133779153/job/140946508421)

| Original job log | Local archive | SHA-256 |
|---|---|---|
| x64 | `20261128T103549Z-27444-c2b4a9af60304dd9957ff9d4723eea33` | `0321d49eb976dec1f7b729fc39479bd698a78d9f82ce6986006122e4bbd9f232` |
| ARM64 | `20261128T103549Z-54792-ec1b43c210d74c1c988af6750e36c394` | `11c6cea2c9037190c91cef2d05dce01076decb807e351f5f5b26db9148aa3261` |

The local integrated build first reached missing Shell API declarations in the icon cache and host argument parser after the guarded settings fix. The explicit Shell headers cleared that diagnostic group. The next x64 Release build reached standalone Viewer PE and failed in the Windows SDK UI Automation declarations. Its log, `msbuild-20261128_112916_123-pid78268-8cf6ca7b.log`, has SHA-256 `75800dac0dd42bb7e587fa59d10de6774e7b45acfda9d955aae70d97e7ce3fe7`. The next candidate adds the Win32 and COM prerequisites before the Viewer PE UI Automation include.

### Integrated local x64 Release rebuild and routing check

Exact `3db5a417702763ef5399544e1946c90dabddf68b` built with zero warnings and errors using the updated preprocessor and explicit Shell and Viewer PE headers. The test-enabled receipt is `a9e9c4e816115a850ee66bdedb476ce9a0ea1252bfb8e7adbc65a9f33d0ef2d6`.

The focused FailureReportRouting Pester selection passed all 20 checks. It verified the single exact production crash-probe exception, ordinary routing immediately after that dispatch check, the exact four product switches, and both Release ProductUi assertion switches. Sandbox archive `20261128T104626Z-22496-8fd118129fbf4b56a1c2cdc9f79a2e0c` records result SHA-256 `a52a08f8d8ec8240f215b43cd50491d5ac42a9bae44c0d7584d0982bd36a06b0`.

The matching non-activating selection promoted Settings Schema, Crash Handling, Plugin Contract and Viewer PE Noninteractive. Each passed and the scoped repository verdict was `NOT_EVALUATED`. The native run is `20261128T104551Z-78880-722f83bef52b402f8f3dbecb62913794`. The terminal summary has SHA-256 `340a9c9ec1c2e659fef07b86da318a51c2c491f1bb80b7c29774411cdc343cd6`.

### Focused replay of the ARM64 Commands failures

Five x64 Release Commands selections ran in a bounded interactive window on `3db5a417702763ef5399544e1946c90dabddf68b` and receipt `a9e9c4e816115a850ee66bdedb476ce9a0ea1252bfb8e7adbc65a9f33d0ef2d6`. Each passed 1/0/0. The desktop launcher drained at 11:55:43 CET. The selected results verify local behavior and leave hosted qualification pending.

| Selected case | Native run | Duration ms | Native results SHA-256 |
|---|---|---:|---|
| Connection Manager interaction | `20261128T104951Z-70704-d0b1c4ced3d24cd2b93076195e411147` | 2124 | `ee5b4e0b7abf53c9f6c15ce04800e3bd4d7c269f784ab378dc3362141eab1242` |
| General backdrop Apply | `20261128T105051Z-81384-08b2eba664494e0fa5cea4d865d9af13` | 251 | `5f5d5182de0002bbff9e614e6fca422bdbaec31007f4ebe79a971b71465d81c9` |
| File Operations Preferences interaction | `20261128T105145Z-55896-da61098cb0a64701b03f97d597547882` | 1032 | `c8921c9fee3bca7740e070077205d29d382528e24bd4d45f35c84526e2d70c2a` |
| Connection Manager close and persistence | `20261128T105238Z-61028-4c43a0425c734dc699658a2a477cb8ad` | 57 | `d72d6cd00d2e0b48c5d19027e38965287359730d606226081d8bfb8a8967f551` |
| ViewerSpace hover | `20261128T105334Z-52384-c9cbb81ec1ab443f9a3b1fa02309dc90` | 74590 | `37ebd77bf8a9e72fbcafbb63f25bc9ad31cd9b9d6cac3c2607563c2906c62511` |

### Original local PrePush result

The non-activating x64 Release PrePush on `877f278c519d793634bd39c47b2fc25e1f8167cd` and receipt `5d053d1d27f54cfccd7251357b20f2a110691695acc7dd9269beb183686426ba` finished with 1,817 passes, three failures and 30 skips. Four desktop entries were pending. All three failures were stale source checks in Tools Pester. The first expected test failure routing before the dedicated production crash probe. The second expected the product's four switches to appear inside the immediate guard. The third expected the settings recovery record to use WIL's overloaded address-of. Settings Schema and Crash Handling passed in that run.

Archive `20261128T100117Z-83640-147a5637137d4da591e14d7cc8d88708` has terminal summary SHA-256 `fb4f146c9ca835421d7bb2933e6953eefa73e3f2117a4fb510357fd72b990ed1`. The original failed verdict is preserved. The focused replay and correction checks have independent evidence.

### Rechecks on the merged settings baseline

Exact `82b8758f03f52998ce4a5cfc56a6a5b4b393fb53` built x64 Release with zero warnings and errors, receipt `996a5b123cb7285a830cace744b5898259e2bf8ea128aa29d518eb406c704982`. The scoped tests below ran without activation.

| Selection | Pass / fail / skip | Archive | Results SHA-256 |
|---|---:|---|---|
| Guarded Pack and Unpack | 3/0/0 | `20261128T110519Z-84236-eb886a48970049048c0912d50ab36ee6` | `a4ea586c37cce0f2f9e4821d53935d355e0b6125b28c0b4d7404ba31c489dcf5` |
| Queued Copy-only Cut | 9/0/0 | `20261128T110608Z-84236-222744258c0942d98d4d8958d8d48b7b` | `677977f3ef637a2e11317ed8dd9c86c822d384c8396b8ec506838dadb104a955` |
| Combined staged metadata Skip | 3/0/0 | `20261128T110648Z-84236-255d07278747456b9e9754260e7be12d` | `d522dd54ac5f11e674ff9ebed84a65e4f2e44fefd0cc77836e14aa1de0525436` |
| Harness source contracts | 192/0/0 | `20261128T105838Z-19512-ac9bb4c2afca41009228519aaab08ac2` | `ba0bdae59a4b6d65856c4dbd2a00ae623478c4517a4e7952f8a7f266a8a014d0` |
| Failure-report routing | 20/0/0 | `20261128T110518Z-3768-408071160e674ce1a9f2d2cbd87c4f2b` | `e6db77895a2dd44fab0ef7dbd5da0f1c80b83f68a9270f31d71ce619eee4632b` |

The Copy-only trace records three repetitions of two declines with the same Cut generation, no consumption, and unchanged task order. The staged Skip preserved both files and both source streams, removed the unpublished stage and emitted exactly one combined mask 14. The extended-attribute bit was simulated. The raw staged metadata SHA-256 is `ebaac6200082f08dffe6661a66ba8eef3e4ae32ad21ae31ce0b34c0275b8480d`.

PR #411 merged the two explicit Shell imports at `7cb4b9cd628e7e42c3c91ce65609a15bde8da05f`. The final I66 candidate takes those files from main and carries the standalone Viewer PE prerequisite and File Operations changes. [Merged Shell API PR](https://github.com/RedSalamanders/RedSalamander/pull/411)

### Hosted Shell API compile failures

The test-enabled x64 and ARM64 Release builds on `b02aa0930293653b5eed30c2b4e16073c7c59d5e` got past the previous guarded-settings failure. Both stopped before native tests with missing Shell declarations in the icon cache and host argument parser. Each MSBuild summary reported zero warnings and 160 errors, including the dependent diagnostics. PR #411 merged the explicit Shell headers. [Hosted x64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46137896923/job/140957356712) [Hosted ARM64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46137896923/job/140957356669) [Shell API correction](https://github.com/RedSalamanders/RedSalamander/pull/411)

| Original job log | Local archive | SHA-256 |
|---|---|---|
| x64 | `20261128T114246Z-72720-fda0e65df16a407aad22ec314261f9e8` | `c6f8fdfdee28bf5c8f04f16e36519214e2446fb4552b795a69a3d35f9324f87b` |
| ARM64 | `20261128T113951Z-70212-4173062f287847db9a28b237e18b1d86` | `0d109c6e2e60951db91a4c457e84d59bc4750c451de9d126fc7a7640fdacdbb7` |

The Shell merge's workflow stopped after admission once main had moved. The run on `87cca6ea8ce5eea2d2876265e74cfccda3c55ee8` admitted both test-enabled profiles. [Shell merge workflow](https://github.com/RedSalamanders/RedSalamander/actions/runs/46138783236) [Following hosted qualification](https://github.com/RedSalamanders/RedSalamander/actions/runs/46141075662)

### Final local baseline and corrected selections

Exact `13e216ab755337b6108b17a389827f41cbe12f49` built test-enabled x64 Release with zero warnings and errors. The initial receipt was `9a5633594538a6268cca29d289cc0d63a41f3d7a1df5c0db44dc5a63bcb2d2a4`. The artifact-writing build-toolchain selection rebuilt the profile without warnings or errors and produced receipt `dfd79031460de6d7a182b322d3eedf0db34769de53cd0357f8c2ffcc91ab481c`.

The non-activating PrePush recorded 1,819 passes, five build and tooling failures, and 30 skips, with four desktop entries deferred. All five failures are retained in the original terminal report. The original test run was `20261128T110957Z-25852-5e76b6c5a4ab4a3f9c9992c7ca8d5c1d`. Its terminal summary SHA-256 is `e343903ae6a3338505834297203e000f9981b83b064047f01ef01a55f81346d4`.

| Original finding | Verified correction | Focused run |
|---|---|---|
| ASan Curl property check expected the ordinary triplet | [PR #413](https://github.com/RedSalamanders/RedSalamander/pull/413), actual MSBuild paths passed for all six combinations | `20261128T113044Z-71660-3bc0aec5643b4df7b7ff3c52acf425d5` |
| Portable ZIP source check expected build arguments before the analysis isolation refactor | [PR #414](https://github.com/RedSalamanders/RedSalamander/pull/414), six packaging checks passed, including both test-enabled ZIP refusals | `20261128T115040Z-54656-112bb1ac60b846c3a7156a7ff0ccba18` |
| The top-level tooling map omitted the analysis output validator | [PR #415](https://github.com/RedSalamanders/RedSalamander/pull/415), 12 tooling governance checks passed | `20261128T120255Z-70360-2f4074e932cf483b9fad8fe07014ef67` |
| The tool pin and cache closure checks both omitted the instrumented triplet inputs | [PR #416](https://github.com/RedSalamanders/RedSalamander/pull/416), seven pin and cache-closure checks passed | `20261128T121022Z-53608-f4e452e6630b4a44add6323b84a3c884` |

The combined replay on `fccfe889c98e65d9909f7980ee44905c049b6545` used the #412 code and the ASan link-test correction. Both x64 Release builds were warning-free. The exact artifact-writer receipt was `cb25393d2cbf00323645cc9e13fd16e22278e767ed688446647a4af0a07e5e3c`. All 35 build-toolchain checks passed, followed by Settings Schema, the production crash probes and Viewer PE Noninteractive. Run `20261128T113313Z-53596-e5c5e9bbb9154e96ac8fddb521a949e5` finished 38/0/0. Its terminal summary SHA-256 is `70b73539c5551fc24284ab85f516b365beded5c2f76be143baaba25f8770a22c`. The scoped repository verdict was `NOT_EVALUATED`.

### Protected I66 merge and final source checks

Protected PR #412 merged exact head `13e216ab755337b6108b17a389827f41cbe12f49` at `c32b0cea38e4ebd3ec541834db312f6265352f83`. All five required checks passed. The merge tree `75df0c52358d66188d8a1099eaa33774ffe63589` matches the tree used for the combined source-contract replay. [Merged I66 PR](https://github.com/RedSalamanders/RedSalamander/pull/412)

The combined source-contract replay passed all 26 selected checks, including the five failures in the original PrePush. Its archive is `20261128T121439Z-26576-545dd0782c794fc8bb1feb6690848b2c` and its result SHA-256 is `d1c1f3ab3d5cca22b51e944474ecc431924ccfc1af74219888afda30255105f3`. The verified merge tree's difference from the 38-check native trial is limited to the separately tested ZIP and vcpkg source checks, the tooling map and their Changes fragments.

Hosted native qualification follows the merged code and the remaining live-provider gates remain open in the plan. [I66 merge coordinator](https://github.com/RedSalamanders/RedSalamander/actions/runs/46143856775)

### Hosted Viewer PE compile failures before the I66 merge

On `87cca6ea8ce5eea2d2876265e74cfccda3c55ee8`, both hosted Release builds got past the guarded-settings and Shell fixes. Each stopped before native tests when the standalone Viewer PE runner compiled the Windows SDK UI Automation header without its COM prerequisites. The MSBuild footer counted 102 dependent errors and no warnings on each architecture. PR #412 added the explicit Win32 and COM headers before UI Automation, and x64 Release at its exact merge built cleanly. [x64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46141075662/job/140967235835) [ARM64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46141075662/job/140967235909) [Merged correction](https://github.com/RedSalamanders/RedSalamander/pull/412)

| Original job log | Local archive | SHA-256 |
|---|---|---|
| x64 | `20261128T123936Z-58308-85263eb8761a49afbf7bc81372e0eb09` | `f499edbf2aa321811ac7913e171ae8cc4a4f2a112d42103225be8a8b9590acda` |
| ARM64 | `20261128T122402Z-47412-bdd94b906cc74713811ad14add9bf684` | `82c49f05f1f7526cf7c6f419000d3a40f886d3711806fd493589646de6c5f528` |

The first #412 workflow exited after admission once the evidence-only merge advanced main. The current evidence head `cdc784a0c62579358334c705923ab576e06c0b22` admitted both test-enabled Release jobs. Both entered the build step. Their native results remain pending. [x64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46145134825/job/140981897227) [ARM64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46145134825/job/140981897196)

### Exact merged x64 Release PrePush

Source `c32b0cea38e4ebd3ec541834db312f6265352f83` built test-enabled x64 Release with zero warnings and errors, initial receipt `273898ea72da582e9ecb28d85674c6f7598627f1cfea3b3094058ea2ed61ebc0`. The build-toolchain entry passed 35/0/0 and rebuilt the profile cleanly. Its final receipt is `4462d29e72dfec21e971ae0719fabb44c28cfc577154af6ef821a268d2595000`.

All 14 selected non-activating entries passed, with 1,824 passes, zero failures and 30 skips. General Tools Pester passed 1,524/0/0. The four desktop entries deferred by this run were Commands, File Operations, Viewer PE Interactive and Viewer SQLite Interactive. The filtered repository verdict was `NOT_EVALUATED` and the runner exited 2. Native run `20261128T121910Z-70080-97120ad5747a4caeb881ac449bae5fb8` has terminal summary SHA-256 `168cdebf520f3f8f2ff4f5d38fdafb69fa23f73f6fa9dab7d1101828da8f8aa7`. The owned local processes drained.

The admitted hosted x64 and ARM64 jobs remain independent of this local evidence. [Hosted qualification](https://github.com/RedSalamanders/RedSalamander/actions/runs/46145134825)

### File Operations gallery at native DPI

The test-enabled x64 Release build on `88f03170467ba6081e889f6d2500680663b626ba` finished with zero
warnings and zero errors. Receipt `ad29c4e369dc2b659b8f81777b63ff1a0ea616762ae33ca6a5fd8f07bc52f3b6`.

| Selected case | Native outcome | Run ID | Terminal result SHA-256 |
| --- | --- | --- | --- |
| Static French popup gallery | 1 passed, 0 failed, 0 skipped, 107.485 s | `20261128T141656Z-69096-a47b21d59d564a5b994f8e41f4e46284` | `720B9A4E1B119F1C30E9C599D7072961B88365653D082D4109CF2C978EDA517A` |
| Native keyboard, pointer and DPI focus gallery | 1 passed, 0 failed, 0 skipped, 2.344 s | `20261128T141933Z-5640-5f26e7af893e42c9aed7a5c863445a84` | `83D9D95D2B2C4D29F71DA1A5908BDEFD1B5F3086EA86335C15DEB895B9B10D18` |

The 576 owned static captures cover both physical displays at 144 and 96 DPI. The trace confirms four
Delete item-rate checks, eight footer measurements, twelve elapsed status-chip measurements, twenty
hosted progress checks, and four queue-paused geometry checks. At 480 DIP both footer modes
fit two French summary lines and retained the Queue hit target. The 760-DIP controls also fit. The
interactive run preserved the same focused action and native focus through both actual DPI transitions.
The native DPI witness has SHA-256 `C7D3A636D24EB1CD503F61B612E64EF2D1D216DD276F1FFFABD120DCFA6835EE`.
Both runs used exact case selection. The launcher and test windows drained at 15:20:26 CET.

The original static run on merged `c32b0cea`, `20261128T132855Z-84444-c461554d667541fb969376053bf4a5ae`
(SHA-256 `21A0FAC893EE6083556EB550D84B8DB3672C857D8342679E0C742AA8DEF928CA`), expected Delete
to have no graph. Its trace also recorded one-line footer fixtures, an unset preparation clock, uncertified
Copy totals, and a queue-paused layout check with inconsistent admission state. The first corrected
attempt `20261128T134616Z-73756-956b30af88764e3db64478c1f83f1a36` stopped when the system foreground
window changed during read-only PageDown. It recorded unchanged text and native focus. The later
`20261128T134808Z-83644-2bba4502a0034114a223f90e6100b8e9` proved all Delete checks and retained the
footer failure. `20261128T140228Z-52244-fcbe647bc5584130b8bfa72b2b0b9eda` proved Delete and footer
together and retained the remaining gallery failure. All original outcomes and traces are preserved.

### Integrated hosted Commands and File Operations regressions

The test-enabled Release builds passed both architectures in [workflow 46145134825](https://github.com/RedSalamanders/RedSalamander/actions/runs/46145134825)
at `cdc784a0c62579358334c705923ab576e06c0b22`. Both regression jobs failed. The combined test gate and
production jobs were skipped.

- [x64](https://github.com/RedSalamanders/RedSalamander/actions/runs/46145134825/job/140981897227)
  finished with 3,043 passes, two failures and 78 skips. The throughput restart parent read the
  legacy versioned settings seed after its first child passed. The File Operations safety case
  inserted a completed Rename row without simulating the schedule handoff, then asserted
  post-handoff uncertainty for another row. Both failed their isolated retry and retained
  `REGRESSION`. Viewer PE, SQLite and both Viewer Text entries passed.
- [ARM64](https://github.com/RedSalamanders/RedSalamander/actions/runs/46145134825/job/140981897196)
  Commands finished 963/2/5 in native run `20261128T132430Z-7056-643e258e0089479d934e9e48ee5e41bc`.
  A foreign console took foreground before the default-shortcuts case. Throughput restart
  recorded the same failed parent settings read after a passing first child. Once Commands
  exited and drained, retirement refused a different foreground console, leaving later desktop
  entries pending. The separate WSL observation had a third PID and leaves console launch ownership open.

| Hosted artifact | Marked-sandbox archive | SHA-256 |
| --- | --- | --- |
| x64 job log | `20261128T150033Z-54136-815df42d003541ad914992a41852b47d` | `F351658BADC2044B17B7278066539E4B25226260A194977E325F7D84E92991DE` |
| x64 native evidence 15268331172 | `20261128T150056Z-9644-cbe8e6a716b942989ce40ca19cf2467d` | `BE33527811E1C7B9CE4D8BDB60CEA389C505E97A675ECD2C5DFEB19D1628F174` |
| x64 workspace evidence 15268091692 | `20261128T150056Z-85196-9691af54b69147abaa7dd3eb7a4990df` | `08934F1D2E3D5ACC3E48B7D15A53A66AC0F4053D0E655B562430E4AAD30A7FB1` |
| ARM64 job log | `20261128T145258Z-63232-dbb17de6ab1e413892ac8014d7f945cb` | `49287685DA1AA577095297086C9EB6D90AF8AEC0BBE3CEB9B5109B830EB05E8A` |
| ARM64 native evidence 15268141293 | `20261128T145257Z-62764-eb5a86069d0a44f381e94441c97db180` | `F201BA416D6EB6162CCB33E7E30467905B35636DDC9AFA80E25B60DEC386BD66` |
| ARM64 workspace evidence 15268056877 | `20261128T145257Z-80816-7c4ed52e1d054ba1b602de5ce04789a3` | `9BC822093FCBCB71727569D4397FC8B49AF4C430B268DCA37BFA2C4F691DD007` |

The exact x64 Release baseline `88f031704` reproduced the restart assertion in
`20261128T145547Z-77408-8f40f2ea516c491fadf23388a0aafa4c` (SHA-256
`C51737239039E06656A0040CBB26F9CCFB3107A88A6EFF9EEF9CE70262615EDE`). The placement-order-only
attempt `bd28f00db` still failed in `20261128T150746Z-69028-a9df873076904575983877594969d2f0`.
Observation `20261128T151109Z-82600-3d1585a1bb7f48778dfca0948a5f87f6` recorded the original
20-byte versioned seed. The current Release settings store uses the unversioned canonical
filename. The repaired fixture derives its filename from `Common::Settings::GetSettingsPath`
and captures the placements before the disclosure queues the settings snapshot.
The default-shortcuts x64 replay passed 1/0/0 in `20261128T150927Z-75960-8cc86b60fd1e43f4b7a530f965df4631`
(SHA-256 `70917D88D304B092CABAFDB976711268D71C307CBDB880EB12444F0B25B6E8E5`).

The combined repair `add54bb0d1a85fa73ff28c0db801ce9a8d59429c` built test-enabled x64 Release
with zero warnings and zero errors. Receipt `c3b25b71ec06cd9357beeecdf0d0834270e37f2847a630bdbea23a4910ace89c`.

| Exact x64 Release selection | Passed / failed / skipped | Run ID | Terminal result SHA-256 |
| --- | --- | --- | --- |
| Three-process throughput restart | 1/0/0 | `20261128T152404Z-8016-d125aca689004d8f9c6de56d32bd4eaf` | `C76F8919E00CE9EAD7AD2C3072635CCB6DDA8C2D9C89F4CF9D551A9D5C76D76D` |
| Safety contracts with scheduled Rename handoff | 3/0/0 | `20261128T152509Z-59192-3b1efee6865c4b669d860ecf6aeb6ba8` | `2B3D55BFCE5387F12853E38B9B1F011F7C9C81C07B1761CAD0E1E8A9C32BD07D` |
| Never-run Rename rows with unknown receipt, Skip and Cancel | 3/0/0 | `20261128T152632Z-63424-b5014f0cb8394009a45152c5b502c53a` | `DC3C7826B74ADF59126310D9CCA93EE44CB0B998B51BF45DC863416DACCE9560` |

All three child restarts passed their own assertions and exited zero. The parent read the canonical
file each time and verified the two placement records across both disclosure changes. The dense
test positively exercised the post-handoff task-wide gate. The contained launcher drained at
16:27:20 CET. These are selected x64 cases. [Workflow 46155902490](https://github.com/RedSalamanders/RedSalamander/actions/runs/46155902490)
started on the pre-repair `5e321cf9` tree. The hosted gates remain open on the repaired tree.

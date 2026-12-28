# I71 merged-main popup timing and collected Native SMB Copy

The test-enabled x64 Release build of `682948fbe9d569fde590f5e4d922770635e4e889` had zero warnings and errors. It was built in the isolated I71 worktree with `build.ps1 -Platform x64 -Configuration Release -EnableTests -ProjectName RedSalamander`. The driver verified the executable and Local filesystem plugin against the build receipt before launching each exact case. [Merged PR #578](https://github.com/RedSalamanders/RedSalamander/pull/578)

| Build identity | Value |
| --- | --- |
| Receipt ID | `fc1d92f0b1273cfe6f7814c39ac047e148f5c0e6de9a0ec35ce2cf830bc584ad` |
| Source snapshot | `53f2c455588acb3dcd9a79ef14253b80b110d9774f20a8136403c5ba05273f29` |
| Receipt file SHA-256 | `fa9f21bec61b5dcf32f235ebe1afa7b12e30ac061139ce1c366d44afc02a79fd` |
| RedSalamander.exe SHA-256 | `3bc1f09a384c8a3eaa7682de7ab6d7a311904c67fe6744443d56981cf919828a` |
| FileSystem.dll SHA-256 | `f3a361d77a6f290d5477c478140d50995fb84dd6dbfa0edcea0f0673a2206ed8` |

## Warm and cold popup timing

`FileOps_PopupIdleCadence` ran with `REDSALAMANDER_FILEOPS_READY_TO_VISIBLE=1` and `--selftest-no-activate`. Each process exercised 48 real Local Copy questions with an already-displayed popup and 48 with no popup when admitted. The probe matched the worker's actionable generation to a submitted frame with enabled Skip and Replace controls inside the viewport. All 288 questions accepted Skip for the exact generation and preserved both payloads.

The table gives nearest-rank p95 from the worker-ready timestamp. The confirmed refresh column uses the synchronized DXGI refresh timestamp for the first matching frame the probe saw displayed. The first-display range accounts for uncertainty when a later submission was the first one confirmed. Its refresh time bounds the earlier display. The range uses zero as the conservative lower bound in those cases and leaves unobserved samples unbounded above.

| Replay | Popup | Any / first matching submission confirmed | Confirmed refresh p95 | First-display p95 range | 50 ms target |
| --- | --- | ---: | ---: | ---: | --- |
| 1 | Warm | 47 / 45 | 42.076 ms among 47 | 34.428–1,019.611 ms | Inconclusive |
| 1 | Cold | 48 / 41 | 54.149 ms | 49.841–54.149 ms | Inconclusive |
| 2 | Warm | 48 / 48 | 34.436 ms | 34.436 ms | Met |
| 2 | Cold | 48 / 30 | 65.014 ms | 51.967–65.014 ms | Exceeded |
| 3 | Warm | 48 / 48 | 32.059 ms | 32.059 ms | Met |
| 3 | Cold | 48 / 36 | 51.395 ms | 50.867–51.395 ms | Exceeded |

Warm samples 7 and 13 of replay 1 recorded their first matching submissions at 8.937 and 4.074 ms. Their later matching frames were confirmed at 1,019.611 and 1,026.931 ms. The raw rows retain both events and warm sample 19, for which the probe saw a matching submission without confirming its display. Replay 3 was a fresh process on the same receipt to check repeatability after the inconclusive warm run. The cold target stays open. [Earlier timing measurements](../../../03f0e0b1102f/FileOps/2026-12-28_142837_i71_ready_questions_and_native_smb/README.md#ready-question-to-visible-frame)

## Collected Native SMB Copy

`FileOps_SmbBridgeNestedCopy` ran with `REDSALAMANDER_FILEOPS_COMPARE_SMB_COLLECTION=1` and `--selftest-no-activate` on an isolated Windows SMB 3.1 loopback fixture backed by the marked NTFS test root. Each 128-file folder merge used a fresh fixture and a Native worker budget of four. The inline control disabled collection for the exact task. With ten collisions, the collected route published all 118 independent files before showing one question with ten conflicts left, in both route orders. The inline control asked with zero independent files ready. The matching Skip preserved all ten incumbents. Independent readback verified source and destination bytes and the final counts for every sample.

| Sample | Route | Collisions | Independent files ready at first question | First question | Elapsed |
| --- | --- | ---: | ---: | ---: | ---: |
| 1 | Inline Native | 0 | — | — | 937.498 ms |
| 2 | Collected Native | 0 | — | — | 705.749 ms |
| 3 | Collected Native | 0 | — | — | 746.562 ms |
| 4 | Inline Native | 0 | — | — | 722.077 ms |
| 5 | Inline Native | 10 | 0 | 106.522 ms | 761.354 ms |
| 6 | Collected Native | 10 | 118 | 832.886 ms | 1,120.085 ms |
| 7 | Collected Native | 10 | 118 | 745.148 ms | 1,051.903 ms |
| 8 | Inline Native | 10 | 0 | 91.389 ms | 729.737 ms |

The Native Replace, stale-answer and Cancel controls each delivered 64 independent files before asking. Replace used one private stage and verified the incoming bytes and timestamp. The changed incumbent kept its exact ID and bytes after the stale answer. Cancel retained the incumbent and all 64 completed copies with zero stages created. All three finished with no private artifacts. The nested Bridge Replace and stale-answer controls also passed. The timing samples ran without a kernel trace. The client open counts remain bound to the earlier traced run. [Earlier Native SMB timings and client open counts](../../../03f0e0b1102f/FileOps/2026-12-28_142837_i71_ready_questions_and_native_smb/README.md#native-smb-collection)

## Run artifacts

Each archive contains the exact build receipt, native results, trace and sandbox audit under `D:\RedSalamander.Perf\evidence\completed-runs\<run-id>\artifacts`. Every run passed Setup, its named case and Cleanup_RestorePluginConfig with exit code 0, zero skips and zero sandbox issues. The timing target outcomes are recorded separately above. The live SMB disconnect, remaining Tier 1 and provider checks, and Full qualification stay open.

| Replay | Archived run ID | Native results SHA-256 | Trace SHA-256 |
| --- | --- | --- | --- |
| Popup 1 | `20261228T163040Z-58292-9f93e9ddfc534acb835bc95a1c5bd500` | `53691ba4a617ebba760532d4e9db80de0962e963224dbf1023296a3d2561a85a` | `c5711e1d5c907002baa64e2a75be86c88790c1d50e9518324eadbeaf9b4a3152` |
| Popup 2 | `20261228T163100Z-58292-e83564205b2c4878803f5d55c0de0214` | `be643bb9f6b559b29c13a4f4a967eeda6872c7d8dd37acac2db167353052476e` | `593009d1ae1fcc1ddfb44655cd28c56ebef56827301453f8ccfbda4d0425b772` |
| Popup 3 | `20261228T163242Z-36800-ba1b5e59385d4925aafffe8bf5381d65` | `fdace91fb0c66dc69b164cc49df52e67f6b2672d2aa02baf351f7fa5b6aeb11e` | `2693ce188880f52f29a919cece87a02022b470170d03b63f6c6958593f300190` |
| Native SMB | `20261228T163116Z-58292-7ccc101089114204820ebf9fe610a404` | `a576bca84d99c517be9bdae5d2f264cd20f17d74d0bd17a838b6456b329cccd1` | `7541a7fd7ec9f8a014d99cb59ab4738e08794847be69bbbb2e52284090b1e273` |

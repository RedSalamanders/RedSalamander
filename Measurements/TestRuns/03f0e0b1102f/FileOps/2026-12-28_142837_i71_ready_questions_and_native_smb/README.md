# I71 ready questions and collected Native SMB on x64 Release

The runs start from merged main `03f0e0b1102f9a011c876a7607991a07fa516914` from [PR #577](https://github.com/RedSalamanders/RedSalamander/pull/577). Its test-enabled x64 Release build and all three measured candidates passed with zero warnings and errors. The initial build of the last candidate linked cleanly. The source snapshot changed when documentation was edited during compilation, so the build required a retry with a steady tree before it issued the receipt below.

| Candidate | Receipt | Source snapshot |
| --- | --- | --- |
| Timing probe and Native SMB admission | `047c74c31176191b99864905e19fc7f80c27ad056ad72aa043514a7dba964833` | `3001c41d57e2999064508466a48bd04d323b649099f4d1805e6d986a3fa4d30c` |
| Immediate paint of a ready question | `7cc3b20ed25bbec549bad268e1a09a7448602925be107bbcc0fd2d45ce47c13a` | `ecfbe054875350200e0ef550bf8091a9a4ffd490dc8a55bf52b6967ded708b87` |
| Complete first frame for a new popup | `94767d9aac82c5d497bec3065608374191a68591635ca664f1218ef33819371a` | `a5d5c7653ab37b4f2450eb394cf6831f177a4bf33fdf4c855f6b2372e23f5889` |

Full build receipts, native results, traces and sandbox audits are in the marked test root under `D:\RedSalamander.Perf\evidence\completed-runs\<run-id>\artifacts`. The focused releases ran the named Tier 1 cases. The live SMB disconnect, provider checks and Full qualification remain open.

## Ready question to visible frame

The worker recorded QPC after binding the actionable generation and before requesting presentation. The no-activation probe required a real Local Copy question with visible, enabled Skip and Replace controls inside the viewport. It matched the submitted Present count to the displayed count and retained the refresh counters and both QPC timestamps. The synchronized refresh time is used where the two refresh counters agree. The observation time gives an upper bound. Each mode has 48 successful identity-bound Skip answers with unchanged source and destination bytes. The table uses nearest-rank p95.

| Run | Warm p95 at refresh | Cold p95 at refresh | Warm and cold p95 observation bounds |
| --- | ---: | ---: | ---: |
| First probe | — | 80.205 ms | — and 89.492 ms |
| Immediate paint | 34.009 ms | 63.019 ms | 50.432 and 72.635 ms |
| Immediate paint repeat | 43.790 ms | 71.076 ms | 51.294 and 75.857 ms |
| Complete first frame | 33.465 ms | 58.015 ms | 48.602 and 62.688 ms |
| Complete first frame repeat | 35.303 ms | 61.970 ms | 49.726 and 68.106 ms |

The first probe dismissed the only completed card and recreated the popup on subsequent samples labeled warm. Its cold samples are usable. The corrected probe confirmed an already-displayed frame for every warm sample and retained the same HWND through the decision. Both corrected warm p95 values met 50 ms. Both cold p95 values exceeded it. The later warm run also had a confirmed observation upper bound above one second, retained in its raw rows.

The final candidate prepared the full actionable frame before showing a newly created popup. Both final runs met the warm target using the observation bound. Each warm run had 47 confirmed frames and one unobserved sample, which was retained at the high end when computing that bound. The repeat also retained a confirmed warm observation above one second. All 96 cold frames were confirmed across the two runs. Their p95 remained above 50 ms. The display and synchronization refresh counts and the unobserved samples are preserved in the raw rows. [DXGI frame statistics](https://learn.microsoft.com/en-us/windows/win32/api/dxgi/ns-dxgi-dxgi_frame_statistics).

| Timing run | Archive ID |
| --- | --- |
| First probe | `20261228T142837Z-56892-bac076c87c3848e9a147e40b227fe34d` |
| Immediate paint | `20261228T144338Z-72372-7b37e9971b44454e826374a2b3efd756` |
| Immediate paint repeat | `20261228T144445Z-10136-a6b3bb4fb98c49ea9b64679b65477766` |
| Complete first frame | `20261228T151214Z-53588-fe177351fb224b0b89c80869c24b6eb6` |
| Complete first frame repeat | `20261228T151420Z-53936-873f6343d57c49e79e042159531ceebb` |

## Native SMB collection

The Windows loopback fixture used an owned NTFS directory over SMB 3.1. It matched file IDs to the Local backing and verified the parent pin excluded delete sharing. Each fresh 128-file folder merge used the same Native admission. The inline control disabled collection for the exact task. Each direction of the route order ran once for each collision shape. With ten collisions, inline Native asked before any independent file finished. Collected Native deferred exactly ten collisions and delivered all 118 independent files before showing one question. The matching Skip preserved all ten incumbents. Independent readback checked the bytes and file accounting.

| Scenario | Untraced elapsed, first candidate | Untraced elapsed, immediate paint | Untraced elapsed, final Release | Client open requests per traced sample |
| --- | ---: | ---: | ---: | ---: |
| No collisions, inline Native | 0.769–1.036 s | 2.561–2.575 s | 0.607–0.738 s | 2,118 |
| No collisions, collection eligible | 0.864–0.940 s | 2.124–3.102 s | 0.535–0.593 s | 2,118 |
| Ten collisions, inline Native | 1.080–1.445 s | 1.922–1.966 s | 0.722–0.775 s | 2,008 |
| Ten collisions, collected Native | 1.941–4.046 s | 1.622–1.693 s | 0.909–0.921 s | 2,716 |

With ten collisions, the inline route recorded 1,965 opens below the sample and 43 at known ancestors. The collected route recorded 2,247 and 469, an additional 708 requests in total. The elevated collector calibrated against two owned loopback opens, then tracked the exact unelevated test PID and the sample path and time ranges. It reported zero lost, dropped or unreadable events. Timings varied across the traced and untraced runs.

The scoped replay also verified ordinary Replace, a same-size and same-date replacement of the incumbent, and Cancel. Each Native case delivered 64 independent files while the collision waited. Replace preserved the incoming timestamp and used one private stage. The replaced incumbent retained its exact ID and bytes after the stale answer. Cancel retained the original occupant and the 64 completed copies with zero stage creation. All finished with no private artifacts. The original nested Bridge Replace and changed-occupant controls passed in the same fixture.

| SMB run | Archive ID | Outcome |
| --- | --- | --- |
| First untraced samples | `20261228T142853Z-56892-f47f7475281d4c579f572f92e471b3b0` | All measured route rows passed. The case failed its initial foreground equality check. |
| Process-filtered kernel opens | `20261228T143149Z-60376-9b07969f7b7047e888aa8a0bff3b67db` | Passed, including eight paired windows and zero sandbox issues. |
| Immediate-paint candidate | `20261228T144358Z-72372-f44e3c2e607c4222ab438677819bd876` | Passed, including Cancel and source and target timestamps. The desktop observer checked test-process activation. |
| Final Release | `20261228T151231Z-53588-c3a807ef4e2e43b9a2312acdc77d7e46` | Passed all pairs, nested Bridge controls, and Native Replace, stale answer and Cancel. |

The traced native results SHA-256 is `b7d1c52ed5ebfd45389056df9287c0b9d1cd7ec1dd81278da7a2347135bc0579`. Its trace SHA-256 is `4607c757064baf1e9dbcdb236bc3ff0eb25be59cd60754273089dad4d7c40b84`. The collector's `capture.json` and `opens.json` are under `artifacts/i71-smb-opens` in that archive.

## Additional Tier 1 Release checks

These are exact no-activation cases on the immediate-paint candidate. Each passed with a clean sandbox audit.

| Case | Archive ID |
| --- | --- |
| `FileOps_PopupIdleCadence` with ordinary cadence assertions | `20261228T144503Z-10136-d5c076fd5c4e48f3a11c927fee86eecd` |
| `FileOps_NotesMetadata` | `20261228T144543Z-10136-f4e869712e054b84b7d87644766daf02` |
| `FileOps_IdentityInterlockWaiting` | `20261228T144548Z-10136-81177cda4b2d4555a0f19bb8c135c46e` |
| `FileOps_ArchiveNestedCopyUnc` | `20261228T144609Z-10136-78472120f3fe46d099c340392db73115` |
| `FileOps_ReparseLiteralCopyKeepsTargets` | `20261228T144612Z-10136-d9025dfb478448b39270219bcd9c85da` |
| `FileOps_DecisionMirrorConsecutivePrompts` | `20261228T144614Z-10136-395ec0b501e64215b45a4a28fe702204` |
| `FileOps_RepeatDecisionContracts` | `20261228T144619Z-10136-381e070b76fb4e9ab7c7b934de929bb4` |
| `FileOps_CollectedCollisionDecisions` with the Local route pairs | `20261228T144627Z-10136-6e170444eaf34fbb90bb991d931d2577` |
| `FileOps_SelectionShapeSmb` on the registered NAS | `20261228T144808Z-10136-8b720187e952468eae74d0633fb9b72d` |

The Local metadata case verified the 50 matching Mark of the Web items and the new question for a different loss class. It verified cancellation, exact Extended Attribute bytes, and the staged overwrite path that preserved both originals when a partial named-stream failure reached the question. Its SMB subcase was skipped because the run had no registered SMB fixture. The separate registered NAS route check verified all eight Copy rows. Its automatic folder runs used Native inline and its selected-leaf runs used Bridge.

The final Release also passed the following exact cases with clean sandbox audits. Its registered NAS metadata replay kept both `Zone.Identifier` and the independent `note` stream.

| Case | Archive ID |
| --- | --- |
| `FileOps_PopupIdleCadence` with ordinary cadence assertions | `20261228T151248Z-53588-0f082f06213d45b2bc8afa0f415c48cd` |
| `FileOps_NotesMetadata` with the registered NAS | `20261228T151328Z-53588-92fff9174e1748208e09244a76b2e83e` |
| `FileOps_DecisionMirrorConsecutivePrompts` | `20261228T151334Z-53588-1f0b9e4eb1c9473d8a5745fbb50fc5e5` |
| `FileOps_SafetyRemediationContracts` | `20261228T151339Z-53588-34cfe90d4fda446fb1c44d09c30eead5` |

Keep the cold 50 ms budget open. It includes window creation and first presentation. The live weak-identity SMB disconnect, independent SMB exports, redirected Recycle and the Windows bin quota fixture also remain open. Provider checks follow the remaining Tier 1 work. The real disk-full Copy remains paused.

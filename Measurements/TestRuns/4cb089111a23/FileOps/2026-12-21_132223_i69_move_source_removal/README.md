# I69 Move collision continuation

The focused tests used disposable files and the normal Move executors. The baseline was main at `040d55aa9cd8ef4bb26f8ccf072f7404707f640b` with the regression fixture added. All x64 runtime results used Debug. The final Debug receipt was `10d94ea7cea813a8bc76b87dc13f42e652fd27ba0c645ce4a88234700802e394`. Its source snapshot was `3acaf2be8072d648bfd34af6fc1f285362eea7728dddaa99b554410641c12948`.

| Run | Evidence |
| --- | --- |
| `20261221T124613Z-27744-f93f42d9540d44c18fe5c9dd0771d3ca` | Baseline Native Move merge stopped on the injected Recycle access denial and left the next file in the source folder. The on-disk and result assertions failed. |
| `20261221T125807Z-69720-11fb01fb10ab4fc883de9a44d9a583f1` | The Native Move regression passed. The wider suite reached an older source-metadata assertion that expected a duplicate diagnostic after the change in PR #550. The fixture now checks the exact producer diagnostic and terminal status. |
| `20261221T130914Z-71972-2558d8acc59947bdaa9c2f6ed1c0f482` | The Native Move regression passed. The broader review stopped on an idle-telemetry sample that recorded one extra snapshot. The audit was clean. |
| `20261221T131904Z-65604-495da103caf8472fa67bf154c7cb5f2d` | `FileOps_ReviewRemediationContracts` passed with three case results, zero failures, and zero skips. The C: sandbox audit reported thirteen existing root or prior-run entries. |
| `20261221T132143Z-51084-11b84bb9747541abbb262d3507e01b8c` | `FileOps_RepeatDecisionContracts` passed with three case results, zero failures, zero skips, and a clean D: sandbox audit. |
| `20261221T132254Z-36636-15531a5ee2f54ecb9e7b560575984a16` | `FileOps_ReviewRemediationContracts` passed again on the same binary with three case results, zero failures, zero skips, and a clean D: sandbox audit. |

The Native Move result preserved the exact `E_ACCESSDENIED` on the refused item. The next file moved and its bytes matched, yielding one completed child and one failed child. The Managed Move witness recorded one failure and one chosen Skip, preserved both existing destinations and their retained sources, and verified the independent file at the destination.

The comparison witness removed three older, smaller sources and kept the existing destination bytes. It asked about three different pairs after the initial question. The test covered changes to date alone and size alone, returned to the original comparison, and established an ordinary Skip grant before checking that a later mismatch still asked. The matching-name, older, newer, smaller, and larger choices appeared only on qualified pairs. The two missing-bin witnesses used **Keep source**, left the original bytes intact, acquired no permanent-delete grant, and delivered the ordinary sibling.

The existing `FileOps.SelfTest.NativeCollisionRepeat` scenario completed sixteen source removals with one prompt in both C: runs. The baseline took 616.769 ms and the final run took 616.393 ms. These are individual Debug samples. The complete run evidence remains under each sandbox's `evidence/completed-runs` directory. The SHA-256 of the final C: review trace is `aaacd36cbfa9b09cd3fadde04661e5b405831cae8686568b51785d8d328a847c`.

The test-enabled ARM64 Release application cross-build passed with zero warnings and zero errors. Build receipt `ac80a607ee3d13fa1dd04fe38bce122ff46e73e60674577dddfa531c884b8476` records the build. The host executed only the x64 tests.

This evidence covers the focused implementation slice. Native ARM64 execution, the x64 Release timing comparison, the remaining provider scenarios, and the full qualification gates remain open in [I69](../../../../../Specs/Plans/WIP/FileOperations_DecisionsAndResults_2026-12-14.md).

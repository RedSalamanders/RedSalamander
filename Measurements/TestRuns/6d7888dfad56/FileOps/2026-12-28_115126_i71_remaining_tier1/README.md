# I71 remaining Tier 1 x64 Release checks

## Build provenance

The merged-source run used test-enabled x64 Release from `6d7888dfad5690822cf418ae6121b1aebfd7cf4e` with receipt `d2642c6db8b7143ffca16615212bb23c30c9ab8817cea093fa3bf82e7d2458a6`. The build finished with zero warnings and errors.

The first harness candidate used the same Git base, receipt `48d11045e642124403d4e78a6c223992bf5ae23a11d3025c7b6f7eb50a5b60a7` and source snapshot `d37f1d0e84a29fd242507dd376dd271d42d1758a0e454ca87cc091a5cbde5dac`. Its application and Local provider SHA-256 values were `ba2aaed5183d4b6def36be1016aca672f795a815f00a0ce4858648ba49d4f7ff` and `1aa1efd2948570cee8d5cdddac1d4c8e35fe2e130103d3e1a1961f7648e929c3`. The Recycle fix build used receipt `2aa3d3131a27189324e24bed693517d44d69d06e1e438bd3b34530abada842e4` and source snapshot `d8e4565eaebd86488bbe6e716220b2bcb98ef7193757d137eb52f0a9a1623b64`. The receipt file's SHA-256 is `948215a62ccb46c7442023d34446145ca2e15f6bd0975220dc0615bfe3d580c3`. The application and Local provider SHA-256 values are `33a304417423748e317f5be757997996f002b3efa4e40df5eca28ef28af78730` and `05d95a650543d8dfd6ba8f5bf18b28ccd8042f725be5d32b4670f35b49fb0972`. Both candidates compiled with zero warnings and errors.

## Merged-source application controls

The 15 exact File Operations filters in batch `20261228T115126Z-35060-852aff4baf8a4d4086b1639257873dc4` had zero native failures. The scoped suite gate was `NOT_EVALUATED`. The archived `artifacts/i71-tier1-batch/replays.json` has SHA-256 `a7435de01a7b7b574523d72806af109165f937b2e4bc4c5692d4640dfb3b92ec` and records each filter's exit, run ID and native result hash.

- Reparse Copy, literal link preservation, same-share loopback Move, exact batch Rename, Verify availability, and the decision mirror and result controls reached their case bodies. The skip-links case passed its native assertions but initially saw one abandoned sandbox directory from a separate observer. The exact replay `20261228T121128Z-57276-7df013d60f8e4f83ae387b9e77fc75c2` passed with a clean audit and native result SHA-256 `94411e8936df02a4ebdda3c9b65f843d8a9be58e8566949914e7874f4d9b12e8`.
- Actual Shell Recycle preserved and purged the journaled ordinary and read-only items. The task-scoped grant, continue-on-error and bounded resume filters passed with injected refusals.
- The registered SMB containment batch `20261228T120535Z-70132-566caa0fcfae45fb85235d02a380b129` passed 11 cases with two declared capability skips and a clean audit. Native nested Copy restored last-write times on seven folders with 310 files. Bridge Copy and Managed Move restored times on eight folders with 350 files each. The two skips were exact SMB Rename on a weak-identity share and the Bridge replacement witness that requires an independently readable NTFS backing path. The blocked callback used a controlled synchronous stall.

## SMB exact operations and reader observations

The first candidate passed exact Rename on the Windows loopback SMB route in `20261228T122126Z-77676-e80603897666425284cd6adca4ebec88`. Cancel reached the barrier, left the fixture exact and settled in 72,896 µs. Its native result SHA-256 is `c9429c43430b324e4c3a863d226bf07423aaa6a0153b4dd9b93447a1cb3d7b72` and its audit was clean.

The Bridge witness initially skipped on the alternate loopback spelling. The replay `20261228T122416Z-87700-402aef55bbbe4d268e2a4fdff9cc3d03` used the expected Windows C$ loopback alias and passed on SMB 3.1. Both trials delivered all 64 independent files before showing one question. The swapped trial preserved the same-size, same-time replacement and reported `64 copied · 1 failed`. The unchanged trial reported `65 copied`. The exact inventories showed zero private stages. The native result and trace SHA-256 values are `14bd7f1c3e5519c6aaab0cc383a3524b57defd8fb9c92c566fb1712f3d869911` and `aa4c96309771465fea7e49aa40acbe278449f544d5f9e1dbb5975af507d2d800`. The alternate C: root audit listed two pre-existing top-level explanation files. The run fixture was archived and the explanation files were left in place.

A separate Win64 probe exercised replacing rename through the Local provider's Win32 primitives on synthetic test files. The reader observed complete payloads while the writer ran. The witness measures the underlying storage route. Client create/open counts from the earlier paired application test remain a separate measurement.

| Storage and reader | Completed replacements | Attempts | Refusals | Complete reads | Reads overlapping rename attempts |
| --- | ---: | ---: | ---: | ---: | ---: |
| Registered NAS, continuous | 1,000 | 1,635 | 635 | 790,980 | 187,204 |
| Windows loopback, continuous | 21 | 263 | 242 | 1,001 | 582 |
| Windows loopback, 1 ms pause between reads | 1,000 | 1,437 | 437 | 614 | 582 |

All three variants observed zero missing names, partial payloads or other read errors, with the exact final payload and a clean fixture teardown. The continuous Windows loopback run exhausted the bounded retries with its private stage still present. The teardown removed that exact stage. Its reported status remains failed. The paced variant is functional coverage with a different reader load. Distinct second-export, protocol request counts, and live disconnect coverage remain open.

The joint continuous run is `20261228T115614Z-81616-22ce23f7887e402896e4236d1f4dc780` and its `artifacts/i71-replacing-rename/results.json` SHA-256 is `704096563bb9db649708cba115ce0adec67e53cfe92ab30a0a02864af900b73e`. The paced run is `20261228T120728Z-50344-7924379a61bc4510942b185f3066abf4` and the corresponding SHA-256 is `a849bfe2cc2b57152ac2b2856e82f38d31109f75a2260e7de5d21e0343dc66b2`. Read-only, watcher-sharing, directory and Windows loopback link controls record their actual statuses and exact inventories in the raw results.

## Keep both navigation

Three leased desktop attempts confirmed that the race preserved both occupants and published `report (3).txt`. The completed card named that exact path. The first attempt missed the collapsed card's More action. The next attempts could invoke Reveal but timed out observing the destination via UI Automation selection or F2. These attempts did not establish the cursor or Compare result. Their audits were clean.

- `20261228T115558Z-71672-b3295d291a454b2cabb748308bb9df17`
- `20261228T115746Z-62136-90be49828f6f44c6b191bf4aa8821f8d`
- `20261228T115958Z-71792-4490027ae6a54ede81ab7c43a6f89934`

The first native replay `20261228T122107Z-77676-259a1eac5c0b4195b502af3ddbb2d36c` passed its inherited race checks. Its test gate selected no Reveal or Compare samples. The corrected native replay `20261228T123737Z-78880-ac0eb3c0280545188998ff600b090332` passed on the fix build. On one volume and across two volumes, the destination cursor started at the original occupant. The completed card's Reveal action focused `report (3).txt`. Compare Directories selected the result among three right-side differences from the exact source and destination panes. The active desktop foreground stayed the same in both variants. The native result and trace SHA-256 values are `20e90bb2957aa886355468b8a0067217f15d445b7aa296245dc7c502e8614e70` and `f6d7124bc36bb598f27a8dbfa7732eb3f0dbb70529e76b9219b77492d7d4c180`. The audit was clean.

## Oversized Recycle reproduction

The real Shell path on the first candidate returned `0x80270036` for a 2,307,940,937,728-byte sparse original with 65,536 bytes allocated. It reported no bin entry and failed the original-retention assertion. This ran against an owned synthetic file. The raw run `20261228T122115Z-77676-36b68085cb1946a9bf54fa8687958677` had a clean audit. Its result SHA-256 is `075f61729202410cd6efea739d4286aa06eb9af99deb74750df7833f82a260a2` and trace SHA-256 is `0cdd04c97bb41e7b1c182a6b2c9a6fb25d518ecc15050fe573654c2367a678fd`.

## Isolated policy selection

Each x64 Release run took 200 timings of 1,024 pre-classified roots. All runs had the expected input count and nonzero checksum. Timing excludes storage opens and JSONL emission. The p95 targets this policy step. Whole-command admission and ready-question visibility have independent budgets.

| Run ID | Min | p50 | p95 | Max |
| --- | ---: | ---: | ---: | ---: |
| `20261228T122119Z-77676-f0e41b533cb447619991591c9cbf884c` | 24 µs | 25 µs | 39 µs | 41 µs |
| `20261228T122421Z-87700-f2a55acecd664d9f8fac66c27d37364b` | 38 µs | 41 µs | 51 µs | 56 µs |
| `20261228T123834Z-78880-0b30835bbae647ddb3f926ce8e5f5a77` | 24 µs | 40 µs | 42 µs | 48 µs |

The first observer expected a custom sink. The native test wrote the rows to its canonical `artifacts/selftest/last_run/perf/perf_metrics.jsonl`, which has SHA-256 `4b6906c7a737f78e2598afbfc6bf11d9a84f9b6761f9fdf81141f53f607cedf76`. The corrected observer found the second sample in the canonical sink, SHA-256 `840ed5b3bd741e989c86160f6884f6fea7fd5bbb8d30bb285a01d050d48925e8`. The selected case passed and the audit was clean in each run.

The fix build also met the isolated policy target with JSONL SHA-256 `30a9c73ed8e5560ae91d5f7975fd5f0ec2f19faddc8954c8478eae440b04a191` and a clean audit.

## Recycle fix and focused controls

The first fix replay `20261228T123733Z-78880-cc67bc2b298d4126befa907d3058f89c` returned `COPYENGINE_E_RECYCLE_SIZE_TOO_BIG` (`0x80270037`) before submitting the sparse file to the Shell. The direct original retained its identity, logical length and marker with zero bin entries. The mixed host task reached its own size question with the original intact. The observer canceled because it assumed the long-path prompt's narrower action set. An eligible oversized selection can offer the explicit task-scoped permanent-delete button. The replay's audit was clean and native result SHA-256 is `6cffb7bd97f12eff04399d8ce2630effba4c60830343f3496a3e944ada0cd2b1`.

| Focused control on the fix build | Run ID | Native result SHA-256 |
| --- | --- | --- |
| Registered SMB Recycle refusal and fallback | `20261228T123746Z-78880-979a99681c7f4b5683f635bd99d2bb7a` | `6426758f25f7bf257bc6ad020eb15670eb389e8d23b91f6151f5e3b6bf488ee4` |
| Bounded bulk Recycle resume | `20261228T123752Z-78880-0ac1b16fc14f415cbc9151a1a64b525f` | `3d255d77cf331c01a1a79f34d54ad4e833df76bae2b9a2bf6f5a0c66727da0b5` |
| Local safety, results and pane refresh contracts | `20261228T123756Z-78880-08c4e7492b0f442fa24bdbbbc8176aea` | `cb654ee79bf770e170a9b6babd95e2a466fc1735801bb1514a49644595105f4b` |

All three controls passed with zero skips, failures or disk audit issues. The Local safety case verified one refresh per affected pane for same-folder Copy, no refresh after a no-mutation Move Skip, retained selection, exact hard-link and same-object guards, case-only Rename with rollback, and real ACL denial before and after the destination folder was created.

## Final x64 Release replay

After correcting the test's expected actions, the selected-project x64 Release build for RedSalamander and the Local provider completed with zero warnings and errors. Its test-enabled receipt is `731f02484530b21356609f9f56f0a68cf81f5a801c595e0d919619f54fa0508f`, source snapshot `2600eff998aba8515498ff79397ee76b05ce8a7261cb2c016997f413c2894705`, and receipt file SHA-256 `a35706e9aac1326408e22f5d1242260ca71283d8c34e99e4426902772e6835ef`. The application and Local provider SHA-256 values are `7d50d5050427610ef6195882fae52f0ae074aefd128709b575b4d2031010f13f` and `7afa8876775f69a94e46d294136aaf748ab609b7286d59cfa0428481901b3dfb`.

| Exact filter | Run ID | Native result SHA-256 |
| --- | --- | --- |
| `Phase7_RecycleBinTestItemsPurged` with the over-volume sparse file | `20261228T124655Z-86028-102fe26851a34139b7cbe52063c92eff` | `f1181f61e6b54c1bd208c25475c95427b4173a91eaf2ac04c7fcd7b8bfb21500` |
| `FileOpsFamily_ClearflowPhase01_DirectoryMerge` with Keep both navigation | `20261228T124659Z-86028-0417e0408cc44e6e8c07ff739fc7a802` | `fd587c14bcc584e1ae40c3a0d710a32b75732da284603448a4c7ca6562129a79` |
| `FileOps_RepeatDecisionContracts` with 1,024-root timing | `20261228T124709Z-86028-02bac875792f432b8777223975fd7d4e` | `3c59114455c7ea36ee20101e3ec0a11c3357e35aa5c949bc2abff50dc66a5978` |

All three filters passed with zero skips, failures or disk audit issues. The Recycle case confirmed the direct `0x80270037` refusal and an intact original with zero bin entries. The mixed task presented one question for the oversized file and accepted Skip. The file kept the same identity, logical length and fixture marker. Its ordinary sibling was present in the bin with its original identity and payload, and the harness purged that exact entry. Read-only and long-path controls also passed. The Recycle trace SHA-256 is `5f260c572b5f3291274c36b40d05574c26034d767e51642c98b2da111567a7e0`.

Keep both Reveal and Compare passed again on both volume shapes. The final 200 policy samples measured 38 µs minimum, 43 µs median and 49 µs p95. One sample exceeded 1 ms and reached 22,328 µs. The policy JSONL SHA-256 is `67bfe3408a346498dbbba4d8c2e83f49dfd169e1a6cd0a40c5a5bf4437ab2f17`.

## Remaining scope

The real disk-full Copy remains paused. Tier 1 still needs ready-to-visible timing, an eligible collected Native SMB route, an independent cross-export Move and alias pairing, in-volume bin-quota and redirected Recycle coverage, the remaining route and metadata variants, and human translation checks. The live weak-identity SMB disconnect remains open. Tier 2 and Full qualification remain open.

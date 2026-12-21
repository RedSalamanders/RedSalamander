# I69 x64 Release and provider verification

## Move collisions and Recycle

The original fix was tested at `80dc1de42ca1add0ca6b096b8208f536f010b0ed`. The isolated x64 Release solution build produced receipt `ba29ffd1bd15e9d61013029b7b45ca74f05d210d1361ca4e19f6c0f68e1b81e3` and source snapshot `752360e60dec3cb0fb65f39666fae2d02c1badccf896f4fb2efe9d94c3cd86ff`. Both focused suites passed with zero failures and zero skips.

The retry build used receipt `62293bd886d27988c1d62aef5a2e31f875f9de4b0779561a84dcba93fe2e7d90` and source snapshot `a3eb849c3763411bfca2a83c190b85ec34619c528a52bf983cde829c48234e4c`. Both suites passed again. An injected one-time access denial and an injected one-time missing-bin report each left the source untouched on the first attempt. The app rechecked both files, and the second guarded Windows Recycle attempt succeeded. Each item used one collision answer, kept the destination bytes, and left a Recycle Bin entry that the fixture purged. Repeated access denial offered a separate decision for that file. **Keep source** kept the original. **Permanently delete** removed the approved original. The destination stayed intact and the independent sibling moved in both cases. The suite also exercised uncertain and committed-loss outcomes.

| Check | Archived run ID |
| --- | --- |
| Original collision rules | `20261221T135426Z-65592-46aa70bd237f4391af01717ce238b603` |
| Original Native and Managed continuation | `20261221T135525Z-32372-189a99997b924dbdb8cf677ec3c5099b` |
| Retry build collision rules | `20261221T140714Z-50824-a875abd706234864b38a4a11d271326f` |
| Retry and separate consent | `20261221T140809Z-4996-56d7153a713a4d75ad234ee98ff7abfc` |

The Native fixture handled sixteen equal-size and equal-date removals with one prompt in each Release build. The individual samples were 479.256 ms and 562.725 ms.

## Provider and alternate-volume evidence

The final focused Release build used source snapshot `3dab3601d1f11c8bef58d7464eb6a0d4ca4aca6f0fee666222f098903fd392cd` and receipt `5707bb5aeaa4ba30ba047c633dd32563902b4374277e0c317ad4da7595e5e38a`. The build had zero warnings and errors.

| Check | Outcome and archived run IDs |
| --- | --- |
| Controlled OneDrive | Fake Graph Copy in both directions, Create, Rename, and Recycle passed. `20261221T135816Z-66864-6b09f4156d3145a9a8dbaaaa7319e8f8` |
| Loopback FTP | All 49 lost-mutation-reply assertions passed. `20261221T140030Z-31164-83636f358cb047d28cd2ec1cabf01f0d` |
| Live NAS | Recycle refusal, mixed Move, corroborated Rename, and Delete by name passed. `20261221T141517Z-37476-650c6d15ae3c4ef08755d64a2d5826d6`, `20261221T141805Z-69688-62a3cc1d7c744277841a0ea6ebae2f10`, `20261221T141916Z-30588-27d8e6ce46714b1fabe935a7d263a022`, `20261221T142125Z-61784-8edbfa7ffe614463bb3258b368608b24` |
| Windows loopback SMB | The nested Bridge Copy and exact Rename passed against the independently checked NTFS backing directory. `20261221T142348Z-63068-89aa2d774e624acba9f162169185ca72`, `20261221T142432Z-46288-f261d9b2713047a09d20489c2988c0f7` |
| Live SFTP | Inline Rename, Batch Rename, and recursive Change Case passed with verified payloads and an owned fixture. The contained witness verified 195 artifact hashes against receipt `9c6366e84e5fdfac97f6cf256ee2bcc57e1b2fcd6da19ce3229d0b29b55bfcfb`. Its isolated settings were removed before archival and the normal settings digest matched afterward. `20261221T142350Z-31092-7b8905a1387a42c2b9720f7d5ba99000` |
| Registered alternate volumes | ACL cleanup and metadata-denied cases passed. The E: audit reported 46 entries, including retained older runs. `20261221T142608Z-45956-ee517def4d674524bfc38bcf7c8effc3`, `20261221T143953Z-22152-7ac7f8b8536b49568d4a70a7cf18b4c1` |
| Provider capability matrix | The corrected locked-source fixture passed. The fixture answered the sharing-violation card with **Skip**, checked the finalized result, and verified the source bytes and an untouched destination. The initial stalled run and the first repair run are preserved. `20261221T143635Z-35248-4e6b550d32f64dcf93f37323fac29867`, `20261221T140215Z-62696-702cdf0a2f37409eb81827c2f825726d`, `20261221T142152Z-71908-b1f95e8d936c4f10a415f859c4521b67` |
| Standalone provider contracts | Plugin Contract, Curl, Settings Schema, and Localization passed on the final focused Release build. The original standalone run recorded an S3 multipart completion-order failure. The later run passed that assertion. `20261221T143732Z-43676-746997e594b946ed917e01bc6423d262`, `20261221T141014Z-52968-aeecbbf61e9a44f4b537be1784ed8f33` |

The weak-identity NAS replay used the final focused Release receipt. Each route verified destination names and bytes with no leftover stages. Managed Move also verified source removal. Native Copy restored seven of seven folder dates across 310 files. Bridge Copy and Managed Move each delivered 350 files and reported eight unrestored folder dates, matching the independently read destination dates. The registered fixture's per-run directories were removed. All three sandbox audits were clean. Runs `20261221T144016Z-66552-3b58d6d118524fc6aee140fdc86c23c0`, `20261221T144150Z-55384-5478b1cbffd046abb5cd94d7c8b21ed9`, and `20261221T144349Z-71728-e845fa6107e7433d8f0fdc4499b0d831`.

## Full qualification

The first interactive x64 Release Full run verified the focused Release receipt and started the build-toolchain checks. An update restarted Codex during that stage, before the runner could re-attest the selected profile and publish a terminal verdict. Its validation checkpoint is `20261221T144558Z-60368-4ec816f490694afa820cff471bcf2d66`. Qualification resumed with a fresh build and Full run.

The recovered interactive Full run `20261221T152532Z-52532-39168682251f46cbafe563352672ca45` used `12116a8d3d7d9b6536532f63f97ac355351bf895` and re-attested Release receipt `95a50088e9201464211a0bde1ff02f4271b2478df713e55d99411bebc983ef3c` after the 35 passing toolchain tests. Full reported 2,631 passes, 17 failures, 95 skips, and a clean sandbox audit. Compare Directories passed 255 cases with 32 skips. Both viewer suites, Curl, and PerformanceTests2 passed. File Operations passed 268 cases, including repeat decisions, Recycle recovery and cleanup, and the provider capability matrix. Five File Operations cases failed and 63 were skipped. Commands recorded three native failures and a coverage-accounting failure.

The S3 directory-probe and source-revision timing checks missed their thresholds during simultaneous ARM64 compilation. The standalone rerun `20261221T173307Z-73552-6736e73aa9cf49569e29a44c1363620a` used the same receipt with the compiler idle, passed both thresholds, and had a clean audit. The tooling failures were traced to fixture identity, nested resource calls, conflict routing and case inventory expectations, and the missing-input vcpkg diagnostic. Focused tooling rechecks passed, including the Static CI phase.

### Release replays after the Full findings

The x64 Release build at `010ca54cabf1f9d996ee9d44244ae1eb46219de4` produced receipt `882a5ca4ed6086bdedcd9e8545d3ddf7a29cebe9d33bf28b767dcd9a23f6cb85`. The updated ARM64 Release solution cross-built with receipt `d9b7b8388584baff1af9159f89b8a4decee8168e1a2eeda8269080565e7ac927`. Both builds had zero warnings and errors.

| Focused x64 Release case | Outcome and run ID |
| --- | --- |
| Long-path collected decisions | Before the metadata fix, 425 conflicts took 425 answers. The rebuilt case took one answer, skipped all 425, and verified the files. `20261221T173536Z-33300-765f4d0512b849c287678351d3a86db2`, `20261221T175703Z-60240-3894ab9a731c46e0a8bbc056c9f08168` |
| Discovery retry | The initial replay ended on the listing refusal after counting 304 files. The existing-destination fixture accepted **Retry** and exposed duplicate discovery. It counted 619 files and four directories for a tree with 315 files and two directories. `20261221T173731Z-25420-f49a874a60704326a02939a20599d532`, `20261221T175848Z-71596-efcab1e702db4065895efc9dc659ba19` |
| Worker failure and Retry note | The partial Copy result and the informational sharing question passed with their item assertions. `20261221T175938Z-60052-cf1fa403e9bd4cd29fdd8e9b653e5ae6`, `20261221T180028Z-57228-863bebee5b8246bf8dadee115629e4bf` |
| Independent volumes | Passed with the registered alternate-volume fixture enabled. `20261221T180121Z-57820-b900f82606f54304be089c535f4e1839` |
| Collision and provider regressions | Repeat decisions, review remediation, and the provider capability matrix passed. `20261221T180214Z-58648-9157abb68b6d4d19ae8d127d5b1c3fcd`, `20261221T180307Z-50084-25e37f204d884752863c18d44cd23eb0`, `20261221T180534Z-72204-db1589955bc84a2f9cb90550a76e0583` |
| Commands | Shared Directories passed in isolation. The theme fallback case missed its timer deadline in Full, and its individual replay stopped at foreground handoff. The File Operations source-assertion replay reached a second outdated assertion about serial dispatch, now updated to check calls to the shared item policy. `20261221T180742Z-69808-408ca01a5d5d4a5ea11ed0664aa61690`, `20261221T180835Z-66944-ba1401cbdd8441a194171012d0216af0`, `20261221T180627Z-43424-f756cc2dd02644be8781c1d1a2c5db57` |

The failed listing closed its discovery scope with a partial count. The outer Retry started a new provider call with a fresh discovery cookie, so the task added the second listing's counts after closure. The focused runs had clean primary sandbox audits. The x64 Full verdict remains failed.

A focused Commands Debug replay at `85dac769a8a5f872bd717ce5cf7927f22903bfb8` reached the assertion for retained parent directories in parallel Managed Move. The Z: sandbox audit reported 147 entries outside that run. The updated assertion checks the completion flag before marking the parent incomplete. The Local identity assertion now follows the provider's call to the shared exact-identity helper and checks that helper's `FileIdInfo` query. The native Debug trial is `20261221T192027Z-8004-b6569c905354436197b5a70f9406fd92`.

### ARM64 build coverage

The test-enabled ARM64 solution at `12116a8d3d7d9b6536532f63f97ac355351bf895` cross-built all three profiles with zero warnings and errors. The test host is x64, so native ARM64 runtime coverage remains open.

| Profile | Build receipt |
| --- | --- |
| Debug | `3c0ebf0a493d1d360c7f2d46f07ae0b6d1ae733925936d553f7254d521a00e6e` |
| Release | `1ba07f112a9d79ac4d40db79b96598c485f3bc7395e1d02dde68febef8599a8a` |
| ASan Debug | `4df468ec4fc7af4c7172432d45d6c50b23e47ce2b02558ac98f1cfb307912e80` |

### Local PrePush

PrePush at `85dac769a8a5f872bd717ce5cf7927f22903bfb8` passed compiler-free validation. The x64 Debug profile passed all 14 unattended scopes with 1,881 passed results, 29 skips, and a clean audit. The rebuilt receipt is `8b3277f61dc8b83866d5e6a7af306f0fe80aac5f8840ac10f912ffa80254dcb9`. Its checkpoint is `20261221T181540Z-22452-31f5045e70c4400a89b96a2a56955d96`. The plan deferred Commands, File Operations, and the interactive ViewerPE and ViewerSqlite entries to desktop qualification.

The x64 Release profile passed all 14 unattended scopes with 1,878 passed results, 32 skips, and a clean audit. All 1,577 tooling tests passed. After the 35 passing toolchain tests, the runner rebuilt and re-attested the profile with zero warnings and errors and receipt `2d7aadda9dc5b8004e78a4a9de931128d123c863b9fb811297248cebacc4bc28`. The unattended checkpoint is `20261221T192213Z-58292-1339b5d8e24f4d93af166b5dc2acb213`. The change verdict is `PASSED` and the repository verdict is `NOT_EVALUATED` for this subset.

The x64 ASan Debug profile passed all 14 unattended scopes with 1,882 passed results, 29 skips, and a clean audit. All 1,578 tooling tests passed. The post-toolchain rebuild had zero warnings and errors and receipt `e54813a7724eba657e23324f28fa401394bd3094dc11cfc5a76d216679717a2a`. The archive is `20261221T204353Z-54968-16555160cc7043589652c5d3eaf03d13`. The change verdict is `PASSED` and the repository verdict is `NOT_EVALUATED` for this subset.

At the same revision, all three ARM64 profiles cross-built with zero warnings and errors.

| Profile | PrePush build receipt |
| --- | --- |
| Debug | `d50f2b3ce08c42f921d5e43f0d05b9abea88257bd22072dc4faeb853f0658aa4` |
| Release | `b10e539948e31544816572674ba044c2ce067069f8905a043ea522d80a589864` |
| ASan Debug | `9020345da48344eaf2fa981c8ebd81ce35fe617c6abb50550367698608a849d1` |

PrePush ended with `FULL_PASSED; repository NOT_EVALUATED` and exit 2. That result covers the selected unattended and cross-build scopes. The desktop entries deferred by PrePush and the native ARM64 runtime require separate evidence.

### Final focused Release checks

The x64 Release build at `458332f1ac3c292f22c0db58124ba8200c9df8b8` passed with zero warnings and errors and receipt `963525e97fcacff832074b4c1cc62aad40e38d65b9591e1f6e5251c895c6ac5a`. The focused Commands assertion passed with one case result and a clean audit in `20261221T230114Z-79432-d7d7af536f14462c872428b1aca41e94`.

Repeat decisions and Move source-removal remediation each passed three cases with zero skips and a clean audit on that receipt. The runs are `20261221T231118Z-32628-452a5f7b54a647dfbd9e1f18d38fc961` and `20261221T231235Z-62776-862cf555ec5442e2a79b66d294aef9a9`.

The focused theme fallback replay reached the real timer and passed with one case result and a clean audit. Its run is `20261221T231526Z-52392-f2177399f7ba42568ba14aa1cfd9d1d8`. The earlier Full verdict remains failed. The remaining discovery retry defect and native ARM64 runtime coverage keep Full qualification open.

## Remaining fixtures

This workstation had no registered FAT32 or exFAT volume, physical MTP device, or disposable live OneDrive Personal account for these checks. Fake Graph and the provider contract suite supplied controlled OneDrive and device evidence. The plan keeps real disk-full testing paused and excludes live Google Drive and SharePoint from this follow-up.

[I69 plan](../../../../../Specs/Plans/WIP/FileOperations_DecisionsAndResults_2026-12-14.md)

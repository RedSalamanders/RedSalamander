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

[I69 plan](../../../../../Specs/Plans/WIP/FileOperations_DecisionsAndResults_2026-12-14.md)

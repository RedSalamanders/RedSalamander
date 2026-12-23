# I69 focused Tier 1 and provider checks

The working branch started from main at `4ad0db8c2baa0a2b67a7dd10de1e36977049dd10` and picked up I70 at `83362b62bc84b6ef07271e4cb353c593fe9430eb` during testing. The runs below are scoped x64 Release checks. Full qualification was excluded.

## Folder metadata on SMB

The same registered weak-identity SMB fixture delivered 350 files across eight folders in each replay. Each replay independently verified the payload and stage cleanup. Managed Move also checked the sources were gone.

| Route | Baseline dates restored | Candidate dates restored | Baseline run | Candidate run |
|---|---:|---:|---|---|
| Bridge Copy | 0/8 | 8/8 | `20261222T103758Z-82092-eb9105b40dcb49afae5d0bf737d762a9` | `20261222T105137Z-96892-d43026bbc90c40d2b94ea25db2aac830` |
| Managed Move | 0/8 | 8/8 | `20261222T104010Z-59964-deb29200c3cd4de1a925169cda90e301` | `20261222T105349Z-78108-a3231eb57a2d4a9bb3f83e8338a2b1bf` |

The baseline receipt was `1f5dde17c7b498421d8cd6e4041e16ee8439479bfc76eca61b261f44ba70b2d2`. The candidate receipt was `aa648db33b34e37cc0f246999af698779a18262480e86291360d0bcca8dcaa6f` with source snapshot `f345e9b59e2fabc9a5d48dc15b939e671c4b59cec80fb2b8ebc8b8be0aea0dc8`. The observed transfer times were 46.532 to 46.215 seconds for Copy and 47.499 to 47.183 seconds for Move. These are individual samples. The C: harness audits listed 13 existing items outside the runs.

The four C: transfer records and the UNC reply-loss record below preserve results from the original runner output. Their archives are absent from the current C: sandbox. The integrated D: replay archives remain available.

The clean D: replay `20261222T105944Z-93652-b78d5d06163640db98bc303d46888397` covered the parallel and sequential walkers with unchanged, replaced, and redirected child folders. The file-index cases restored the original date for an unchanged folder and preserved the replacement's date. The held-directory replay `20261222T114021Z-78944-b51733091edd4f059a295a0941417290` verified child publication while the walker held no directory handle.

## Local decisions and results

| Check | Evidence |
|---|---|
| Change Attributes | `20261222T110025Z-92952-e321608ffafc4fec990a0b3f95470b9e` ran cancellation, quiet no-op, and failed read-only restoration. |
| Clipboard admission | `20261222T110108Z-94136-9cbc556d4eb34efbb6f13e1ebd106f47` exercised the private admission callbacks and stale readiness token. |
| Listing retry and Native-to-merge handoff | Both passed in `20261222T110155Z-94108-0cab32ed185f4b609f80b3afe06fd37b`. The overall Discovery selection failed its Publishing capture and aborted the multiple-folder case. |
| Collected collisions | `20261222T110453Z-94332-402550af86bc46bbad307dbc7464cb41` verified the 10,000-file Copy and Managed Move scenarios, limits, and changed occupants. The 12 local route samples checked every file. With ten collisions, collected Native and Bridge each delivered 502 files before asking. Inline Native asked before delivering one. |
| Known metadata loss | `20261222T111935Z-91140-cb4f5d83588e4d0b8df69ce1ed200cc3` exercised the native and bridge consent paths. The Native batch of 50 marked-only files and one file with an additional stream asked once per loss mask. |
| Repeat decisions | `20261222T112058Z-29732-07812d50f91442c7b6d1ba0aa05be0ec` passed. |
| Directory merge, Keep Both, and ACL | `20261222T112320Z-43548-fce911d138f449b2b3d05e9e501557ed` passed the same-volume checks. The D: and C: cross-volume replays passed in `20261222T113645Z-68624-93f41ce5f791412286a783de42f0f23f` and `20261222T113732Z-66436-58ed7cf097bc4f4197c5041805a85a0e`. The earlier D: run skipped three cross-volume cases because the alternate root matched the primary. |
| Admission | `20261222T112415Z-69440-98d7fc9dde0244b585df2318e3fae810` recorded 243 ingress samples on Local and loopback SMB routes. |
| Lost SMB rename replies | `20261222T105847Z-84148-e965c17efbae43019563e2da1b00ba01` injected reply loss after a direct UNC rename and each case-only hop. Every result reported one unknown completion and left one payload. |
| Multiple folder progress and accessibility | `20261222T113855Z-42596-4bae9da3c1204d399afa3be9c0c83` and `20261222T114120Z-72268-7967ab9b60fe4ef5bb86a53ad9e31180` passed. |

The focused D: replays above recorded zero primary disk-audit findings. The live Explorer folder creation was checked on disk. The operator stopped desktop input before Rename committed. Both seeded file payloads were still present, and the fixture directory was retired.

## Integrated Release replay

I70 changed File Operations and several provider executors. The integrated solution built with zero warnings and errors. Receipt `d66b8e18c7ad0ff140e5e409616ed2495889d5157683b95df31a8eb2ff2c0f4f` covered snapshot `d3c3dcc36ef0592bd430f879e941351b6f5b62ff11961972452d311dfdd7aec5`.

| Check | Result and archive |
|---|---|
| Discovery | All 27 results passed in `20261222T120712Z-95536-c3bd70d0b3794811a1f96c3c033be172`. Listing retry counted 315 files and two directories, with zero growth after closure. The sequence also covered Native-to-merge handoff and multiple-folder progress. |
| Publishing frame | A short earlier replay passed on the first attempt in `20261222T115244Z-64732-78ac8f27cb9b46118536ad328ab2e1b4`. In the integrated Discovery run the first two attempts returned `E_UNEXPECTED`. A third capture on the same paused publication showed 24 expected pixels and 1,048,576 of 1,048,576 bytes. The sample threshold and file assertions stayed in place. |
| Folder restore | The no-retained-handle case and the original, replaced, and redirected directory cases passed in `20261222T121022Z-101072-5b53086073254681ab6c94bdea71e7eb` and `20261222T121131Z-106108-692296ba02ce4ac1b167379c2197751f`. |
| Change Attributes | Cancellation, quiet no-op, and failed restoration passed in `20261222T121223Z-97268-ca9b5ea0f39f406d8538533807c33ad2`. |
| Weak-identity SMB | Bridge Copy and Managed Move again restored all eight folder dates and verified 350 files per route. Managed Move verified source cleanup. `20261222T121501Z-103544-6aceec8ad20940c8a455e311a1621d8c` and `20261222T121743Z-104708-5b4a39919b4a41d7a8764e8eb1306d3c` |

The first integrated collision test, `20261222T121314Z-101520-b8aae44c74ad41099fed1abea24d2707`, failed one scenario. The test sent **Skip + Apply to all** and still expected the earlier delete rule to remove the source when the old comparison returned. I70 had made the newer broad decision retire that rule. The updated fixture checks both answers with the same six file pairs. It verifies all source and destination bytes and the exact question, removal, and Skip counts.

Localization resource and fallback checks passed in `20261222T122020Z-105240-6ffc7803f9ac468596f28a0781ddd956`. Human review of the collision translations remains open.

The final solution rebuilt with zero warnings and errors. Receipt `ab4b6d23b9b0bd47c766c8fcf981fb656d18e9d09155b0c452ef10a7635096cc` covered snapshot `35c94a93ec1a56b200557c7f55901cffd4663babe13b7d7e746c665a86fa0c67`. The collision and Recycle rerun passed in `20261222T122956Z-109976-7108520f5b9e4fb9936647c6d1405a62`. One-item Skip kept the comparison rule active. Four collision questions and one separate permanent-delete decision removed three matching originals and skipped three changed comparisons. The newer **Skip + Apply to all** case asked twice about collisions, removed the first two originals, and kept all four later sources. Every destination kept its original contents. The same receipt passed the repeat-policy matrix in `20261222T123212Z-83604-6ed2ec954b20496dbec09cd40d7b5d39`. The native rerun also verified separate Recycle recovery and task continuation.

The non-activating ZIP Pack and Unpack round trip passed in `20261222T123403Z-67708-417c42a7fc5446d2b0af8750789cdf92`. The two legacy 7-Zip placeholders declared their read/seek and archive-change cases unimplemented in `20261222T123312Z-67708-263810071187407b947c4915b5dedcd8`. The mounted archive name-search and directory-size cases both passed in `20261222T123501Z-97996-875aa6df44524fd08dfaf293b0b0c84e`.

## Controlled provider checks

The contained replay verified all 195 artifact hashes against the final x64 Release receipt. Each named native test exited successfully. The initial control witness recorded the number of audit objects. An independent D: audit reported zero issues during the Curl cases. The live replay records the actual issue count.

| Fixture | Archive and exercised routes |
|---|---|
| Fake FTP and Curl bridge | `20261222T123624Z-23696-03427b2dd06e4034a7a2637cc21007e8` checked read, write, create, delete, and host-managed directory Move and refusal. |
| Curl receipts and provider policy | `20261222T123628Z-23696-168fdb9a5e4a4dc487686d5d338710f1` passed all 14 cases covering lost replies, partial trees, rename, listing, preflight, and read-only IMAP. |
| Fake S3 | `20261222T123806Z-23696-71d4d80725ab4caf872d12659ca173a9` checked read, write, create, and delete. |
| Fake Graph | `20261222T123810Z-23696-8338ef656ec14f1b883be3ff5b3766eb` checked Copy in both directions, create, rename, and Recycle. |
| Fake Google Drive | `20261222T123813Z-23696-86e4339a5e9a4e6cb5852332024bcbe0` checked read, write, create, Move, and lost Copy and Delete replies. |
| Provider admissions | `20261222T123816Z-23696-b01624a6903d447aad0b35d6feddfb50` passed the capability matrix. |
| Dummy and fake MTP | `20261222T123821Z-23696-0c5793abd9474b04b09a2fc0e1245f8a` exercised delayed provider discovery and serialized device Copy and cancellation. |

The standalone Plugin Contract and Curl suites both passed in `20261222T123828Z-23696-a601e51d56a44705931e07e17e60f962` with a clean D: audit. The plug-in checks reported S3 counts of 237 directory-transfer, 72 replacement and lost DELETE recovery, and 50 multipart assertions. Microsoft Drive passed 324, Google Drive passed 61, and Curl passed 267. The output also records the configuration-specific debug export skips.

## Live provider checks

The contained runs used the registered dedicated FTP, SFTP, SCP, and S3 fixture profiles. The runner seeded reviewed non-secret profiles in each case's settings directory, used the existing saved secrets, and retired the isolated settings before archival. The normal settings digest matched afterward. Each live D: audit had zero issues.

| Fixture | Result and archive |
|---|---|
| FTP, SFTP, SCP, S3 | All eight Compare cases passed in `20261222T124123Z-108364-bfb25d869ff14f2886746596d56e2601`. FTP and SCP exercised provider-native Rename. FTP also exercised partial batch continuation. S3 checked metadata and repeated Delete of a missing key. |
| SFTP scheduled Rename | `20261222T124138Z-108364-61fd6d6f751c4cfdbf0203e0ef8e6dbc` passed scheduled Rename, Batch Rename, and recursive Change Case with verified payloads. The fixture reported successful cleanup. |
| S3 file operations, first replay | `20261222T124143Z-108364-2927646963ff4fe5af75b9ea26f8f331` reached the S3-to-Local directory Move. Its archive records `move.copy-only.cross-root` and `S_FALSE`. The old fixture expected the source prefix to disappear and stopped there. Current S3 admission cannot bind an exact source for host-managed removal. The updated case requires a completed Copy-only result and checks both files byte for byte before running the remaining Delete and cleanup checks. |

The rebuilt x64 Release solution had zero warnings and errors. The last live replay verified 195 artifact hashes against receipt `3c765a9c3fa28bb4d359c1e323c0fa66f8705c4a493936d5ff017a73c53e8337` and source snapshot `667e0c67e1e1e3741f266a8d8e0d3c35a5a3b75014ec8ed1a8469e76b64faf11`.

| Replay | Result and archive |
|---|---|
| Compare across FTP, SFTP, SCP and S3 | All eight selected cases passed again. `20261222T125409Z-101132-bbd904bca31b49dda38833a4b77a61c4` |
| SFTP scheduled Rename | Inline Rename, Batch Rename, and recursive Change Case passed again. `20261222T125424Z-101132-5d3dacea78594a66a3ad7220110b8da4` |
| S3 file operations | The registered endpoint passed upload, download, same-connection object and directory Copy, Move and Rename, and Delete. The S3-to-Local directory Move reported Copy-only. Both the local and S3 file matched the seeded payload. The remaining Delete and owned prefix cleanup passed. `20261222T125429Z-101132-55a7b4c751724902a3d9321a9ef67f0c` |

The three archives contain no isolated settings directory. The normal settings digest matched after the replay. A final audit of `D:\RedSalamander.Perf` reported zero issues.

The final working-tree pass applied only whitespace replacements from the pinned C++ formatter. The receipts above identify the snapshots used for the native runs.

## Remaining checks

- Explorer Rename and actual clipboard handling remain open after desktop input stopped. The Explorer Create Folder check verified the created directory on disk. Wider paired Explorer timings and human translation review remain open.
- Physical FAT32 and exFAT, oversized or redirected Recycle, physical MTP, and live OneDrive Personal need fixtures. Live Google Drive and SharePoint remain deferred. The real disk-full branch stays paused.
- The weak-identity SMB disconnect check used lost-reply injection on UNC paths. A live disconnect for that fixture remains open. Equal-shape paired SMB throughput and open counts and the specified admission and ready-question latency percentiles still need measurement.
- Strict metadata preservation remains a settings proposal. Native ARM64 execution and repository Full qualification remain open.

[I69 plan](../../../../../Specs/Plans/WIP/FileOperations_DecisionsAndResults_2026-12-14.md)

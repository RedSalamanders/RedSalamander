# Move collision rules and Apply to all

The test-enabled x64 Debug build of the working tree at `ff41b60dbd77c5671fb40b32a093646376607158` completed
with zero warnings and errors. The source snapshot was
`91562b713ebefe30d0e78c292dd32106ab519351d09230c962308a1fff47c3d7` and the build receipt was
`8d1a80ea44e42e01da1a4f21b4e8339c4373369c671cbe9e00158e9f9d4e7d26`.
The executable SHA-256 was `285d3f80755f497e5aff63df586de1f996380257a42475a6fc390771ea7dc80d`.

| Non-activating case | Archived runner ID | Passed / failed / skipped | Native results SHA-256 |
|---|---|---|---|
| Baseline review remediation | `20261204T181848Z-79676-261762f05ad14ce8a7e33d31bbaac1d4` | 3 / 0 / 0 | `a3d0564848bbb1d6cc27547f5c718c0ecc5ea24fd1c81a75e16605e4d0c924e5` |
| Review remediation and rendered card | `20261204T184507Z-67804-799714ce89ea46a99d8a954da2ed8b41` | 3 / 0 / 0 | `a5d870f92972bd2fe3352158d7e28f9fc4a9a13eef8953d54a626336708c2be5` |
| Repeat decision and policy placement matrix | `20261204T185344Z-4012-83b4c97f57f04b86a03e0a275112b01b` | 3 / 0 / 0 | `7dca6e811a96229d18718d0ff9722bdb3dfaffab0e29494d075b85c2487fb661` |
| Registered NAS Move and same-file loopback alias | `20261204T185501Z-79236-51c61cdb0796426f84751ff3aab60c0c` | 3 / 0 / 0 | `5f6f0e0258906c1c3893ed921f9061a13d9b99e3c4dfd52a9f815ba767b97b1a` |

The checkbox and the named same-size rule each reused a decision for a second same-size pair whose date
comparison was reversed. Each task removed two eligible sources, preserved both destinations, and asked
separately about a third pair with a different size. The third source and its destination survived.
The rule matrix checked applicability, nondefault placement, disagreement and withholding without the
ordinary Delete source offer.

The registered NAS fixture recycled the distinct C source and preserved the destination. The same-file
loopback alias, stale registration, unregistered share, and changed destination controls kept their sources.
This run used the owner-attested, registered test export and verified the build receipt before execution.
An earlier generic SMB run, `20261204T185235Z-86796-536ab008a1464472b271a9ffc815d417`, passed the two mixed
Move directions. The verified-root witnesses were outside that run's attested scope.

## Card review

The [captured card](move-collision-card.png) shows the checkbox's same-size scope before the actions,
separate source and destination date and size rows, the Collision rules menu, and direct Delete source
and Cancel buttons. The layout check verified the full question, the checkbox help, and the action labels.
The rule matrix verifies which choices the menu receives for each comparison. The capture uses the
destination-conflict documentation fixture, en-US, dark theme, 900 DIPs at 144 DPI, and invented paths.
It is the unedited runner image with SHA-256
`8bc48b1ea19a5a38ff86896b3fcb6f8344fc2af6861f953564ad163b63700e88`.

## Timing and acceptance

The same-machine Debug traces measured the local distinctness controls in single runs.

| Control | Baseline µs | Candidate µs |
|---|---:|---:|
| Same entry | 36,719 | 45,749 |
| Different entry | 41,099 | 43,614 |
| Identity-less replacement | 43,717 | 41,499 |

The candidate matrix reported 46,018 to 48,093 µs per 16-pass batch with the stable checksum
`3,332,096`. The control timings include file I/O and responder scheduling. They provide focused
Debug evidence. Paired Release performance and full repository qualification are pending.

The runner returned exit 1 for the 13 pre-existing disk-audit findings in the marked test root.
The focused native cases above passed. The warning-only build at
`20261204T183120Z-86308-3626f74e4faf4059aa694e37c7856816` and the screenshot-fixture failure at
`20261204T183724Z-49888-b6f21cf998a84bf282ec72456809c85a` remain in the runner archive.

| Run | Performance JSONL SHA-256 |
|---|---|
| Baseline | `75f16474568f50920c64fdb7f9bb71d05db0b09847087cb31eaee493aa453dfe` |
| Review and card | `8f7ea1c5e258033a50ce57cac05e4f637acc698ee395702284606d7624c18fa1` |
| Repeat decisions | `fba80991b21501703a25b827fbb72b9496cbc986b0048ebc93b2016e7f5da3a7` |
| Verified NAS | `47917a8404e285ad8627669dfebcd02ee67ee88f8b3d9eaadc84b5cd27e3f9e0` |

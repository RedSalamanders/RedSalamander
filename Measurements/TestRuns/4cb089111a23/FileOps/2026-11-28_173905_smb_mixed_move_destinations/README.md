# I66 mixed Move with Local and SMB destinations

The test-enabled x64 Release solution build on `ab6b2396a52bea3b027ed5ba8cc041f25ff93f0a`
completed in 7 minutes 39 seconds with zero warnings and errors. Its verified receipt is
`62cf413a084572e4d26a09412327f619be63897b179b7e809fb1fd81e3e4d73f`. Both invocations selected
`FileOps_SmbMixedMove` through `Tools/Run-AllTests.ps1 -Suite FileOps -CaseFilter FileOps_SmbMixedMove`
with `-NonInteractive -SkipBuild -Configuration Release -Platform x64` and the existing marked C sandbox.

| SMB fixture | First task source authority | Exact run | Case time | Passed / failed / skipped |
| --- | --- | --- | ---: | ---: |
| RubyGloom Samba | Corroborated facts | `20261128T163905Z-71564-5237f6490e0b4858bf445205967b8ab1` | 1,234 ms | 3 / 0 / 0 |
| Windows SMB | Exact identity | `20261128T164000Z-69864-34cce8aded6346bbb78ffdc694d620ca` | 219 ms | 3 / 0 / 0 |

Each first task moved a Local item natively and an SMB item through Managed Move into Local storage.
The second task moved an SMB item natively and the published Local item through Managed Move into
the same SMB share. Both tasks completed with typed Native and Managed receipts, one Managed stage,
the expected bytes at the destination, and both original paths absent. The transfer back to SMB
used the Local publication from the first task as its Managed input.

Each run verified both SMB outputs before removing them and removing their empty fixture
directories nonrecursively. A second read-only check confirmed both exact fixture children were
absent while the registered roots remained reachable. The original C machine-resource manifest
matched SHA-256 `1779448AD25C15B19C41F1CD0A1C81D68C7711CFE834DF2B9EE7599A3BBD7A22` after
both runs, including the temporary Windows SMB registration.

| Run | Native results SHA-256 | Trace SHA-256 |
| --- | --- | --- |
| Samba | `6B545CF6F3AC467C27A1E2D2CE50CA8794CB48DEEE956AC0A790A83D383ED80C` | `12E633C881BA390F26100761B0493CAFB1A786198AF1AA20FE2446956E1484AD` |
| Windows SMB | `ADC4DCE23BEF88DE7E2CD79F9CF61270B4EF67BD0C334DF8B02A20681B044561` | `D9FD307E278F6332252822D618628E95B99FD14D5C56A6A9A7A5E90BEA9B2730` |

The raw files are under `artifacts/selftest/last_run/fileops` in each completed-run archive. Both
runs retained the filtered verdict `NOT_EVALUATED` with exit 2. The sandbox reported 13 existing
disk-audit issues and left a previously refused stale run untouched. Live Copy-only and hosted
native qualification retain their own open gates.

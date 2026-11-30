# I66 authenticated FTP and SCP provider Rename

The test-enabled x64 Release solution built at `cd6bcb7c83db6011d71540fd27635a4685d54247`
with zero warnings and errors. Both launches verified artifact receipt
`d23547722094004a619d360a306d1c9bc3ef6ee251a353fd74d77cc00dba2c1c`.
A preliminary Release build omitted self-tests and its receipt stopped the launch.
The published results use the corrected build with `-EnableTests`.

| Protocol and selection | Owned run | Result |
| --- | --- | --- |
| FTP `remote_ftp_native_rename` | `20261130T071255Z-97980-c41f03e1af22483a9e5a9cd512a3b4ed` | 1 passed, 0 failed, 0 skipped. |
| SCP `remote_scp_native_rename` and `host_services_startup_selection` | `20261130T071242Z-97980-e9367687627e4be49fd435a4fecc0d02` | 2 passed, 0 failed, 0 skipped. |

Each configured server authenticated. The plugin's `IFileSystem::RenameItem`
returned `ERROR_FILE_EXISTS` for the observed occupied sibling and preserved
both payloads. The free-name call succeeded, retired the original and preserved
the destination and occupant bytes. Each selection verified nonrecursive removal
of its owned files and fixture directory. The `compare.selftest.curl_native_rename`
rows both recorded `hr=0` and cleanup witness `value0=1`.

The user saved the Windows Hello exception on the two dedicated profiles. Each
launch imported only its registered profile and used no desktop activation.
The installed settings digest matched and both scoped seed files were absent
after archival. The passes qualify the provider-native route. Scheduled host
Rename admission has its own qualification requirements.

## Earlier FTP timeout

Run `20261130T064854Z-69084-dac11191cb774db48f5387bd0e9b54d8` used x64 Release
`902538ecdbc31e0045e6b94f2c0632c20e8ff339` and receipt
`e511d801bd923f9a88481a726ae1df737e9201e1922c0fb04f0c2f6f2ed2906a`.
Both registered fixtures authenticated and passed their read-only listing cases.
The broader `remote_ftp_continue_on_error_partial` case reached three successful
fixture writes and exceeded the 240-second containment limit in process 59928.
The last trace records entry into that case and the last metrics record the writer
commits. The specific blocked call, terminal Rename result and cleanup were
unverified. The exact fixture name was absent in the checked RubyGloom SMB locations.
The isolated profiles retired and the installed settings digest matched.

## Retained evidence

Raw evidence is in the owned C: sandbox under `evidence/completed-runs/<run-id>/artifacts`.

| Artifact | SHA-256 |
| --- | --- |
| FTP native results | `f72ca3e6fe43e9e3c5a761ce018bea6e270fdd368f63c504bbf02b6df7cca266` |
| FTP native launcher report | `9c65ed988acd8677878d0b558dd4941a9f5f2fea36141bdbe579be331ab3c9d4` |
| FTP native metrics | `60efbae219961963348d2fc34fe7d5966e41e735b5bbd5704b67d87d8da86020` |
| SCP native results | `d12ea204ae358f2b61466865bc59e49ae4a2de9d1030d0f100856a25c4e7881a` |
| SCP native launcher report | `4e6bd0b8f003b06c77b4f6c7454787d81024d67a2c15b87fde68574311954b58` |
| SCP native metrics | `e772a541e7538adfecbf00c1f26c909a846ad66b0ec02c18fb84e95b58e0544a` |
| Earlier listing case results | `c86760fee35dbe5ab19a9f78d4212225226b18126943f9c51a83ca0e94309062` |
| Earlier FTP timeout trace | `c6b986168702d0b3ae8ac192f112e9b3ef33a64f80d0e5661195b518d05b329b` |
| Earlier FTP timeout metrics | `a38d7a8a0e27e191d347a47675b27805e24bca41185675c46355279a6a20f212` |

[Remote test contract](../../../../../Specs/Testing/Testing_SelfTestRemoteCredentials.md#comparedirectories-remote-smoke-optional)

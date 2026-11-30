# I66 bulk FTP Rename timeout investigation

The original authenticated live FTP partial-result run
`20261130T064854Z-69084-dac11191cb774db48f5387bd0e9b54d8`
reported the FTP and SCP listing passes, wrote its three FTP fixture payloads,
and exceeded its outer limit. It recorded no terminal result for
`remote_ftp_continue_on_error_partial`. The two focused authenticated
single-item Rename passes have their own [evidence](../2026-11-30_081255_i66_authenticated_ftp_scp_rename/README.md).

## Failure boundary

| Run | Observation |
| --- | --- |
| `20261130T082905Z-37976-7ff5db93d27d48908c96036cf63df96b` | A read-only `remote_file_ftp` selection pointed its isolated FTP profile to the exact retained original fixture under the registered root. FTP confirmed the directory still existed. |
| `20261130T083439Z-99968-aac03e2a92e14f62beb968f92b811db2` | The authenticated FTP listing passed and the broader FTP case stalled again. Two identical native, symbol-only snapshots captured the owned window thread, then the outer job retired the contained child. |

Both investigations used x64 Release `902538ecdbc31e0045e6b94f2c0632c20e8ff339`
and receipt `e511d801bd923f9a88481a726ae1df737e9201e1922c0fb04f0c2f6f2ed2906a`.
They ran without activation and retired the isolated settings with the
installed settings digest verified. Snapshot capture checked the exact process image,
creation identity and thread owner. It retained symbol names and source locations.

The relevant frames in both snapshots were

```text
FileSystemCurl!SharedCopyMoveJobScheduler::WaitJob  FileSystemCurl.CopyMove.cpp:119
FileSystemCurl!FileSystemCurl::RenameItems          FileSystemCurl.CopyMove.cpp:4516
CompareDirectoriesEngine.Tests.Cases.RuntimeAndRemote.cpp:2641
RedSalamander!OnMainWindowCreate
```

The Copy and Move assertions had passed, because the case returns on either
phase's failure before reaching `RenameItems`. The captured window thread
waits on a condition variable for the shared worker job. The source shows
that named-profile workers resolve the connection through
`IHostConnections::GetConnectionJsonUtf8`, which requires synchronous dispatch
on that same window thread. The window thread's wait prevents that dispatch.
The two stacks are caller observations. The connection dispatch dependency
is established from the provider and host source, which matches the
implementation on published main.

## SFTP and scheduled commands

`CanScheduleRename` requires both typed route capabilities and
`IFileSystemObjectBinding`. Curl exposes the probed single-item Rename
interface for SFTP, and supplies no exact item binding. The documented and
verified response to SFTP Batch Rename or Change Case is a refusal before
dialog admission or mutation. The qualified SFTP F2 path and authenticated
FTP and SCP provider-native single-item Rename paths remain usable within
their documented scopes.

The pinned libcurl 8.23.0 SFTP quote path requests overwrite, atomic and native
flags. FTP specifies the old and new pathnames for `RNFR` and `RNTO`.
Neither path supplies the host's required exact item binding in this provider.
[libcurl SFTP quote implementation](https://github.com/curl/curl/blob/curl-8_23_0/lib/vssh/libssh2.c#L1883-L1893) · [FTP rename command specification](https://datatracker.ietf.org/doc/html/rfc959#section-4.1.3) · [Provider contract](../../../../../Specs/FileSystem/FileSystem_FtpSftpScp.md#scheduled-sftp-rename)

## Fixture retirement

Private test-enabled x64 Release diagnostic `2a786c7821f64fe2d7647c5eed3b4bd68c177e7b`
built with zero warnings and errors. Its byte-verified receipt
`93d5cd4efea2007373d0e85adf7dd2d717023b0800a17abe5895b6dcabac39c4` ran the exact
`remote_ftp_i66_retire_timed_out_fixtures` selection in
`20261130T084849Z-114628-f109d0ad2cca47feb7d9a2ddf0d27dfc`.
The selection passed with zero failures or skips.

Before nonrecursive deletion, the test checked the registered root, the two
exact generated fixture names, directory types and the known payloads.
FTP verified four file removals and four directory removals per fixture,
including both fixture roots. Both retirement metrics returned `hr=0`.
The isolated settings retired and the installed settings digest matched.

## Archive identity

The complete raw evidence remains in the marked C: sandbox at
`evidence/completed-runs/<run-id>/artifacts`.

| Artifact | SHA-256 |
| --- | --- |
| Read-only fixture probe report | `8f78d0e4d1e7e471b49b27be303cb2bc0d8ca35ff2f9b66fd52fea209d092d58` |
| Read-only fixture probe native results | `257bafa5cdd7e0fbe9a73a1e2e4c51dde774100e67dede8fda789c65f015b0f5` |
| Each identical owned stack | `ee1864537ea590c62ad2e60629f40a360e978a97b271e6709988967f7fa9c2df` |
| Timeout replay trace | `a636f85cdbe2b7cf777c28bb422286db87c4ca1751c291e9896d4f00ac5c5221` |
| Timeout replay launcher report | `8beb210fedaa68ce9b6d204167b0b0cf9dce4d9b39332f262c12de7f0a9e3309` |
| FTP retirement launcher report | `b9a2b391a0cc8c3ff5fdd2d96009648d5f33e728cc6e8b879fd4988a2269584e` |
| FTP retirement native results | `3fdf459709da17653a065cecb944785d0ca59a1eeaa16b66eefe55f7db0475f9` |
| FTP retirement metrics | `e652f53f0c56272687e244dbba520cc6ea21983880a2d79ca326f80c670ce5e6` |

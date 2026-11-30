# I66 SFTP, FTP and SCP Rename coverage

The three non-activating selections used the same test-enabled x64 Release
build at `902538ecdbc31e0045e6b94f2c0632c20e8ff339`. The launchers verified
receipt `e511d801bd923f9a88481a726ae1df737e9201e1922c0fb04f0c2f6f2ed2906a`
against the binaries and source snapshot.

| Selection | Owned run | Result |
| --- | --- | --- |
| Live SFTP `Phase16_RemoteSftpInlineRename` | `20261130T062226Z-62692-960c4a48017b4d89a4f3176dfbc818da` | 3 passed, 0 failed, 0 skipped. |
| FTP loopback `C0_CurlCommittedMutationResponseLost` | `20261130T062711Z-66196-3fac6c226a5948839a2d1875c947f917` | 3 passed, 0 failed, 0 skipped, including 49 provider assertions. The filtered repository verdict was `NOT_EVALUATED`. |
| Registered FTP and SCP sign-in preflight | `20261130T062835Z-74776-fd2f2489fa5d4c66b60e0de94b71f7f8` | `remote_ftp_continue_on_error_partial`, `remote_file_ftp` and `remote_file_scp` each skipped because the profile requires Windows Hello. |

The SFTP Batch Rename and Change Case commands produced the expected
non-blocking unsupported warnings. The same fixture passed a free-name file
rename, a case-only file rename, a folder rename, and an occupied-name refusal.
The test verified the fixture payloads and nonrecursive cleanup. The installed
settings digest matched after the authorized isolated SFTP profile copy retired.
Positive Batch Rename and Change Case coverage remains open because the SFTP
provider has no exact item binding.

The FTP loopback fault test exercised the provider's committed Rename and
Delete response-loss behavior. The live preflight kept Windows Hello enabled
on both registered test copies, then retired the copies and verified the
installed settings digest. Both live profiles stopped before server contact.
The earlier automatic approval review rejected disabling Windows Hello on the
isolated FTP and SCP copies. Authenticated live Rename remains open for both
protocols.

The first sign-in preflight's native case results survived a launcher log-path
error in run `20261130T062557Z-8372-7d7e8a5d987742c0bf7aa69e319610cf`. The replay
kept launcher output outside the app-managed result directory and confirmed
both sign-in skips. The final preflight also included the live FTP Rename case.

Raw evidence is retained in the owned C: test sandbox under
`evidence/completed-runs/<run-id>/artifacts`.

| Evidence | SHA-256 |
| --- | --- |
| SFTP launcher receipt | `9ce6474c79c58c6c30baa3764ea7b0bb4384d37d4b2d1c60554d34266c0bbcda` |
| SFTP native results | `861192979fa57e7970023d99b77ce53ab7f595631fc1d5d3c55acb62ae3488` |
| SFTP raw metrics with both refusal rows | `b398f3a37232531c2a139e54217f85fde56469b6928cf03da3f07f0b492a92e3` |
| FTP loopback native results | `39cabd3f9f35f609fa97e67ac87486621078b0600739f09cbb84a0b8c4b558df` |
| FTP loopback runner summary | `8187f16c8b13289f3e8521c06f4fcb02a22d4b3b852546f980d5c72b569a1494` |
| FTP/SCP preflight launcher receipt | `c983b8147ffeca675a937879d366504da65d80048a7caacdaa03dd9e125bb502` |
| FTP/SCP preflight native results | `1a1fa29eb6294a2e56846e24873210a73c677e66b931015021aa22949ec4bb49` |

[Scheduled SFTP Rename contract](../../../../../Specs/FileSystem/FileSystem_FtpSftpScp.md#scheduled-sftp-rename)

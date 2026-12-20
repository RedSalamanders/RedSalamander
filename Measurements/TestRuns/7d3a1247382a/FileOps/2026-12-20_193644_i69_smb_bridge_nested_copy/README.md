# I69 nested Bridge Copy on SMB

The test-enabled x64 Debug build at `2013641047e61c8b8ea20b5f915f10ce72575209`
completed with zero warnings and errors. Its workspace snapshot was
`7eafd13ae2c292493d23640c418d332779c7c3ce5abf96936bad860d8cc09782` and its build receipt was
`d923d9fb7d3b2f3b2599fe08a8dc486d47b987568b3e02bfb9d78e79a3b4d85f`.

`FileOps_SmbBridgeNestedCopy` ran without activation. Both sides used the same Windows
SMB 3.1 loopback share with a disposable NTFS backing directory. Independent reads matched
the SMB file and directory IDs to the underlying NTFS objects. The directory pin blocked
delete access until its handle closed.

| Candidate replay | Copied before first prompt | Terminal card | Stages created | Stages left |
|---|---:|---|---:|---:|
| Same-size, same-time substitute before Replace | 64 of 64 | 64 copied · 1 failed | 64 | 0 |
| Original target approved for Replace | 64 of 64 | 65 copied | 65 | 0 |

Both replays used one collected question. In the first replay the substitute kept its ID
and bytes, the original target remained parked, and the source files retained their bytes.
The item reported `ERROR_REVISION_MISMATCH` and the task returned `ERROR_PARTIAL_COPY`.
The original target in the control was replaced with the incoming bytes. The exact disk
inventories and both cards agreed. The managed runner recorded three passes including
setup and cleanup, zero disk audit findings, and filtered repository coverage.
The wrapper removed the temporary SMB registration and the disposable fixture.

The baseline at `65b8715ce36bf192d7c848d022622e8eed3bfdb6` asked before any of the 64
clear files in both replays. The stale attempt preserved the substitute and stopped with
four successful copies and one failed item. The unchanged Replace control eventually
copied all 65 files.

| Run | Archive ID | Run counts, passed / failed / skipped |
|---|---|---|
| Baseline | `20261220T192557Z-39580-0b944caef94b4dcbbbc0c929ba52a5df` | 2 / 1 / 0 |
| Candidate | `20261220T193644Z-48052-ad42c2b24a2e40139e7a86f0c29b4f5e` | 3 / 0 / 0 |

| Run | Native results SHA-256 | Native trace SHA-256 |
|---|---|---|
| Baseline | `c2cd135e82067bac384c5907d3d17762a6162409696ddbbb7d7ea92ea2af3828` | `b9e3b5246c25f35fb75680fb220445ca81b001ea8ed79c1c6c2181e7eaeefa08` |
| Candidate | `388dba8de49da4b6334972592f588fe0c49a92cdd18968aac2c473ad3a6760af` | `eb0098c5f83c41bd2701eb6bf44983897ac927520e3de5240e61b499d540f7c7` |

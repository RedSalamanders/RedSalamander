# S3 / S3 Table

RedSalamander includes two AWS-backed virtual file systems implemented by `Plugins/FileSystemS3/FileSystemS3.dll`:

- `s3:` for Amazon S3 object storage
- `s3table:` for S3 Table buckets, namespaces, and tables

## Recommended: use Connection Manager

Use **Commands → Connections Manager…** to store AWS profiles securely.

- Typing `s3:` or `s3table:` with no bucket/path opens Connection Manager filtered to that protocol.
- Saved profiles can be opened with:
  - `nav:<connectionName>`
  - `nav://<connectionName>`
  - `@conn:<connectionName>`
  - `s3://@conn/<connectionName>/...`
  - `s3table://@conn/<connectionName>/...`

Connection Manager stores non-secret fields in settings and keeps secrets in Windows Credential Manager.

## Navigation syntax

### S3

- `s3:/` lists buckets
- `s3:/<bucket>/` lists the current prefix inside a bucket
- `s3://<bucket>/<path>` is also accepted

Examples:

- `s3:/`
- `s3:/my-bucket/`
- `s3://my-bucket/logs/2026/`

### S3 Table

- `s3table:/` lists S3 Table buckets
- `s3table:/<tableBucket>/` lists namespaces
- `s3table:/<tableBucket>/<namespace>/` lists tables as `*.table.json`

Examples:

- `s3table:/`
- `s3table:/my-table-bucket/default/`
- `s3table:/my-table-bucket/default/my_table.table.json`

## What each file system can do

### `s3:`

- Browse buckets, prefixes, and objects
- Open/download objects
- Upload new objects
- Overwrite existing objects
- Delete objects
- Delete the listed contents of a virtual folder recursively
- Move and rename objects and prefixes within the same connection

Notes and limitations:

- A recursive delete works from a list of objects. A later arrival can keep the folder visible.
- **Moving within S3** checks that each file is still at its destination before removing the original. If the delivered file disappears or changes before that check, RedSalamander keeps that original. The two locations can still change between checks.
- **If others can write to the same key**, use Copy and verify both locations before removing anything. For Delete and Move, RedSalamander checks the current version when available, size, last-modified time and ETag just before removal. S3 checks the ETag during removal. A replacement with the same ETag can still be removed after the last check. Without versioning, a replacement can also match every recorded detail within the same timestamp interval.
- **Replace on upload or within S3** checks the recorded destination before publishing and asks S3 to match its ETag. A same-ETag change after that comparison can still be overwritten.
- **If the result is uncertain**, check both locations and any available version history before trying again. RedSalamander keeps delivered objects and recovery backups on an unresolved Move. Keep any `.rs-bak-` objects until you verify the contents. Save the details before closing the task. Its recovery record is held in memory and cannot resume after a restart.
- "Folders" are virtual path prefixes, not real directory objects.

Cross-filesystem transfers require the source to support export to the destination and
the destination to support import from that source. RedSalamander qualifies the requested
paths and operation before starting the task.
If safe removal is unavailable, the task can offer to copy and keep the original.
A Move from S3 to a local disk uses this choice. The files remain in S3 after the copy.

### `s3table:`

- Browse table buckets and namespaces
- Open tables as generated `*.table.json` documents

Current limitations:

- No upload/write
- No delete/rename/move

## Plugin settings

Open **View → Preferences… → Plugins** and select **S3** or **S3 Table** to configure:

- `defaultRegion`
- `defaultEndpointOverride`
- `useHttps`
- `verifyTls`
- `connectTimeoutMs`
- `requestTimeoutMs`

S3 also exposes:

- `useVirtualAddressing`
- `maxKeys`

S3 Table also exposes:

- `maxTableResults`

## Troubleshooting notes

- If a profile keeps prompting for credentials, prefer Connection Manager over embedding defaults in plugin settings.
- If you are using a custom endpoint or self-signed certificate, check the S3/S3 Table plugin settings and your Connection Manager profile.
- If a folder remains after deletion, refresh it and inspect the remaining objects before starting a new operation.

## S3 browsing example

The production S3 provider below browses an invented bucket on a private loopback
fake API, with generated documents. The fixture creates no public cloud resources
and uses no account credentials. This illustrates S3 object browsing; S3 Table
query execution has a separate provider contract.

![S3 provider browsing the generated demo-library bucket](res/provider-s3.png)

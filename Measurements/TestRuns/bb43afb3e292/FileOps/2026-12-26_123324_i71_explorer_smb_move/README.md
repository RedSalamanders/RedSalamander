# I71 Explorer Delete comparison and SMB Move Retry

Base `bb43afb3e2921d47dd60fd3f18ede511172d7e03`. Baseline test-enabled x64 Release receipt `2c2a0ca976e5091bcc26931829f165d9055e0e93b77142b4b35a93beee0cdc2b` and source snapshot `e2371d9f3ef57168c1304b929cffc0e457071c003a1cf7b9a9a60ab5729725fc`.

## Paired Explorer Delete comparison

Run `20261226T123324Z-36624-cdc814a928984fdb9d9424d2e2c614c1` completed eight disposable trials on Windows build 26300 and NTFS. Each surface used the same unelevated account, fixture bytes and ACL. Both run orders used fresh fixtures. The pre-action `DELETE | FILE_READ_ATTRIBUTES` open returned success. The probe adding `FILE_WRITE_ATTRIBUTES` returned Win32 error 5. The desktop lease and isolated profile were verified and the disk audit had zero issues.

| File | Explorer | RedSalamander |
| --- | --- | --- |
| Ordinary | One permanent Delete confirmation. Removed in both orders. | One permanent Delete confirmation. Removed in both orders. |
| Read-only | Permanent Delete confirmation followed by an administrator-permission prompt. The file stayed in place. | Permanent Delete confirmation followed by separate read-only consent. The task reported `Outcome unknown` with `0x800703E4`. The file stayed in place. |

The read-only originals retained their NTFS ID, bytes, last-write time and read-only bit in all four trials. Explorer's elevation action was left unused. RedSalamander stayed unelevated as specified by OD-3. The app result classification after the denied read-only cleanup remains open.

Time from shortcut to observed first question was 141–207 ms in Explorer and 361–386 ms in RedSalamander. Release read-only consent appeared at 485–496 ms. These are measurements from this paired run. `Delete-results.json` SHA-256 `028440E5249DF850EDBFE7199C5A883B008915EB9BE52BE62A6E19D118EB444A`.

## Baseline SMB reproduction

`FileOps_SelectionShapeSmb` failed in run `20261226T123357Z-74072-132f0e36e0ad4f8a8245e630d6562a0c` with zero disk audit issues. All six transfer shapes met their byte and concurrency assertions. The new-child and Cancel controls passed. The cleanup sharing violation reached the decision, and the fixture could not select Retry on the share without a persistent destination revision. The nested Move produced no verified completion in this run.

The first candidate kept the original protected handle and required it to report the final name. In runs `20261226T125221Z-63108-6ccf2da9f67844238101d81047b09343` and `20261226T125750Z-71196-b999369320f04882b428fd51473ad198`, the name check refused Retry with `0x8007051A`. The candidate used receipt `f97b3e4c623313f40166fb43cc2f82df89ada51687f53b56cca6350f8022802d` and snapshot `9a576671d230c1a204b3381c13bf1d16e93593a5351c32ee5d5a60470268ce7a`. A live read-only probe resolved the final name on a fresh handle and observed a regular file with one link and the expected length.

## Verified x64 Release fix

The test-enabled x64 Release build finished with zero warnings and errors. The test runner verified receipt `a4e73be700e015c7c14cda110c1e18832c31f4bdc6f003aa0475c8e14cc6d1ef` for worktree snapshot `13a9ce8634f7a260fcbb931e9da7cc9f20c734217a7a3d0c740f5b9ebf0b0874`. The receipt file's SHA-256 is `F485D826247259E7E43AA044F09EBA25C08626B3097D15D45620FD1438B360F4`.

The rerun `20261226T131442Z-63416-45d1af5742314e5bb7b0eb763eb42121` passed `FileOps_SelectionShapeSmb` with 3 passes including setup and cleanup, zero failures or skips, and zero disk audit issues. Each of six transfer shapes verified 9 files and 32 MiB at peak concurrency 4 on the registered direct SMB fixture.

- **Parallel Move Retry** used Local NTFS source authority. The injected sharing violation was a known refusal of source removal. The redirector reported the cached stage name on the original handle. The final-name probe matched the held file before the question and again after Retry. Competing write and delete opens received sharing violations. One removal-only answer removed the original, kept all destination bytes, and left no stage. The task created four file writers in total for four files. New-child, Cancel, Keep original and uncertain-outcome controls also passed.
- **Nested Move** moved 13 files and six directories, including a zero-byte file and two empty directories. It delivered 79,872 bytes with matching directory last-write times, enumerated each source directory once, used four concurrent file transfers, removed the source tree, and left no staging artifacts. The discovered work count stayed steady after discovery closed.

The native `fileops/trace.txt` SHA-256 is `FC220AB4772481A013F98002F46D8B0B5476CB7E99ECAC751D52E79C3D1ACC0A`. The `perf/perf_metrics.jsonl` SHA-256 is `0D52B875C9697915249815A89F5D7BBA6CD8F76CE0071B66FEA17A4EFD4DD2FE`.

## Focused regression checks

All four checks used the verified Release receipt and reported zero disk audit issues. The native Local ACL control still reports `0x80070005` for a read-only item with denied attribute writes. The paired desktop result classification remains open.

| Case | Result | Run |
| --- | --- | --- |
| `FileOps_CrossVolumeMoveAclCleanup` | Passed | `20261226T131713Z-53364-6cc7b27f657a4568858362ef18713592` |
| `FileOps_IdentityInterlockWaiting` | Passed | `20261226T131815Z-70296-96241d5520ec4926ae8a43d84d44766b` |
| `Delete_NasFileIdInfoUnsupportedByName` | Passed | `20261226T131929Z-67268-de193f9b79cf4fd2947c8ffc2e73d7c3` |
| `FileOps_SmbRecycleRefusal` | Passed | `20261226T132020Z-71548-c6722925ef7a41afa3ac7af390cf0362` |

Equal-shape SMB timing and open counts, the live disconnect check, the remaining Tier 1 fixtures, Tier 2 provider coverage and Full qualification remain open.

# I71 read-only Permanent Delete with attribute-write denial

Source base `bcd8b0f8da4a47077420247453adc80d6d974882`. All runs used the isolated test-enabled x64 Release build, the marked NTFS sandbox, and the same non-activating case. The fixture verifies that `DELETE | FILE_READ_ATTRIBUTES` succeeds and that requesting `FILE_WRITE_ATTRIBUTES` is denied.

```powershell
pwsh -NoLogo -NoProfile -File ./Tools/Run-AllTests.ps1 -Suite FileOps -CaseFilter FileOps_CrossVolumeMoveAclCleanup -NonInteractive -SkipBuild -Platform x64 -Configuration Release -TestRoot 'D:/RedSalamander.Perf' -AllowAlternateVolumeTestRoot
```

## Baseline and diagnosis

- Run `20261226T160542Z-46960-369c56df73a94b11ba558f43c22f9419` used the unchanged Delete implementation and the new witness. The direct native Delete returned `0x80070005`. The exact task accepted permanent and read-only consent, then returned `0x800703E4` with one indeterminate item. The original retained its file ID, bytes, last-write time and attributes. The case failed the new Access denied assertion with zero disk audit issues. Receipt `e549d17d93843e212bd14651deae7e1f76958cbce43327a28d7f2f5d069206f3` used snapshot `8a9393667d5db52df19ec3844db450040108cbf9ec951d5327d5533728ddf355`. The trace SHA-256 is `E4C86535D7AF9FB18387F16EACE8C87AE58E5254539D30F83A2F970556B42DA8`.
- Run `20261226T161520Z-63804-59cd7b6d829b4d6f8b19f580d1142077` used the first candidate and reproduced the same indeterminate result. Receipt `88cca446ec07e5ee9a24554ac9c0e3c98c28b79cfdf818de1eb6aac8fe9a21df` used snapshot `b330a4452be4df3e1153e1b1566425ddf7c75d1cd31638ab3f3848e0ab5eef4e`. The trace SHA-256 is `525388E9DF9599CB8E3C6A05CF4483545EFC711E8612396387DFC7B4D50DF8D6`. The disk audit had zero issues.
- Probe `20261226T161906Z-67444-dfa367c084b641de9d6abfa93c36f2c9` compared attribute-write opens while holding the Delete handle. `ReOpenFile` returned Win32 error 87 for both ACLs with `FILE_FLAG_OPEN_NO_RECALL`. The no-follow metadata reopen with backup semantics returned error 5 on the restricted file and succeeded on the permitted file. The corrected probe applies those flags to ordinary local files without offline or recall attributes. The saved probe JSON SHA-256 is `B161C8BA51A3DE255ACDA90C9EB22E076BD23CBF1402F2AB9A8C06B83C8382E0`. [Win32 reopen contract](https://learn.microsoft.com/en-us/windows/win32/api/winbase/nf-winbase-reopenfile)

## Corrected x64 Release

Run `20261226T162811Z-73536-cf7466cec12a44bfbc54156888ba5cff` used receipt `089a8bda64ce2ba02fef09f843b98e46c16f1527b6b53af123e6f246d6aaffde` and snapshot `b311c7b1262e7dd2be95f41a08b54fcfd12ed90198c49d5cdf8a21df0bacab16`. The fresh build completed with zero warnings and errors. The receipt file's SHA-256 is `9DBD0FF3AB9D052358979BE7D678A1BAD813280795C1B09B83AFC1346CCE8E61`.

The restricted file produced one **Access denied** question after one permanent and one read-only consent. The fixture selected **Skip item**, yielding `S_FALSE` with zero indeterminate items. The original retained its exact ID, bytes, last-write time and attributes. The authorized control accepted the same two consents and removed the file with `S_OK`. The existing ordinary Delete, cross-volume Move ACL and removal Retry controls passed.

The case, setup and cleanup passed with zero failures, skips or disk audit issues. The runner recorded the focused repository verdict `NOT EVALUATED` and exit code 2. The governed archive retained `fileops/trace.txt` (SHA-256 `ADA9F1509A8DBA4C8291AC80D5BBB20E79FBDB03A453C7A7D95EA4EE17CF6E7E`) and `fileops/results.json` (SHA-256 `E6143C14A06EC2F72CD9ABCBAA3F1BBA57596316C25D8CF98144047FB86281A5`).

The broader paired Explorer comparisons, remaining Tier 1 checks, provider coverage and Full qualification remain open.

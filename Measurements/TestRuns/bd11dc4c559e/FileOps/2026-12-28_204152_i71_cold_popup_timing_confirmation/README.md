# I71 cold popup timing confirmation and focused Tier 1 replay

Both test-enabled x64 Release builds used base `bd11dc4c559e664f024e071e69c81e32501cf30e` in the I71 worktree and the selected `RedSalamander,FileSystem` build with its runtime dependencies. Both finished with zero warnings and errors. The source snapshots bind the observer changes and the final hidden-scrollbar fix.

| Build | Build receipt | Source snapshot | RedSalamander.exe SHA-256 | Local FileSystem.dll SHA-256 |
| --- | --- | --- | --- | --- |
| High-resolution observation only | `2a3b4ab24df246861efaddd729922e8ae377ae66326506e1121e955a34511d5a` | `efa050b61037311f66b466ceecb623a5e1906f4571e8aeb6dc7823f124a00601` | `cc8846f8f86e6800c22858058d31517cf258d499a1117054934e37c8511eebcb` | `82f67dac1bb726eab6581befefb6187bc39080bdbe4ea48526579a844ccd2e57` |
| Final | `5c338c666bef25e7d4bed3e6d3126d3b3b62f8c039a543dcbd83602f321d8399` | `66294ade3382ede3ee2d96fc50755c70f5cd2377e425db5b339a80034973c1be` | `db2f7e7900a3a3a31d1588a003fa2fe0801fe5c84a48c8daa51aad1f194a640c` | `d858db28f7f04dc5521ed91afffcb1ac248d71a33c1c147bc25ca63231867b07` |

## Cold popup timing

The no-activation `FileOps_PopupIdleCadence` probe exercises Local Copy conflicts with 48 cold and 48 warm questions per process. Every sampled generation showed the enabled actions, accepted Skip and preserved both payloads. All 20 processes completed with clean sandbox audits and zero native failures or skips. The first actionable frame is bounded using the worker-ready QPC timestamp and a matching DXGI display record. A later matching frame supplies an upper bound and never establishes the time of an earlier frame.

The previous merged-main replay confirmed the first matching cold frame in 162 of 240 samples. Fourteen confirmed refresh times exceeded 50 ms, including eleven observations of later matching frames. The high-resolution observer increased first-frame confirmations to 204. That replay established a cold miss with general self-test JSONL capture active. Four of its five cold runs exceeded 50 ms and one was inconclusive. [Previous merged-main replay](../../../3a1f22869731/FileOps/2026-12-28_194156_i71_merged_main_cold_popup_cross_export/README.md)

The final popup updates native scrollbar range only while the bar is visible. The final timing probe keeps the general JSONL sink off for ordinary runs and retains its exact QPC and DXGI trace. Five ordinary runs alternated with five runs using explicit `--perf` capture on the same executable. A fixed five-process ordinary confirmation then extended the first ordinary set. The combined result includes every ordinary question from both batches.

| Series | Questions per mode | Cold p95 bounds (ms) | Cold 50 ms target | Warm p95 bounds (ms) | Warm 50 ms target |
| --- | ---: | ---: | --- | ---: | --- |
| Observation only with JSONL | 240 | 53.836–57.312 | exceeded | 43.664–48.062 | met |
| Final ordinary paired batch | 240 | 45.409–50.427 | inconclusive | 39.580–43.569 | met |
| Final diagnostic capture | 240 | 47.920–54.633 | inconclusive | 40.214–44.676 | met |
| Final ordinary confirmation | 240 | 44.049–46.295 | met | 37.780–46.895 | met |
| Final ordinary combined | 480 | 44.989–48.229 | met | 39.094–45.453 | met |

The combined ordinary cold p95 upper bound was **48.229 ms** over 480 questions. Seven of the ten cold processes met 50 ms individually and three were inconclusive. The additional five cold processes all met it individually. The combined ordinary warm upper bound was **45.453 ms**. All display observations were aligned, and 443 cold and 438 warm observations confirmed the first matching frame. The final diagnostic capture's cold result remains inconclusive, with one individual cold miss.

| Series | Run start UTC | Cold p95 bounds (ms) | Result | Warm p95 bounds (ms) | Result |
| --- | --- | ---: | --- | ---: | --- |
| Observation only | 20:41:52 | 53.836–57.312 | exceeded | 42.630 | met |
| Observation only | 20:42:11 | 51.836–61.959 | exceeded | 40.098–54.627 | inconclusive |
| Observation only | 20:42:30 | 56.469 | exceeded | 44.176–50.424 | inconclusive |
| Observation only | 20:42:51 | 59.080 | exceeded | 42.690 | met |
| Observation only | 20:43:10 | 46.701–54.617 | inconclusive | 41.863 | met |
| Ordinary paired | 21:04:14 | 37.442–53.529 | inconclusive | 40.964–53.998 | inconclusive |
| Diagnostic | 21:04:31 | 45.560–55.822 | inconclusive | 35.884–44.162 | met |
| Ordinary paired | 21:04:49 | 48.352–52.938 | inconclusive | 39.572–39.580 | met |
| Diagnostic | 21:05:06 | 46.359–54.633 | inconclusive | 45.484–46.488 | met |
| Ordinary paired | 21:05:24 | 45.409–53.764 | inconclusive | 36.711–43.032 | met |
| Diagnostic | 21:05:44 | 59.205 | exceeded | 40.141–48.004 | met |
| Ordinary paired | 21:06:02 | 41.238 | met | 38.214–41.972 | met |
| Diagnostic | 21:06:17 | 41.160–48.534 | met | 39.134–42.275 | met |
| Ordinary paired | 21:06:34 | 43.353–48.483 | met | 45.453 | met |
| Diagnostic | 21:06:51 | 46.487 | met | 39.383 | met |
| Ordinary confirmation | 21:08:38 | 40.555–42.805 | met | 35.221–40.457 | met |
| Ordinary confirmation | 21:08:53 | 46.097–47.974 | met | 35.701–49.949 | met |
| Ordinary confirmation | 21:09:09 | 40.711–48.135 | met | 32.119–40.280 | met |
| Ordinary confirmation | 21:09:25 | 41.785–46.228 | met | 42.015–46.895 | met |
| Ordinary confirmation | 21:09:44 | 48.034 | met | 44.702–57.087 | inconclusive |

## Focused Tier 1 cases

Sixteen targeted cases passed on the final receipt. An initial cross-volume metadata ACL attempt skipped because the launcher omitted the registered alternate-volume flag. The rerun on the marked C: and D: fixtures reached its case body and passed. Every audit was clean.

- The hosted-tree case verified scroll position and logical focus through a real scrollbar toggle. Popup cadence, consecutive decision mirror and the Local review cases passed. The review confirmed exact-name and case-only Move decisions in both case-sensitive and case-insensitive NTFS directories.
- Local metadata consent verified the 50 download markers, the separate stream class, both cancellation phases and exact native and Bridge EA readback. Controlled hydration confirmed the requested action before opening or reading the file. The cross-volume Move controls verified ACL cleanup and retention of an original when metadata inspection was denied.
- Synthetic Drop used the real pane drop handler. Queue interlock, link Copy and nested archive export to Local and loopback SMB passed. The registered SMB Move controls covered controlled lost replies at the direct rename and both case-only hops. Collected Native SMB Copy delivered 118 independent files before showing the ten conflicts in both input orders.

An isolated Shell Recycle Bin quota fixture and a redirected Recycle fixture are still needed. The wider route and human translation checks remain open, as does the live weak-identity SMB disconnect. The provider tier is pending Tier 1. Full qualification was skipped.

## Source-bound artifacts

The marked D: sandbox retains timing and case evidence under `D:\RedSalamander.Perf\evidence\completed-runs\<run-id>\artifacts`. Each run carries the build receipt, native trace, results and sandbox audit.

| Series | Timing run | Native results SHA-256 | Native trace SHA-256 | Diagnostic JSONL SHA-256 |
| --- | --- | --- | --- | --- |
| Observation only | `20261228T204152Z-65888-a25bc35bd0a6477cb00a51de7b500ab0` | `21c0f7adcdb249528a69c9b8553670f0c4872a930d20231e689ea8449943c16e` | `baa62016f5a8e5fb09c0ba398b5e8e763262e6b83ac430a59b6c59a9db58a72b` | — |
| Observation only | `20261228T204211Z-62716-d9df9d36e4fd47d79214e36f13cb6e7c` | `02996d4b0d1d2c2355a5235e3923cdb72307ef3b0039016451f20fd54c444a9e` | `2cc453b92eda26e47c884c4f3198f078d61ba23b17878931c448eba8efafadc5` | — |
| Observation only | `20261228T204230Z-88212-1e6ff6a6ffd94bea8ace5c8a6e0c8208` | `a2bd0a10fa8ecc5f0a80993aae2a4c8df462b6b124a871ce735081576314bb82` | `49375ad64734304ff0954d83757c1b5ca102f829cb7fe64509f0b07288d95fb6` | — |
| Observation only | `20261228T204251Z-72748-f5a7f2384a3c41acb386ee4759b01450` | `721d0877c670656ef76ddc8c0832ed4c04a17092d8f344ae00ea04e82f28171a` | `d37e08bf39ba5883ac84d9aadb6ddd85778521ad1bc044a04a829c94302db7f1` | — |
| Observation only | `20261228T204310Z-85524-d9ac274911574a30addd04339ea10c6f` | `5808e46b8e082a509ef50266d5926fd535f33404551df151f82052450552f4a2` | `b311583ab4a5f4a839a0bcb2117c07b82ba2c9ba87863e657ad77a190ca4e15d` | — |
| Ordinary paired | `20261228T210414Z-72792-2b12cc41c1ec447dbe26e81af7689874` | `2595214cd4d803936213fd4e9c1afb3eb0b08d3fc642326ec580dc1d8d333c60` | `6bb49e02f050ee1b6fae5d76cba5f671a713f107f565ab53cc24e5926d48f889` | — |
| Diagnostic | `20261228T210431Z-15816-caa565acaf324f81acaa0ba08236053c` | `c28d6c6c9787b591e6df6d9f3325dddb1cea3c77d50fdbc03af9f19dfa5a87f4` | `88de4fd904c4cf6fdb30f70a9f3cfdd28757b7943ef4868517367171ea70a543` | `20800c38ac81e7001cfe88bc5cf9af6a94af1c4391235025043ee443cc2c48e2` |
| Ordinary paired | `20261228T210449Z-27476-1f8ac3bd38f64e9989765192efd5ff09` | `3604dd9e8641b2628016fcaea56f8d12e9a3090e21a84d533baf01bcebb77699` | `cd1297f2c8f025b83917e068e5a4048b3e376f387df3018d30de2e61b8be621b` | — |
| Diagnostic | `20261228T210506Z-75360-ce0a24177f7e4f198eae54f4f3feaf7f` | `0579e9e14a0e9052b4ae559a4940ca3844956ebd523f68dc1bcc456c6046f3ab` | `6e1e4ae5a7b4383cca8963a9fe7cffad1f4ea05375d15087c9f6e097d4bc5cc5` | `00a755f7f99a5e704526916542e9ec4e739f1170f294c74ae1faff6f02dfbeed` |
| Ordinary paired | `20261228T210524Z-25692-1b404281b7e74e19bfdea55c05494aea` | `6ba091ec30c7482e0686559c34ddc58efb42a811aa41348f4f902aac41b66ca6` | `715536eb8631049be42b0af7ec4c990a1801d4c981e49d8f63f72d00e5f9595a` | — |
| Diagnostic | `20261228T210544Z-64348-3ebb154dde7d441ba796347770989cab` | `851e00f0144fd2d99ddff9758d6b313b5018983844537ba558aeced04148583f` | `e41a85c7feb57d1f037b74168c2ce04bce9d4e5fcca48d2412882e3fb27bc4de` | `5c9f103e62351325398677e579b96092b652069d356222bce2ca121bdfba2206` |
| Ordinary paired | `20261228T210602Z-84776-be4fb2e64b32421f8730bfde4cf1ce9c` | `054c38c63330ca646e73e27cd9681693ca418493785e16b8befcf3a6275aefc9` | `82c22e1cf0dcd736339edd39c99de119a497a461e0327641462ead942166b2cb` | — |
| Diagnostic | `20261228T210617Z-6244-589f12a8c73640c9954c3a341496debb` | `4159efb6ceb5c8e954e32d4c61f004c30696197a33571f54b789d55a917dfd6e` | `7a19371780de299ba96f0e97f9a5af9a930208211ac2f8c955c053d07092759f` | `905383cdd69517531159a4cb93620aeb785b560c4fd8438d273a5cf4061e8cb3` |
| Ordinary paired | `20261228T210634Z-81972-ffdea88d2c71476cab4759905b2496bb` | `e0ba11b4599305638a2ed66d762a65d58d7c5418b01b0153a87a87482b6a7e89` | `8a9d92b91a38fb66583c9cb02cf39c964cf28c98cd61b1f2ed52514af199963b` | — |
| Diagnostic | `20261228T210651Z-37472-d2bef26c4cd3453799dfcf98ddd4ee6c` | `3bf8b1762f20708993e112a2ec42b7c97a791f02f9211a37fe4522ff806a1021` | `33ff836878c17b04c592ab5894906edb876d48b5ccc1e5796974d9145ead04fc` | `c79fa6e929168238bde06999c6da015b46aacb92fcb599d5053a8f16c777e6d0` |
| Ordinary confirmation | `20261228T210838Z-77936-4d6db985dd854a2abf65f9b431e7b8f0` | `174b98041a86d8d191d3b8b067993bc950a6309cf99ef0932a4f286dec5caaa3` | `5d7da8c4ee9300b079031353cd81effbea201d86444fdba62fc994522da2a757` | — |
| Ordinary confirmation | `20261228T210853Z-28896-f691214a21104d2a935d53f68c440cb5` | `c311453a9bc5bcfe9c331408557e0ec162663d0a38a5e03d0eeeb8578c152b6e` | `986fa5c8a23392b028a6f6db78203fe74f0a402d9399da6f0a7d3a6452aa3c65` | — |
| Ordinary confirmation | `20261228T210909Z-42264-288b45a9d8c6421fb484589a4795a894` | `62eaa97a1d65e9d4f50efb4151b7991f0fd8f5edf605f86528571310c7bd3f6c` | `96e5bc49aa7ded978eb5abcb8f304e31e27b1b6bb270da321d0ab19d18632cf1` | — |
| Ordinary confirmation | `20261228T210925Z-54892-e6760ded2c224ab3ad042731567e2478` | `362c17ea46cd777977c29fdbab95575edb69d295aa136ab79bc43fe9efe3e127` | `8fda8e7515e3b69a8dee3a8c01318d213605ec3497353df98eddbd7297583096` | — |
| Ordinary confirmation | `20261228T210944Z-69224-3ce4c0346813425b95a20103d8d86ff3` | `32d9bc2f26981bd7093ec6ad00fc6ae4f117fa42fc88140df763bd02cab2dbab` | `27575b7e4f831ece88357dbddc6f9cb0fde5188fe367723d0614f557eeca7e37` | — |

| Tier 1 case | Case result | Run | Native results SHA-256 | Native trace SHA-256 |
| --- | --- | --- | --- | --- |
| `FileOps_PopupStableHostedTree` | passed | `20261228T211052Z-56004-3fcbee40625f4630b4f24c7a6d3d8810` | `b177fbe5435a512e8a5cf3067ecad3c616f7109fb8eb451d72d525765e60dab6` | `35c600605b0b411095613ed5912fbdc2c0c5c29ccb8beda4d1dec79f245397b6` |
| `FileOps_PopupIdleCadence` | passed | `20261228T211057Z-56004-e29d357eeeda4991abaa71d1ea43c4e8` | `4f0dc8e26572af53829bde4c203cfd8af3c6bd22d1518d14a8a4b058fbed0a5f` | `077f8373262b8171d156321440c71399de3c51e78a463da7ab1b8547f60c408d` |
| `FileOps_ReviewRemediationContracts` | passed | `20261228T211138Z-56004-b4fb4351fdc84eb28fdc0e8739d42062` | `87b2737a0e98719821cfd2d302fff6379bc0e1ad1f443ae25e8edaa399066988` | `ca4d28f360419aabd5c34b772e8613f7238077856f39e6f9675e13dd70cdbcc4` |
| `FileOps_DecisionMirrorConsecutivePrompts` | passed | `20261228T211329Z-56004-7e098d0612cf4873a5745c8e38f57ea6` | `aef44e24bee2deaba75616186276297b99b8196262636a0ffc7266af99523fb7` | `5fa72d14186ab39f8bd5ae3410750cec9405aa1c87661c913ca208caa4de2e91` |
| `FileOps_RepeatDecisionContracts` | passed | `20261228T211334Z-56004-1d87feb697a84d3da411bb395c261466` | `8a1b6681d9c41621bdf3a511b201508793e177f783858869a6d9418eaa3b68da` | `93e94c85a0630452b8b8f2d0d84afc45e95e0317f3248596d2c6ead416840e93` |
| `FileOps_NotesMetadata` | passed | `20261228T211342Z-56004-4da7e53cad9748f590d0970d8f03336a` | `f77b85628081a0424be41e892f0a6d31b2673e7095b9d53476b59f6962afcbb6` | `946109f46a49267f680db164bc57e6da25bd3d87454bd5ed9e9449f4dcacee63` |
| `Phase10_MetadataPreservationAndSourceRetention` | passed | `20261228T211348Z-56004-bb9615c11fd64970924199542155e225` | `57e8f464d896ee7523d3e67b3325c68620ae5e2737f96ff0a729ab0d3f2fd351` | `a1a03077fb0747c901c826c8584202fdf5b560299cacf04dee1f98013f378ace` |
| `FileOps_CrossVolumeMoveAclCleanup` | passed | `20261228T211351Z-56004-39680271ef384708aafc0c7570b4911c` | `c9f9d57c95215ebfce5cf570419ebd5a5e7064eaa95c8dbb9faeceeaef25b34a` | `f8ba1da4d5d2e66420beb8040685c62048d33d5063891bd6b738f9306aafa5f9` |
| `FileOps_CrossVolumeMoveMetadataDenied` | skipped (`alternate-volume-test-root-not-authorized`) | `20261228T211355Z-56004-4ac45fb3b8694598aa2551e4961f73ad` | `4c663fb96f22a44f17167aea46c48c59db6c991f10287b3969df0fd946e59647` | `96b7e949209256a4ae17475d4d9cc3ef3a7340b65e6de11650a82eb60119b00c` |
| `FileOps_IdentityInterlockWaiting` | passed | `20261228T211358Z-56004-e420cc3cd16442cfa58a43a581b8fd59` | `f67970aa78ba142d76260c476b1b34d9fbd96125e0be4d109b95f67f53d765f7` | `f6ac01bee0fefef2d5795a7b0d0f2aa48debe9e5c8558207aeed2b16e0f729de` |
| `FileOps_ArchiveNestedCopyLocal` | passed | `20261228T211418Z-56004-c406b1da40294974ae880fa79b7b331d` | `d5fde1507c4647db21b0843da957006d4fb49892ce6e6b4468ec2a125fbcd7a5` | `0b321259a671f4fedd9ce4f2730ca015bc55ff772092aefa8f92584eaa955c9e` |
| `FileOps_ArchiveNestedCopyUnc` | passed | `20261228T211421Z-56004-0d6fbda2899b4509b6c8af3a1eed0db8` | `13867507eaaecd6241306d7f23a4d668b6e9d9bdef6c5089bbe1dd22cc5822fc` | `1dfc6916753b1032ba174ce1fad8ec8c65e6925363ab507c65792fcf721d5fcd` |
| `FileOps_ReparseLiteralCopyKeepsTargets` | passed | `20261228T211425Z-56004-6bc2b19adc694bb98c738cb1788ae4ff` | `3d410422c3e9161294386bd20bcd2968be24ea91a698101ed39ab3e8bd8a2712` | `1ed70b377ddc6b31bdb74ca0b8e0731f6e738fc3089b813b6c6a15af4dcd88f8` |
| `FileOps_SmbMixedMove` | passed | `20261228T211428Z-56004-3f4184b17bd94c1493476d92c8bbed8d` | `dea0e38735ccc557f236b07195418c5628eaecea747289bce90dbfe902f0c4cd` | `de5bb88b84f44d712e84000e3f3a2e08a7cd6325b5cfb338b6d99013c448d4aa` |
| `FileOps_CrossVolumeMoveMetadataDenied` | passed | `20261228T211607Z-66952-0a941d49e0d8439dbca19c71fd3d991f` | `a04e0c33c6eba98d7c908bbd2ff3ef403c513a86615b86146fdeca538f82640e` | `3a55cdb5ab06af343820fba8ebc7040808a21f36b02c1264f44772b105e5840a` |
| `folderView_drop_integrity_guards` | passed | `20261228T211611Z-66952-d6c41f2d255242f3a6456802495d1144` | `e24b1228a18416b9de2c4cad453214e2bb34748478bfc6064ddbb3cd7aed0eb1` | `df9d620ee7c90215bd3f2fc563eebf88e2ad260ad9f77cbcc55eb12a20fc332a` |
| `FileOps_SmbBridgeNestedCopy` | passed | `20261228T211614Z-66952-35b58006de6740f59dc99ba392e3d7eb` | `13462ed11cca6a0c857a2e3cd9085f67a8751508504c15a44186f0772059ac6f` | `820153b4eaf8a57a71911d15d613413cfc1d83c0ec828c49092b8e892d21d1ac` |

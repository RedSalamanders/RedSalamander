# I71 cold popup timing and Tier 1 x64 Release checks

The same-machine timing comparison used the test-enabled x64 Release build of `682948fbe9d569fde590f5e4d922770635e4e889` as its baseline. The candidate builds start from `0e650ae497ecfbb3e499d567715094466730e5d9`, which added evidence and a plan checkpoint to that baseline. Every exact timing probe checks the production Local Copy prompt with 48 warm and 48 cold questions per completed process. Warm starts with a display confirmation on the existing popup. Cold starts without a popup when the Copy is admitted. Every completed sample checked the enabled Skip and Replace controls, accepted Skip for the exact task and generation, and read back both unchanged payloads.

The table gives nearest-rank p95 from the worker-ready timestamp. An aligned DXGI refresh for the first matching submission gives an exact value. An aligned refresh for a later matching submission bounds the earlier display. An unaligned refresh uses the observation time as an upper bound. Missed observations remain unbounded above. The threshold is 50 ms across all 48 samples, including the late and unobserved rows. [DXGI frame statistics](https://learn.microsoft.com/en-us/windows/win32/api/dxgi/nf-dxgi-idxgiswapchain-getframestatistics)

The popup now prepares its first actionable or explicitly requested frame for a single non-activating reveal and uses DxUi's HWND swap chain for its opaque client. Initial layout adds and themes the scrollbar when the cards require it. Same-DPI placement already uses the saved rectangle at creation. A single follow-up paint covers explicit opening and newly ready decisions on an existing popup before the normal telemetry cadence resumes. The scrollbar-theme update avoids repeating the popup's theme initialization on its own notification. [SetWindowTheme notification behavior](https://learn.microsoft.com/en-us/windows/win32/api/uxtheme/nf-uxtheme-setwindowtheme)

## Timing results

| Build | Replay UTC | Warm p95 upper, ms | Cold p95 bounds, ms | Cold target |
| --- | --- | ---: | ---: | --- |
| Merged baseline | 17:10:38 | 38.871 | 56.122–73.182 | exceeded |
| Merged baseline | 17:10:57 | 34.294 | 45.123–58.665 | inconclusive |
| Single reveal | 17:23:59 | 44.159 | 50.433–56.524 | exceeded |
| Coalesced reveal and theme guard | 17:35:22 | 33.396 | 44.735–58.376 | inconclusive |
| Coalesced reveal and theme guard | 17:35:39 | 1022.674 | 51.258–62.127 | exceeded |
| Coalesced reveal and theme guard | 17:35:58 | 38.575 | 45.034–57.488 | inconclusive |
| HWND swap chain | 17:44:18 | 1020.065 | 45.427–48.564 | met |
| HWND swap chain | 17:44:39 | 1031.499 | 41.883–49.836 | met |
| HWND swap chain | 17:45:00 | 1008.612 | 39.182–51.969 | inconclusive |
| Existing-popup follow-up | 17:59:22 | 42.862 | 45.531–51.289 | inconclusive |
| Existing-popup follow-up | 17:59:37 | 46.180 | 53.430–58.605 | exceeded |
| Existing-popup follow-up | 17:59:52 | 45.199 | 49.108–58.722 | inconclusive |
| Deferred scrollbar setup | 18:12:13 | 35.324 | 39.034–40.244 | met |
| Deferred scrollbar setup | 18:12:26 | 44.018 | 37.535–46.391 | met |
| Deferred scrollbar setup | 18:12:40 | 41.066 | 40.811–49.394 | met |
| Deferred scrollbar setup | 18:13:04 | 33.388 | 34.586–40.561 | met |
| Final Release | 18:21:42 | 37.053 | 40.640–44.517 | met |
| Final Release | 18:21:56 | 47.375 | 42.835–48.081 | met |
| Final Release | 18:22:13 | 36.655 | 41.615–46.084 | met |
| Final Release | 18:22:28 | 40.965 | 39.332–51.588 | inconclusive |
| Final Release | 18:22:42 | 44.278 | 46.503–47.584 | met |

The final build completed with zero warnings and errors. Its five completed replays covered 240 cold and 240 warm questions. The pooled p95 bounds were 42.395–47.584 ms cold and 36.222–42.781 ms warm. Four cold processes met 50 ms. The fifth confirmed a later matching frame at the p95 rank and bounded first display between 39.332 and 51.588 ms. All five warm processes met the target. During the earlier attempts, three processes timed out waiting for an already-open popup's first frame before the warm set finished. Those failures and their partial rows remain archived.

## Tier 1 replays

The intermediate build with the existing-popup follow-up passed ten exact no-activation cases. The final build repeated the popup cadence, recovery, decision mirror and collected Native SMB controls. Each reported result below is bound to the build receipt in its archive.

The collected Native SMB case used fresh 128-file merges with ten collisions in both orders. It verified that the 118 independent files reached the target before the question, that matching Skip preserved the ten incumbents, and that Replace, changed-incumbent and Cancel preserved their expected inventories. The registered SMB Mixed Move case used completed UNC renames with controlled lost replies. The live transport disconnect remains open.

## Cross-export Move

The focused desktop pair ran on the intermediate build with the existing-popup follow-up. The D$ source and C$ target on Windows SMB loopback resolved to distinct volume IDs. F6 Move delivered the exact payload, removed its source, preserved the existing destination anchor and left no private stages. The alias control resolved the D$ file through both localhost and 127.0.0.1. The Issues pane reported that the two paths refer to the same item. The original file ID, payload and single-entry inventory were preserved.

The first observer timed out while requiring a visible completion label for a quiet successful Move. The second captured both behaviors and found two older explain reports at the C: sandbox root. With owner approval, those files moved into `C:\RedSalamander.Perf\evidence\2026-12-28-i71-prior-explain-reports`. Their original SHA-256 values were verified after the move. The final pair passed with both sandbox audits clean.

| Artifact | Identity |
| --- | --- |
| Clean desktop run on D: | `20261228T180049Z-82188-e4a825e18e9843dc8e7aa56048483b80` |
| Paired destination run on C: | `20261228T180049Z-82188-76ef0b8b8bd040e1839e2cedbc57e640` |
| Earlier observer timeout on D: | `20261228T174650Z-40712-2790fa329dba4a0ea6129a0992fc0d63` |
| Earlier pass with C: root audit issues | `20261228T174910Z-66952-16f1c260e78f4a689c795855dc59ecc5` |
| Clean `CrossExport-results.json` SHA-256 | `556612abc5c72448ac86469cf0c90413d014c8409f63d334dca320fa9764a177` |
| Clean D: audit SHA-256 | `e63cef111730e3877659fa2a8d4cf70c3689e9b2b8cfa49e6630df838de596c0` |
| Clean C: audit SHA-256 | `a7c0133ef45654ea9dfe220cd577147970ac3dd9df1d7b5d2a7cc27d98a6afc2` |

The in-volume Windows Recycle Bin quota, redirected Recycle fixture, remaining Tier 1 route and focus variants, and human translation reviews stay open. Tier 2 provider checks wait on Tier 1. Full qualification remains open.

## Source-bound artifacts

The raw case results, traces, build receipts and sandbox audits live under the marked `D:\RedSalamander.Perf\evidence\completed-runs\<run-id>\artifacts` directory. The cross-export destination has a separate completed-run record under the marked C: sandbox. The timing archives retain each individual display row and each failure.

| Timing build | Receipt ID | Source snapshot |
| --- | --- | --- |
| Merged baseline | `fc1d92f0b1273cfe6f7814c39ac047e148f5c0e6de9a0ec35ce2cf830bc584ad` | `53f2c455588acb3dcd9a79ef14253b80b110d9774f20a8136403c5ba05273f29` |
| Single reveal | `901e1209d745b5912c06e0fae89fde7b874ec04ac5960efe6dc560fd2f83fbbb` | `858787f0dc7e7f266e0a061b996a869015a00797ea589c4ffc48dacc2d7b0c8e` |
| Coalesced reveal and theme guard | `d3dd985cc2d5f2c9f0b00bb033b7b2f5f62fcc6941c059a7ccdeea733c8e80ad` | `df7f8cd12a71b255d98f4325961ec15442a7868a68e48d3d85c7916030524ae6` |
| HWND swap chain | `4613ef4147410ed552ab8e0913a6e90bb7912e10f503900ef07ba3591c9afb9b` | `538e47438c3b1c19b37d46dfffa7b505b579ef1b24e41fc54bee7e7f6066bccc` |
| Existing-popup follow-up | `250632373ce48bbd75278cf32b7f63c899353ef430b8e92cd2b6576629c39e1a` | `66669812469621357028d166354cebd7c4689449c097ad2e922cbe9c79c125b3` |
| Deferred scrollbar setup | `3acc5f59ec51fa2e56078ac98d84baaaac9d20894bdd83899a264162d54e621f` | `d8214352f29b67edbf69b997755f140ab58f4bdc2f48c3c923ae1615fb666c44` |
| Final Release | `0705877407ac7a127edd68f6371885565bb9a412542eb6412c5600fcc1d83308` | `7e31efcd69dec49026080ef7ee4526d63d4fcf29fd4aae5a5b6956598ec79fad` |

Final executable SHA-256 `f124fe41fcdf409f59a70fced13f6c07dd68eb70c798d453b27bed4722ed20ac`. Final Local filesystem plugin SHA-256 `0c7ade24f0410239258d2c5d6be719db9fbf5f33f0614c9c7a5c59342440dd97`.

| Timing build | Run | Observations or failure | Native results SHA-256 | Trace SHA-256 |
| --- | --- | --- | --- | --- |
| Merged baseline | `20261228T171038Z-88248-eafce0832cca434e953bd19d9aac5582` | 96 decisions | `9bc7163bfbd8471e3cbfb276e34dcf47478063dc51a3a3676e44fb831268643f` | `27905ba59ece9a1a3fe33935a13a5a455ca45d9f2eb56a11a2faeddd8bcbae47` |
| Merged baseline | `20261228T171057Z-88248-ec044cb784cc41f5ac68abac1494c69d` | 96 decisions | `28e4aa755405e89ec774bf5d098261b4a7ecd0357ccff9e8dd4817c0ffe90bf1` | `284fa3141c990ca8125fa09f12e586150a87851b7dac3829c7c929c21cce5e09` |
| Single reveal | `20261228T172359Z-87316-4c64bf13ff7c4120ab0925630ba825e4` | 96 decisions | `ec3c05efede575c39de6818f8b44b148a002ce22b63780c63a7786a9c005d25f` | `446838e992b36c15fecc863e7456017d94ef46dc15977283991965035674423f` |
| Single reveal | `20261228T172417Z-87316-0ab1a50683ff4b2192a189fb9cb9b8d9` | 45 warm decisions before first-frame setup timed out | `89f47de5a076f85335847fa050a0fb8da6966eeb0f74b07d19ec8a0e89ad6ec2` | `3966983eb88bf6ff224f7afa63ea34f527c7cf08b5328f605022ed1c1fddfd12` |
| Single reveal | `20261228T172432Z-87316-35c1966eb5c346b7874fdccc62e9c4ce` | 4 warm decisions before first-frame setup timed out | `b9cbe85e40cbd9e2f2085fc2066a0d76d8a72449ee88f3034d30ca40947774f7` | `c6ad5e0a97d2143124a540b97cc3995a6a77d011f3c920fe185a7735e8d4a890` |
| Coalesced reveal and theme guard | `20261228T173522Z-70336-cb6db9f58e3b438bbee98ea0edab3178` | 96 decisions | `bb1e76f4879212c7949955430436089aefac3dafc16141e3b159f34d1062890f` | `dc9b448255c9661334e3ef38ec3da45a0430bfedcb2dfe0faebc3f5cddf4d0d4` |
| Coalesced reveal and theme guard | `20261228T173539Z-70336-e1287fa55f3b4cd7a277cfe95c022274` | 96 decisions | `a2b69ca5a380c3a249e22d91f38753e7d6c1b392524081ce7eb6325b94ada029` | `c4d121415259ee9b8208959522a356e9f1b8df2ece3c41639583eae3d5abdc28` |
| Coalesced reveal and theme guard | `20261228T173558Z-70336-3c03dd194c9f436da6d37e39ca59e3d3` | 96 decisions | `67f339d000e072b008ed3d10d1a8c055fe5b9dc13244a637f64d63c224a6f721` | `a0dd478ded65934adfc80bcf9eab9e67365de9fe44c1fc95354e9418f5ae72bd` |
| HWND swap chain | `20261228T174418Z-56812-b9fa6d4deabf40fba096f52cd69b79c8` | 96 decisions | `b97195b6245a5bb6227317d22d16bad484c78d4ce30388b0aaef625678bcc406` | `e6d2b7d5919ddd2996d376618a30d72ca6bd53132427d3d9ddb0861f22db76b8` |
| HWND swap chain | `20261228T174439Z-56812-5913f08dcf784751a04118d1d27b1d23` | 96 decisions | `273f380c5224bd2acdd544268cf0ec58fcd632bc9b3946b4b9ce7ab04b89b241` | `c2631fd860c0daacad70b369a5cd1225c16c09dc904c1503817d37fda45d6464` |
| HWND swap chain | `20261228T174500Z-56812-26235e30f03649bd95025f52e2427e89` | 96 decisions | `f08b96620fee85bcdac5d68788d81b8d079eef7db9f61bb4e6972895035aa563` | `f7fd8861a2e27de75cf97d5b847fad01ef73bd1ca70c33016ec8b1124d9ba8de` |
| Existing-popup follow-up | `20261228T175922Z-78936-c9292a9b4f394a72a626fd60b3330d34` | 96 decisions | `c25cc8dbae6896ae8c259e27e7c58fd16b7a8c16c819ef5d06d1b33f7374fc00` | `3c23766c63937834f31a0497ffe72d93b32db93e05cd080efe2681e28ddaf9de` |
| Existing-popup follow-up | `20261228T175937Z-78936-4805650c052b4896bad7d048293009f8` | 96 decisions | `534636312c271feb9dfc5f086712d2144a8d8f308874c0191c7b21b77989c1db` | `f04fa5d67016d985b4fb1129c86839336f3529ff602cc6e3273cb2e030eaa639` |
| Existing-popup follow-up | `20261228T175952Z-78936-40187485ea054fda91a429a4d256abae` | 96 decisions | `11e13e8c4b40830f858623ba52a3e83082aaa6e083287f84726037006c7623f1` | `883310c7bae7f89d3a44fbdd5d0a082b569112c9c26474fe10b79e53af486e2a` |
| Deferred scrollbar setup | `20261228T181213Z-51308-57c7ed16bd9b40568efb0fd51a4e7f42` | 96 decisions | `489755df2fa0534e8813c7f6fcd76bb9c5df1225f653e2754430c2869c872786` | `b555babc3bfcd175f849cb7eb50f6b2e922146d511cecd53413d151588115920` |
| Deferred scrollbar setup | `20261228T181226Z-51308-6b3a07964d2149ab9c5fffd9077e92e0` | 96 decisions | `959d0211f34e8e789f3278feb477f749a8f8e377b95fe5e6bff38a42aec781f2` | `ce2ad9490f4f56cfa8ccb004d3a84dee399fd748b0472a6e9fb0c8f023663d75` |
| Deferred scrollbar setup | `20261228T181240Z-51308-711499ea4f5e446094063bdf6bffd4d6` | 96 decisions | `4802085e51b5ed203674f131bc656bf93b58443cb1ab154f395c527cabc3a27e` | `c855fb31b07f4814b4756db1aceb6915e55241923e17525cb0f72903ac110bcb` |
| Deferred scrollbar setup | `20261228T181253Z-51308-a62e8744f324492e8153ecdf9a71cb3a` | 29 warm decisions before first-frame setup timed out | `978c51d3c0383d331daa6a0ac44558e8db2163359b195df200b75437b79c2634` | `02f8e662f73388b975f2d35ed391bdfc33fe4a1086f1544002ab546f4b984d1d` |
| Deferred scrollbar setup | `20261228T181304Z-51308-be53077792c145fb9f83d22c1ad9583b` | 96 decisions | `01a1e09140cf7864bd0469f04b70cd3e99162f0c5bb0125da342d4f30fb0ced7` | `ad62a0ceb2e252af7f9149f0095bbe887b5fa67117f5c66e65b706c87e3c9ad7` |
| Final Release | `20261228T182142Z-88308-0ab1de689209468b9588106656a22bdb` | 96 decisions | `8a9296bc238a7910584c43febe41bf3eb6dc8b2bd91608b77a7c4385a8e0e1bc` | `2615ff41d7fe50b892617089838f642c14317048c506a07a6e6e4e10197bb8ad` |
| Final Release | `20261228T182156Z-88308-e5d01cd6b3f04a38873529f6b9614f9b` | 96 decisions | `e5deef71316f459a53bc7b294c6dddc789975abf879e3bca20cea35404f143fa` | `c11ff2c4a49cbdd2f2a5cf11bc68a575bb2d2920a9c38e7f02b2452748395841` |
| Final Release | `20261228T182213Z-88308-8661bccbe6d1431d8568097c3d5a29d7` | 96 decisions | `e2410ca791177606746d9a446c9805d4afd3b1c1c0b71739050561dc4708617d` | `b55103fa62faf3bb811fb218001379708756c7ec3397650b5e8889815ffc2b3c` |
| Final Release | `20261228T182228Z-88308-713b881d6c1c4fef8de1904c86d6aa40` | 96 decisions | `faa484b0882e5c2dfb8197fdd506b0fe4ed767681e22869ec1304ef6f152b981` | `31b5fb06b0b8d5cb4a300dc925be54a87a3425be81b00007bfa4a53e6628cfc9` |
| Final Release | `20261228T182242Z-88308-f0c79d8ce45a41c5ae12da63b0c4616e` | 96 decisions | `33f1db19829477e9891cefb927d59c0869ed51553a0456e903a44ac45b991ba3` | `4d353fdd0f2ed849e021ed438b2272c162a8ee3c4425f0a4da731214bc4cd90d` |

| Focused Tier 1 build | Exact case | Run | Native results SHA-256 | Trace SHA-256 |
| --- | --- | --- | --- | --- |
| Existing-popup follow-up | `FileOps_PopupIdleCadence` | `20261228T180204Z-65156-199095c3c98c4484ab0aed306411b962` | `313f005c62386088820627331e43c4f45b05e3e471bd0967a95108a39121331f` | `26f5b70314887fc004bf65bcd278305f4a7b728c5b7179a110fd69592a99344a` |
| Existing-popup follow-up | `FileOps_ReviewRemediationContracts` | `20261228T180244Z-65156-d9ec5848499b4a84bdf61a313ca540bb` | `e2f0cac0784a23ba4c3e5086b36ba053317528f5bed79d0ae74dd8fbd2eb5183` | `5575e091455411efc839dcc36e9709c46b7911795a9579c404f6f3c54b36afa3` |
| Existing-popup follow-up | `FileOps_DecisionMirrorConsecutivePrompts` | `20261228T180434Z-65156-1f7ec8b9840144c68d51cbb65cd1c274` | `e69698957281c53912bf73b6b736b86aa9e40707ff64e8426a145152565824f6` | `3fcca874f263947aada80370dc4881b6c7ae2947cf2cf87f50a993d3d7547322` |
| Existing-popup follow-up | `FileOps_SmbBridgeNestedCopy` | `20261228T180440Z-65156-d3645aafc9c84354ae69f6cb9784eb35` | `b3f24cbf3e7ec81d3995dfce1800824f5cc550f13f031f8a68ceb1107179443b` | `0949832d8ef35c8292d74b03a42497ed142bfe301d74f462215c863c0b298e62` |
| Existing-popup follow-up | `FileOps_CrossVolumeMoveAclCleanup` | `20261228T180455Z-65156-033b35e06c8f4da99ccb53e21b7a962e` | `d632398c62b53776430ada276da7f0f87b46619bb26f230c711d43244bd8a85a` | `f77f47c179fb8a80de73d66d4ed7ab4f69f3ec84c475748549c3cbdaffb7538a` |
| Existing-popup follow-up | `FileOps_IdentityInterlockWaiting` | `20261228T180459Z-65156-a64c9649eccb4c0696ab357031e4802b` | `e31ee1ac75e75da22ee77faf54ee5b2fb95fae3543bb27f7e0c5efede8dee958` | `8ce9cb6e523ee5700100f838bb71dba32b4d7193433c82536dd886bb6c59fbe3` |
| Existing-popup follow-up | `FileOps_RepeatDecisionContracts` | `20261228T180518Z-65156-f452c24c85d24981a5cb5c4fee947efa` | `e277f265fbfbf68120bf66f2a7269408e20330100d90cab944896de3f9068b0f` | `604575c6ff76bd80b99bdd7ffbfd489d8554d6e2a809c25bebe486f34144bc23` |
| Existing-popup follow-up | `FileOps_ArchiveNestedCopyUnc` | `20261228T180525Z-65156-b145169028da473e8f718503c6c4ed8c` | `8e8b4450b41baa06747801015efb21afb03260573d93affe20c91e8d44fc737f` | `ab4c437c35c143a027a650c3bc1b3569b91793d54a8a03a554c287f7bff32dd2` |
| Existing-popup follow-up | `FileOps_NotesMetadata` | `20261228T180529Z-65156-cc6fcb9d410b49dfa78efa7f774486e1` | `38b9234cce8c89540389f51926bd3f3eb77e472ec0c9832875c4ec81243435bb` | `8ad63b629fce9325a405df7b3908475c535714ab3fceebebafbe3e3186ba065c` |
| Existing-popup follow-up | `FileOps_SmbMixedMove` | `20261228T180535Z-65156-3093760263444f029f82462b6cef2852` | `6f7bd640d31b10ea6e47393f0356206168e7fbe95c34705a3c5e43d6d85af9c8` | `18ba7d220430b461322e1ab7b348dbc3b9609d694ebb04576a9c551f57736e78` |
| Final Release | `FileOps_PopupIdleCadence` | `20261228T182256Z-88308-fbb43ce46eb14f19bde4ec0b62a2289f` | `f8be9d00858265ef65ec5674a1262c63b216ded86ecb83510f2a4c7c6a5413c3` | `b27120dab83930da0eadbf5911acd86e4608d35a43940688e6870147055868ae` |
| Final Release | `FileOps_ReviewRemediationContracts` | `20261228T182336Z-88308-7910f61e52fb49f0b86722821f7962e0` | `23780b6516bd00d9778195ce35df12bd46968326edf627a3f8931cf69070727c` | `b1150c399bf2c200372bd3e265c3aa9ed8243b960633b42f7e00b7ccc723c57a` |
| Final Release | `FileOps_DecisionMirrorConsecutivePrompts` | `20261228T182515Z-88308-4050cc9c73474d759618b7d573d59313` | `4c736bce2f17414c3dc95693c215b055e63f8614598b5ce1700b7c5d756ba705` | `23989479d4ad579d461d5d18b7e19bba316c369ae04a6cb9320a97c8d9b8467f` |
| Final Release | `FileOps_SmbBridgeNestedCopy` | `20261228T182523Z-88308-53476128255c4103b0ab080fb37fd69a` | `6bbc84a445f63181051a9a8e2a39d90d18f284d43f74659ba1f759462b461f5b` | `b460c8be36f303b6164e1f521887b8d96ace875c4dbaacd8768037662d98899a` |

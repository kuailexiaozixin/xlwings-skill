# xlwings 技能上游同步日志

> 2026-09-14 初始化登记：上游跟踪扩展到 17 路（xlwings 核心源码包 + examples/ 与 MCP-Server/ 下全部开源仓库），见 manifest.json。

| 日期 | 来源 | 方式 | 新 commit | 规模 |
|---|---|---|---|---|
| 2026-09-14 | `xlwings` | tarball | `509a336` | 402 个文件 |
| 2026-09-14 | `xlwings-server` | tarball | `76f5f1a` | 396 个文件 |
| 2026-09-15 | `xlwings` | tarball | `46301d0`（0.37.3） | 416 个文件 |
| 2026-09-15 | `xlwings-server` | tarball（main） | `5f3fccb` | 399 个文件 |
| 2026-09-15 | 目录迁移 | — | — | `examples/xlwings-server-main`→`xlwings-server/`、`examples/xlwings-lite`→`xlwings-lite/`（技能根目录） |
| 2026-09-17 | `xlwings-server` | tarball | `9a7807b` | 399 个文件 |
| 2026-09-22 | `xlwings` | tarball | `bbde5a7` | 416 个文件 |
| 2026-09-22 | `xlwings-server` | tarball | `00061e0` | 402 个文件 |
| 2026-09-23 | `xlwings` | tarball | `3dc83bb` | 424 个文件 |
| 2026-09-23 | `xlwings-server` | tarball | `8cbe5e1` | 403 个文件 |
| 2026-09-24 | `xlwings` | zip（ghfast 代理） | `f3862038` | 428 个文件 |
| 2026-09-24 | `xlwings-server` | zip（ghfast 代理） | `3b4450ba` | 405 个文件 |

> 2026-09-23 说明：`xlwings-0.37.4/` 改名为 `xlwings/`，`xlwings-server/` 名称不变，两路的 `local_dir` 从此不含版本号，上游出新版不再需要改自研文档里的路径。`xlwings` 一路的 ref 由 `0.37.4` 改为 `main`（当时最新正式版仍是 0.37.4，main 领先其 46 个提交，新增 Sheets.move、条件格式、数据验证、AutoFilter 等 API）。随本次替换刷新的事实：`pro/_xlremote.py` 4173→4814 行、`pro/_xlcalamine.py` 536→561 行、`pro/udfs_officejs.py` 1255→1254 行、`src/lib.rs` 9.4KB→9.6KB、main.py 的 BookAsync 锚点 L1389-1405→L1424-1441；上游删除了 `docs/api/index.md`，SKILL.md 第 120 行改指 `xlwings/docs/api/`（40 篇按类分页）。`cli.py` 的 13 处行号锚点全部未动。

> 2026-09-24 说明：本次两路均经 ghfast.top 代理下载 main 分支 zip（直连 GitHub 不可达），故方式记 `zip（ghfast 代理）`，commit 由 `git ls-remote` 经同一代理取得。`xlwings` 一路上游新增 Chart 轴/序列 API：`docs/api/` 新增 `chart_axis.md`、`chart_series.md`、`chart_series_collection.md` 三篇（40→43 篇，SKILL.md 第 120 行已同步改为 43 篇），`pro/_xlremote.py` 4814→5266 行（references/13 第 100 行、references/14 第 141 行已同步）；`xlwings-server` 一路上游新增 `range-colors.js` 自定义脚本与对应集成测试。`pro/_xlcalamine.py`（561 行）、`pro/udfs_officejs.py`（1254 行）、`_xlofficejs.py`（160 行）、`udfs.py`（838 行）、`com_server.py`（385 行）行数未变，`main.py` BookAsync 锚点 L1424-1441 仍有效，`cli.py` 行号锚点未动。
| 2026-09-27 | `xlwings` | codeload | `32c6453` | 447 个文件 |
| 2026-09-27 | `xlwings-server` | codeload | `4fcadb9` | 422 个文件 |
| 2026-10-05 | `xlwings` | codeload | `d5abd28` | 448 个文件 |
| 2026-10-05 | `xlwings-server` | codeload | `70c72bf` | 425 个文件 |

> 2026-10-05 说明：xlwings 上游 6 个提交（pivot 远程范围读取、远程透视表、mac/win 新增 comments API）：`docs/api/` 新增 `comment.md`、`comments.md`、`comment_reply.md`、`notes.md`、`table_column.md`、`table_columns.md`、`table_row.md`、`table_rows.md` 八篇（43→51 篇，SKILL.md 第 153 行枚举已同步）；`pro/_xlremote.py` 5856→5885 行（references/13 第 100 行、references/14 第 141 行已同步）；`main.py` BookAsync 锚点 L1449 未动；`pro/_xlcalamine.py`（561 行）、`pro/_xlofficejs.py`（160 行）、`pro/udfs_officejs.py`（1259 行）、`com_server.py`（385 行）行数未变。xlwings-server 上游 6 个提交（pivot 自定义脚本 pivot-identity/pivot-range-read/pivot-action-callbacks、htmx/socket.io/alpinejs vendor 升级），无自研锚点引用受影响。

## 2026-10-05 全量审计与内容补齐

> 审计方法：脚本化提取自研文档（SKILL.md + 16 篇 references）全部可验证锚点（行数声明 13 处、路径 884 处、行号锚点 4 处）与上游快照逐一比对；覆盖性扫描 xlwings/docs 全部 131 篇 md（43+8 api 篇除外）、pro/ 模块、main.py 全部类、xlwings-lite 31 篇、xlwings-server docs 61 篇。
| 2026-11-06 | `xlwings-lite` | web（+3 页 wingman/settings/beta，+5 图 wingman_*） | `1.0.0.105` | 34 页 / 39 图 |

> 2026-11-06 上游机制扩展：xlwings-lite 纳入上游跟踪。manifest 新增 `xlwings-lite` web 源（`type:"web"`，llms_url/index_url/base_url/pinned_version/pinned_full_sha/pinned_pages）；`scripts/sync_upstream.py` 增加 web 分支（urllib 抓取 llms-full.txt → `scripts/web_mirror.py` 分页/排版归一/合并缺失图片 → 原子替换、保留自研 README/_images），`track_upstream.py` 线① web 源改用「顶层 changelog 版本 + 页面集合」判据，`upstream-facts.json` 增 `lite-page-count` 锚点与 `xlwings-lite` 快照版本。下次执行 `sync_upstream.py`/`track_upstream.py` 将自动同时更新 xlwings-lite。
>
> 修复清单：
> - SKILL.md L156/L166 + references/11 第三节：批注表述重写——桌面/remote 高层 `add_comment`、`book.comments`/`sheet.comments`、`CommentReply`（桌面 COM 不支持回复）；`.note` 仍限旧式备注（创建须 COM）
> - references/13：remote 引擎补透视表范围读取能力（report/data_body）；测试规模 40→52 个/380KB→540KB/5→4 子目录
> - references/14：新增 5.2b 节（pivot-identity/pivot-range-read/pivot-action-callbacks 三脚本与 wire 协议）；test_router_xlwings.py 586→650 行
> - references/12：hyunjae 模块表修正为快照实况（src/xlwings_mcp 7 文件；xlwings_impl 子包未随 OSS 发布，旧"20 个模块"描述失实）
> - references/10：reinject 脚本路径 `dist_release/`→`scripts/tools/`
> - SKILL.md 841：补 `xlwings/docs/opensource_licenses.md` 引用
>
> 验证：修复后复跑审计，上游锚点真阳性 0；修改前备份在 `D:\WPS灵犀过程文件\20261005-09-47-21-498\backup2\`。

> 2026-10-05 复审（批注条目二轮核验）：逐行核对 `_xlwindows.py`/`_xlmac.py`/`pro/_xlremote.py` 后修正首轮两处错误表述——① 旧式备注创建**不再必须 COM**：上游同步新增 `Range.add_note(text)` 高层方法与 `Notes` 集合（COM `AddComment` 仅为 Windows 底层实现）；② 线程回复 `replies`/`add_reply` **Windows 桌面可用**（COM `CommentThreaded.Replies`/`AddReply`），真正不可用的是 macOS（AppleScript 不支持线程批注整体）与桌面端的 `resolved` 状态（COM 不暴露）；remote 引擎同步读均不支持、异步 `get_*` 仅 Lite（emscripten）。SKILL.md L156/L166 与 references/11 第三节已按三引擎差异表重写，20 项源码断言全部通过。

> 2026-10-05 三审（存疑数量声明全量复核，KB 口径统一为 round(bytes/1024)）：
> - references/13 五处 KB 修正：constants 146→143、_xlwindows 89→137、_xlmac 102→152、mac_dict 258→255、test_range 32→39；test_object_handles 22KB 经独立复测（22549B）**正确未改**（二轮清单中"22→24"系误报）
> - references/14 四处"tests/ 41 项"→ 实况 59 个文件（Python 测试 21 + JS 测试 28 + 配置/数据 10；L36 表格两处、L530、L532 标题）；"41"在新旧快照任何口径下均不成立
> - SKILL.md L191 案例数 11→12（references/11 附录表格实 12 行）；L350 预检函数 6→4（references/02 预检脚本实际调用 4 个库函数：Get-OfficeAutomationHostInfo/Get-ExcelVersion/Test-AccessVBOMEnabledForVersions/Test-WpsProjectTrustEnabled）
> - references/00-index L111 审计注释"13 篇"→"17 篇"（references/ 共 17 篇 md 且已验证每篇至少被 SKILL.md 引用一次）
> - references/16 L232 `custom_functions_code.js`→`custom-functions-code.js`（上游真实模板文件名，xlwings_server/static/js/custom-functions/，由 routers/xlwings.py:72 custom_functions_code 路由读取）
> - 核实后未改：references/12 server.py 35KB（35772B，"36"系 du 块分配口径）；SKILL.md L37"后 15 个跟踪默认分支"（manifest 17 路 = xlwings + xlwings-server + 15）；SKILL.md 门禁"12 个"口径（A–L 12 门禁编号，C/D 共用 verify_addin_registered.ps1——曾误改 10 后回滚）；docs/troubleshooting-python.md 系技能本地 docs/；xlwings.bas 为上游 build_excel_files.py 运行时生成物（L26/L164 转述属实）；baseline/inventory.json 为导入工具用户项目运行时产物
> - 审计工具升级 audit_anchors.py v4（技能本地解析层：references 互引/scripts/gates/release_tool/tools/docs/baseline/VBA-Docs + 微软文档与示意名白名单）；终态复跑：行数声明 13 处、路径 765 处、行号锚点 4 处，**问题 0 处**；check_kb.py 17/17 OK
> - 备份：backup2/ 新增 round5-preKB（refs12/13/14）、round5-preCounts（SKILL.md、00-index.md）、16 号 round5-pre/post
| 2026-10-15 | `xlwings` | codeload | `882fb15` | 452 个文件 |
| 2026-10-15 | `xlwings-server` | codeload | `617541b` | 429 个文件 |

> 2026-10-15 说明：两路均经 codeload 直连（本机直连 GitHub 已恢复，代理 7897 不再需要）。xlwings 10 天窗口内 `pro/_xlremote.py` 5885→5986 行（+101）、`pro/udfs_officejs.py` 1259→1373 行（+114）、`main.py` 320KB→337KB（BookAsync 锚点 L1449→L1465、`custom_functions_call` L524→L605，references/13:100/158/251/287、14:141、15:161/333/476/753、16:3/66 已同步）；`pro/_xlcalamine.py`（561）、`pro/_xlofficejs.py`（160）、`com_server.py`（385）、`udfs.py`（838）行数未变，`docs/api/` 仍 51 篇。xlwings-server `tests/test_router_xlwings.py`（650 行）与 `static/js/custom-scripts/` 21 个脚本清单未变。track_upstream.py 复跑线② 13 条全部 OK。第三方 `Excel_MCP_Server`（vohoailinh90）检测到漂移 `c03ef06→e06b66e`，不在本次两路同步范围，未动。
| 2026-10-20 | `xlwings` | ghfast | `f73213c` | 454 个文件 |
| 2026-10-20 | `xlwings-server` | codeload | `26be458` | 424 个文件 |

> 2026-10-20 锚点复核（线②）：上游 f73213c / 26be458 重拉后 3 条 STALE 已修——xlremote-lines 5986→6117（references/13:100、14:141）；main-size 337KB→341KB（references/13:287）；bookasync-anchor L1465→L1470（references/15:161/476/753）。台账 upstream-facts.json 同步：updated 2026-10-20、snapshot f73213c/26be458、三条 value 修正。线②复跑 14 条全绿，线③ __version__=="0.0.0" 符合预期（zip 快照特征）。第三方 Excel_MCP_Server 漂移 ee31ecd 不在本次两路范围，未动。
| 2026-10-24 | `xlwings` | requests/codeload | `5b38a61` | 454 个文件 |
| 2026-10-24 | `xlwings-server` | requests/codeload | `627d244` | 425 个文件 |

> 2026-10-24 说明：本会话沙箱内 `curl.exe`/`git` 经系统 schannel 建立 TLS 时被拒（`SEC_E_NO_CREDENTIALS`，直连与 Clash 代理 7897 均失败），`sync_upstream.py` 的 `latest_sha`（gh/git ls-remote）与 `curl` 下载两环均不可用。改用 Python requests（certifi CA + 显式 `127.0.0.1:7897` 代理）下载 codeload tar.gz、经 `commits/main.atom` 取 head（绕开 GitHub API 匿名限流 403），并复用 `sync_upstream.replace_dir`/`count_files` 的原子替换 + 文件数校验 + 回滚逻辑，只替换两路 local_dir，不触碰 SKILL.md/references；manifest 已写回。
>
> 锚点复核（线②③）：线③ `__version__=="0.0.0"` 符合预期。线② 14 条锚点中 1 条 STALE——`xlwings/pro/_xlremote.py` 6117→6137 行（区间内 Lite 透视表/Range.move/get_expanded_range/autofit 等提交），已修 references/13:100、references/14:141 及台账 `xlremote-lines`。其余（`_xlcalamine.py`561、`_xlofficejs.py`160、`udfs_officejs.py`1373、`udfs.py`838、`com_server.py`385、main.py 341KB、docs/api 51 篇、BookAsync L1470、cfc L605、server cli 64KB）均未变；台账 snapshot 更新为 5b38a61/627d244、updated 2026-10-24。复跑线②③全绿。
>
> 存量缺陷登记（非本次引入，旧快照 26be458 即已悬空，raw 接口对 26be458 返回 404 核实，待用户决定是否清理）：references/14 仍引用上游已移除的 `docs/repo_setup.md`（L31/158/732，上游并入 quickstart.md）、`docs/upgrade.md`（L63/674/740，现仅存 migration.md）、`docs/dependencies.md`（L740，快照 docs 无此页），及 `python run.py deps compile`（L690，run.py 现存子命令仅 init/wasm）。这些均不在 `upstream-facts.json` 台账覆盖范围（线②只核行数/KB/行号/文件数/存在性，不核正文 docs 链接），故 track_upstream 未报。

> 2026-10-24 内容改写（更新内容·新增内容·移除过时内容）：承接同日快照同步，对自研文档做语义层审计改写（区别于仅数值锚点）。
>
> A. 移除/改指过时内容——根因：xlwings-server 自 v1.0 起改为标准 Python 包分发，废除"仓库即项目"工作流（`docs/migration.md` 实证：*"instead of requiring you to work directly in the xlwings-server Git repository"*）；本次区间 commit #445/#446 进一步删 `docs/repo_setup.md`、`docs/upgrade.md` 与 `run.py deps` 子命令（raw 对旧快照 26be458 即 404，属历史存量，台账线②不核正文链接故未报）。逐项去向：① `repo_setup.md`（ref14 L31/158/732）→ 拆入 `quickstart.md`「5. Set up Version Control」+ `local_development.md`，已改指；② `upgrade.md`（L63/674/740，含补漏的 L37 阶段表）→ 去向 `migration.md`，已删引用；③ `dependencies.md`（L740）→ 快照 docs 无此页（pre-1.0 遗留），已删；④ `python run.py deps compile`（L690）→ 现 run.py 子命令仅 init/wasm，升级改 `uv sync`，2.1 与 8.7 两节按包形态重写（去 fork/merge/merge.ours 等仓库形态流程）。全局复核：references 全部 docs/*.md 悬空引用 0。
>
> B. 新增内容——本次上游新 API，三引擎支持经源码实证（main.py 定义 + 五引擎实现 grep）：`Range.move(dest)`(0.37.7,main.py L3512) 与 `Sheet.move(before/after)`(L1846) 为**同步**，桌面 COM(Win/mac)+Lite remote 支持、Office.js/Calamine 不支持 → 补入 ref13 对象模型 L287 + 区域操作节新 bullet；`Range.get_expanded_range()`(L3341) 与 `Chart.get_title()`/`ChartAxis.get_title()`(0.37.8,L6596/7048) 为**异步仅 Lite**（与既有透视表/PivotTable.get_range 同类，docstring "Requires xlwings Lite"）→ 补入 ref15 §base_classes get_\* 族列举 + ref13 L100 remote 能力语义延续。上游 docs/api 未为此新增专页（仍 51 篇，api-doc-count 锚点不变）。
>
> C. 台账 upstream-facts.json——新增 3 条 symbol_line 锚点（range-move-line L3512 / get-expanded-range-line L3341 / chart-get-title-line L6596），纳入线②跟踪，锚点总数 14→17。版本基准 ref14 L63 修正：tag 1.14.0 → 跟踪 main、对应 changelog 1.20.0。
>
> 验证：线② 17 条全 OK、线③ PASS；悬空引用 0。改写前二次备份 `D:\WPS灵犀过程文件\20261024-08-46-44-248\backup2-content\`（含 6137 修正态）。
| 2026-11-06 | `xlwings-server` | codeload | `00f3388` | 425 个文件 |
| 2026-11-06 | `Excel_MCP_Server` | codeload | `ee31ecd` | 13 个文件 |

> 2026-11-06 锚点复核（线②）：快照 00f3388 重拉后修 2 条过时版本表述——references/14 L63 版本基准 1.20.0（2026-10-23）→1.20.1（2026-11-04，区间仅 1 个 bug fix：Excel 表当前行简写 `[@Column]` 公式）；L693 版本事实"基准 1.14.0 / manifest 锁定 tag 1.14.0"→"基准 1.20.1 / manifest 锁定 main"（1.14.0 为 2026-10-24 内容改写时的漏改存量）。台账 upstream-facts.json snapshot 更新 627d244→00f3388、updated 2026-11-06。线②③复跑全绿；templates/、scripts/ 无需变更；垃圾扫描无 .old/.bak 残留。备份：技能内 .backup_20261106/。
> 2026-11-06 实质内容审计（文件级 diff：旧 627d244 tarball vs 新 00f3388 快照，仅 3 文件差异、无增删文件）：
> - 上游实质变更 = 1.20.1 行为增强：`range-action-callbacks.js` 新增 `bracketCurrentRowReferences()`（`setFormula` 写入前把 Excel 表当前行简写 `[@Column]` 归一为 `[@[Column]]`，Office.js 拒绝该简写），配套 `tests/js/range-action-callbacks.test.js` 与 changelog 条目。17 条台账锚点均未命中。
> - 自研修复（已备份 .backup_20261106/）：① 14 号 5.2b 补入 range-action-callbacks.js 行（原只枚举 pivot 三脚本），节标题改"range/pivot 自定义脚本（现 22 个 .js）"；② 既有数字偏差纠偏（非本次更新引入，旧快照实测值相同）：docs 61→58 篇（14 L3/L17/L727、13 L243、00-index L23、SKILL L224/L846）；tests 59→63 个文件（7.1 拆分按实测 23 py + 32 js + 8 配置/数据，14 L36）；③ 版本基准 L63/L693 已于同日修正 1.20.1/main。
> - 全库残留「61 篇 / 59 个文件」清零复检 0 处；track_upstream 三线复跑全绿。审计物证保留于 `D:\WPS灵犀过程文件\20261106-10-02-58-090\`（xlwings-server-old-627d244.tar.gz + 展开目录）。
| 2026-11-08 | `xlwings` | archive | `e6a4185` | 454 个文件 |
| 2026-11-08 | `xlwings-server` | incremental（1 处变更） | `6a00cc4` | 425 个文件 |
| 2026-11-08 | `xlwings-lite` | web(新图 0) | `1.0.0.105` | 34 页 / 74 文件 |
| 2026-11-08 | `mcp-server-xlwings` | codeload | `3869179` | 48 个文件 |
| 2026-11-08 | `xlwings-mcp-server` | codeload | `ff6b32c` | 30 个文件 |
| 2026-11-08 | `excel-mcp` | codeload | `0dfe444` | 46 个文件 |
| 2026-11-08 | `taxi-duckdb` | codeload | `a52af5b` | 2 个文件 |
| 2026-11-08 | `excel-mcp` | codeload | `9b9fe7f` | 9 个文件 |
| 2026-11-08 | `excel-mcp` | 修复错配（全量重建） | `9b9fe7f` | 9 个文件（Python/xlwings/VBA） |
> 2026-11-08 错配修复：manifest 里 `excel-mcp` 一路的 `repo` 曾误填为 `ishayoyo/excel-mcp`（TypeScript），
> 与 local_dir 目录名 `prabodh-hydexcel-mcp-main` 及 references/12 的 `prabodh-hyd` 指向不一致；`--force` 全量同步时
> 会按错误的 repo 拉 TS 版、覆盖掉本地真正的 prabodh-hyd Python/xlwings 版。已把 manifest `repo` 改回
> `prabodh-hyd/excel-mcp`、`pinned_sha`→`9b9fe7f`，重拉恢复 9 文件 Python 版（server.py `import xlwings`）；
> 同步更正 references/12 中 2 处仓库引用 `prabodh-hydexcel`→`prabodh-hyd`（物理目录名保留）。三线复核全绿。
| 2026-11-08 | `taxi-duckdb` | codeload | `a52af5b` | 17 个文件 |
| 2026-11-08 | `taxi-duckdb` | keep 保留机制 + extract_webextension.py | `a52af5b` | 上游 2 + 本地 keep 15 |
> 2026-11-08 提取与保留机制：`examples/taxi-duckdb-main/taxi-duckdb-main/` 新增 `extract_webextension.py`，
> 把 taxi_local.xlsx 内嵌的 xlwings Web 加载项解包并解码为明文（`extracted/full/`，`main.py` 98 行 explore/report
> 两个 @script + requirements.txt）。manifest 该源加 `keep=[extract_webextension.py, extracted]`；`sync_upstream.py` 新增
> keep 白名单——全量 replace_dir 从 .old 拷回 keep 项不删、增量护栏按「核心文件数(=总数-keep)」比基线、每次同步
> 成功后自动运行 extract_webextension.py 刷新 extracted/。由此 SKILL/references 原「已提取至 extracted/」的声明
> 首次成为事实（此前该目录与脚本缺失，疑被早先全量同步清掉）。三线复核全绿。备份 .backup_20261108/。
> 2026-11-09 机制升级：新增 `sync_upstream.py --ensure` 前置检测——按「本地快照是否缺失/不完整」判断
> （git 源以 pinned 的 trees 文件数为基线、web 源以 .md 页为据；keep 白名单项不计入核心文件数）：
> 缺失/不完整者自动全量重建、落后者增量追新、完整且最新者跳过。使用本 SKILL 前先跑一次
> `python scripts/sync_upstream.py --ensure` 确保上游已同步到本地（位置即技能目录、与既有文件结构一致）。实测本地
> 均已就绪（18 源 unchanged），灵敏度验证：缺失目录→需重建、完整源→不动，三线复核 PASS。SKILL.md §1 已注明。
| 2026-11-09 | `taxi-duckdb` | codeload | `a52af5b` | 17 个文件 |

## 2026-11-19 新增上游 xlwings-sqlookup

- **新增第 19 路 git 源**：`xlwings/xlwings-sqlookup`（本地 `xlwings-sqlookup/`，跟 main，pinned_sha `b7935504dbf4`）。xlwings Lite 官方插件，提供 `SQLOOKUP` 自定义函数（SQLite 内存引擎在单元格内对范围/表格跑 SQL）。
- 本地快照经 GitHub trees API 比对与上游 HEAD 完全一致（**14 个 blob 文件**，无缺失无多余），manifest 直接锁定当前 HEAD `b793550`。
- `sync_upstream.py --check` 复核：19 源全部识别，`xlwings-sqlookup: 已是最新`。
- **SKILL.md** §1：源总量 18→19 路（18 git + 1 web），根目录源清单插入 `xlwings-sqlookup` 条目，§5 场景 B 的 Lite 行补插件指针。
- **references/15-xlwings-lite-guidance.md**：3.5 数据库节新增「官方 Lite 插件 `xlwings-sqlookup`（`=SQLOOKUP`）」完整小节（启用方式 / 语法 / 日期列语义与 BETWEEN 陷阱 / 与 SQLookup 加载项互斥 / 源码验证 / 开发含义），“内容来源”加第 ④ 项，“可配套阅读”加源码条目。
- **references/00-index.md**：权威源由四源改五源并新增 `xlwings-sqlookup/` 行；15 号文档描述补插件覆盖；引用方清单补 xlwings-sqlookup。
- **references/upstream-facts.json**：新增 3 条上游事实锚点（functions.py 59 行 / pyproject.toml L26 entry point / README.md 99 行），`snapshot` 补 `xlwings-sqlookup: b793550`，`updated` → 2026-11-19。
- **examples/ReadMe.md**：案例总览新增 `xlwings-sqlookup（已迁至技能根目录）` 一行。
- `python scripts/track_upstream.py` 三线复核：线① 19 源（sqlookup OK）、线② 21 条锚点全 OK、线③ 版本一致 → **PASS**。
- 顺带发现未拉取：xlwings 主仓库（`e6a4185` → `de3c81b`）、xlwings-lite（`1.0.0.105` → `1.0.0.112`，页面 34→35）有更新，待用户指示。
- **发布**：仓库 `kuailexiaozixin/xlwings` 已重命名为 `kuailexiaozixin/xlwings-skill`；本次改动同步至发布克隆（`skills/xlwings/`，sqlookup 按惯例以占位 README 分发）并 `gh skill publish` 发 **v1.0.17**（https://github.com/kuailexiaozixin/xlwings-skill/releases/tag/v1.0.17）。安装：`gh skill install kuailexiaozixin/xlwings-skill`。
| 2026-11-20 | `xlwings` | codeload | `97677d9` | 457 个文件 |
| 2026-11-20 | `xlwings-lite` | web(新图 2) | `1.0.0.112` | 35 页 / 77 文件 |
- 2026-11-20 发布：本次改动经发布 worktree（skills/xlwings/ 虚拟结构，上游大目录占位）提交 1420be6 并推 main；`gh skill publish --tag v1.0.18` 发布成功（tree 指纹 f383214 三处核对一致）。安装：`gh skill install kuailexiaozixin/xlwings-skill`。
| 2026-11-25 | `xlwings-server` | codeload | `4f6511b` | 429 个文件 |

> 2026-11-25 `xlwings-server` 同步审计（force 全量 codeload，`6a00cc4`→`4f6511b`，425→429 文件）：上游 `docs/changelog.md` 新增 **1.20.2（2026-11-20）**——① 向新建空 Excel 表追加行不再报 `Table row index is out of range`；② Pyodide ≥0.28 下脚本参数 `null` 在 WASM 版收为 `None`（原 `JsNull`）。`tests/` 63→64（新增 `test_wasm_script_args.py`，py 23→24，js 32、配置/数据 8 不变）；`static/js/custom-scripts/` 仍 22 个 `.js`；`cli.py` 尺寸锚点未变。自研同步：references/14 L63/L694 版本基准 1.20.1（2026-11-04）→1.20.2（2026-11-20）、快照 commit 00f3388→4f6511b，L36/L532 tests 63→64（Python 23→24）；upstream-facts.json snapshot xlwings-server 00f3388→4f6511b。L409 “1.20.1 起内置 bracketCurrentRowReferences”为功能引入版本，正确保留。三线复核：线② server 锚点（server-cli-size 等）全 OK、线③ PASS。备份见工作区 backup_xlwings_server_sync/。
| 2026-11-25 | `xlwings` | incremental（6 处变更） | `a8b6301` | 457 个文件 |
| 2026-11-25 | `xlwings-lite` | web(新图 1) | `1.0.0.113` | 36 页 / 79 文件 |
| 2026-11-25 | `mcp-server-xlwings` | incremental（3 处变更） | `52b9765` | 48 个文件 |

> 2026-11-25 其余源同步审计（默认增量同步）：**xlwings** 主仓 `97677d9`→`a8b6301`（incremental，457 文件）；**xlwings-lite**（web）`1.0.0.112`→`1.0.0.113`（36 页/79 文件，新增 custom-app 页 + 1 图）；**mcp-server-xlwings** `3869179`→`52b9765`（incremental，48 文件）。其余 15 源 unchanged。`track_upstream.py` 检出 4 条 STALE 已修：`xlremote-lines` 6148→6170（ref13:100、ref14:141）、`main-size` 341→342KB（ref13:287）、`chart-get-title-line` L6596→L6606（仅台账，15 号正文未写死行号）、`lite-page-count` 36→37（含自写 README 口径；官方内容页 35→36）。文档正文同步：SKILL.md:245 / ref00-index:105 / ref15:15,766 的 lite 篇数 35→36、版本 112→113；ref15 §5.1 新增 Custom App bullet；ref15:766 插图 41→42；xlwings-lite/README.md 头部 36 页+42 图、历史补 1.0.0.113 行、索引表新增 custom-app 行；upstream-facts.json snapshot xlwings 5b38a61→a8b6301、xlwings-lite 1.0.0.105→1.0.0.113，updated 2026-11-25。mcp-server-xlwings 无文档写死引用，仅 manifest 更新。三线复跑：线① 19 源 OK、线② 21 锚点全一致、线③ PASS。备份见工作区 backup_other_sync_20261125/。

> 2026-11-25 文档维护（剥离上游易变计数）：按用户规则，自研文档不再写上游的行数/KB/字数/篇数/页数/张数/文件数/行号 Lxxxx（无价值、每轮同步都漂移）。共剥离 82 处（references/13、14、15、16、00-index、05、11、12 + SKILL.md），源码指位一律改为「文件名 + 符号名」。`upstream-facts.json` 删 20 条 lines/sizekb/filecount/symbol_line 锚点，仅留 1 条 `bookasync-doc-exists`（稳定存在性）。SKILL.md §0 台账描述改写为写作纪律、线②措辞同步。保留项：技能自身结构计数（references 16 篇/17 份、阶段/章节数）、版本号、端口、代码示例中的语义数字。`track_upstream.py` 复跑：线② 仅 1 锚点、全一致，结论 PASS。
| 2026-11-26 | `xlwings-sqlookup` | codeload | `cf20fd2` | 18 个文件 |

> 2026-11-26 `xlwings-sqlookup` 同步审计（force 全量 codeload，`b793550`→`cf20fd2`）：上游新增 **Lite App Mode 自定义页**——`src/xlwings_sqlookup/` 新增 `index.html`/`style.css`/`app.js` + `scripts.py`，`pyproject.toml` 的 `[project.entry-points.xlwings_lite]` 增 `scripts` 第二入口；插件进入 App Mode 后展示 SQLOOKUP 语法说明并提供「Insert examples」按钮（`runScript('insert_sample_sheet')` 生成含示例表与公式的新工作表）。`functions.py`（`=SQLOOKUP` 本体）本次**未改动**，函数级描述无需调整。自研同步：references/15 sqlookup 小节新增「自带 App Mode 页」bullet、entry point 改述为双入口、可配套行补 App Mode 文件；SKILL.md:245 资源地图补「自带 App Mode 示例页」。按写作纪律未写任何计数/行号。`track_upstream.py` 复跑 PASS（线② 1 锚点一致）。
| 2026-11-26 | `xlwings-lite` | web(新图 0) | `1.0.0.114` | 36 页 / 79 文件 |

> 2026-11-26 `xlwings-lite` 同步审计（web 源，`1.0.0.113`→`1.0.0.114`，页面结构不变、无新增图）：上游三处功能新增——① **新建工作簿不再自动加载示例代码与 `requirements.txt`**（存量工作簿不受影响；如用 pandas 等依赖需先写入 `requirements.txt`）；② **正式支持 pytest-asyncio**（异步测试）；③ **插件支持自定义应用**（custom app 可作插件形式分发）。自研同步：SKILL.md L245 资源地图、references/15 L15/L769 内容来源、xlwings-lite/README.md 抓取行 + custom-app 索引行，版本基准 113→114；语义补充：references/15 quickstart 段补「新建工作簿行为」注、4.1 异步测试 bullet 改为 pytest-asyncio、5.1 Custom App bullet 补「亦支持插件分发」。按写作纪律未写任何计数/行号。`track_upstream.py` 复跑 PASS（线① 19 源全 OK、线② 1 锚点一致、线③ PASS）。
| 2026-11-27 | `xlwings` | incremental（2 处变更） | `62cbd08` | 457 个文件 |
| 2026-11-27 | `xlwings-lite` | web(新图 0) | `1.0.0.115` | 36 页 / 79 文件 |
| 2026-11-28 | `xlwings` | codeload | `9bc850b` | 457 个文件 |
| 2026-11-28 | `xlwings-server` | codeload | `e3728ef` | 429 个文件 |
> 2026-11-28 两批同步审计（补齐 11-27 未发布批 + 11-28 本轮，均经 `track_upstream.py` 复核 PASS）：
> **11-27 批（当时仅同步、未审计未发布）**：① `xlwings` 主仓 incremental（`a8b6301`→`62cbd08`）——lazy load 元数据先载时新 sheet 给空 values 占位、`DataValidation` 增 `__repr__`（bug 修复级）；② `xlwings-lite`（web）`1.0.0.114`→`1.0.0.115`——**插件可经主菜单 > Plugins 一键安装，自带 custom app 的插件安装后自动打开 App Mode**。该轮自研侧：SKILL.md/ref15 的移动版本基准剥离为功能表述，`references/upstream-facts.json` 新增 2 条稳定存在性锚点（`lite-plugins-page-exists`、`remote-metadata-new-sheet-placeholder`，快照版本字段一并剥离）。
> **11-28 批（本轮）**：① `xlwings` 主仓 `62cbd08`→`9bc850b`——复制 sheet 时移除来源 pivot IDs（bug 修复级）；② `xlwings-server` `4f6511b`→`e3728ef`——`getBookData` 增返 sheet ID，改名后匹配更稳（changelog 最新发行版仍 1.20.2，此提交属发行后 main 增量）。本轮文档改动仅 `xlwings-lite/README.md`：抓取历史行补 1.0.0.115、plugins 行补一键安装、custom-app 行补自动开 App Mode；主仓/server 均为 bug 修复级、无失效断言，不动文档。三线复跑 PASS（线① 19 源全 OK、线② 3 锚点全一致、线③ PASS）。
| 2026-11-29 | `xlwings` | incremental（9 处变更） | `c589be9` | 460 个文件 |
| 2026-11-29 | `xlwings-server` | incremental（5 处变更） | `0f55a37` | 429 个文件 |
> 2026-11-29 同步审计（三线复核 PASS）：① `xlwings` 主仓 `9bc850b`→`c589be9`（增量 9 改）——PR #2803 officejs-slice 合入：**桌面端新 API `Book.officejs()`**（`xlwings/xlwings/main.py`，Office.js 会话/`.api` 代理解析/嵌套集合 load）、异常类 `xw.OfficeJsError` 与 `OfficeJsWriteWithheld`（Wingman dry run 扣留写入）、`isNullObject` 可用时机语义。自研文档落点：`references/16` 阶段九新增"桌面端 book.officejs() 通道"条目 + 附录源码指位行（该通道与 ref16 主体的网页端引擎 `_xlofficejs.py` 互补、非同一对象）。② `xlwings-server` `e3728ef`→`0f55a37`（增量 5 改）——dependabot action bump 与 xlwings 依赖 bump，维护级，无失效断言，不动文档。③ lite/sqlookup/MCP/12 例源均无更新。同步遗留 2 个 `.old-*` 备份已移入回收站（`replace_dir` 清理仍受环境拦截，脚本层回收方案待实施）。
| 2026-12-01 | `xlwings` | incremental（9 处变更） | `7fd2f7a` | 463 个文件 |
> 2026-12-01 同步审计（三线复核 PASS）：`xlwings` 主仓 `c589be9`→`7fd2f7a`（增量 9 改）——PR #2806 lifecycle-events：**新模块 `xlwings/xlwings/events.py`（`class Event`/`def on`）与核心 API `xw.on`/`xw.Event`/`xw.events`**，事件常量覆盖 workbook/worksheet/table（含 `xw.Worksheet.changed` 与变更字段）及 chart/shape（`xw.Event.chart`/`xw.Event.shape`）；PR #2807 修复 selection 方法 OverflowError（bug 修复级）。自研文档落点：`references/13` §二对象模型段后新增"生命周期事件系统"段（文件名+符号名指位，无计数）。其余 18 源无更新。同步遗留 1 个 `.old-*` 备份已移入回收站（脚本层回收方案仍待实施）。
> 2026-12-01 订正：昨日随 v1.0.27 发布的 `references/13` "生命周期事件系统"段系依据 commit message 撰写，与 `events.py` 源码核对后发现两处不准确——① 事件常量在 **`xw.events` 模块**（dot 命名字符串），`xw.Event` 并非常量容器而是描述触发事件的 frozen dataclass（`name`/`sheet`/`address`/`count`/`stale`/`change_type`/`before`/`after`/`table`/`chart`/`shape`/`raw`）；② 不存在 `xw.Worksheet.changed` 对象属性之说（`worksheet.changed` 是事件名常量）。已按源码重写该段（含 `@xw.on` 签名、handler 注入约定、`__xlon__` 触发器机制、全部事件常量清单）。教训：新 API 语义必须对照源码而非 commit message 定稿。
| 2026-12-02 | `xlwings` | incremental（5 处变更） | `fb667a0` | 463 个文件 |
| 2026-12-03 | `xlwings` | codeload | `e937914` | 463 个文件 |
| 2026-12-03 | `xlwings-server` | incremental（22 处变更） | `fcd8494` | 432 个文件 |
| 2026-12-03 | `xlwings-lite` | web(新图 0) | `1.0.0.116` | 38 页 / 81 文件 |
| 2026-12-04 | `xlwings-lite` | web(新图 0) | `1.0.0.116` | 38 页 / 81 文件 |
| 2026-12-09 | `xlwings-server` | codeload | `bcc37fd` | 432 个文件 |
| 2026-12-09 | `xlwings-lite` | web(新图 1) | `1.0.0.119` | 39 页 / 83 文件 |

> 2026-12-09 同步审计（`xlwings-server` `fcd8494`→`bcc37fd` 全量 codeload；`xlwings-lite` web `1.0.0.116`→`1.0.0.119`，39 页 / 83 文件 / 新图 1）：
> ① **xlwings-server** 上游 `docs/changelog.md` 新增 **1.21.0（2026-12-02）**——`book.app.alert()` 支持 Wasm（`xlwings-server build wasm` 导出独立弹窗页）、新 alert 排队等待而非替换旧弹框、X 关闭计 Cancel（OK-only 计 OK）、`mode="info"/"critical"` 显示图标；**breaking**：移除 `alert_base.html` 模板，改由独立模板 `xlwings_alert.html` 渲染 `GET /xlwings/alert.html`。1.20.3（11-28）为 xlwings 依赖 bump。自研同步：`references/14` §4.8 端点族 `POST /xlwings/alert` 行重写为 `GET /xlwings/alert.html`（独立模板/排队语义/图标）。
> ② **xlwings-lite** 1.0.0.118（12-06）custom app 支持 Plotly/Altair 图与事件订阅（`xlwings.on()`）、Windows 挂载大卷性能修复；**1.0.0.119（12-07）新增内置调试器**（gutter/F9 断点、DEBUG 面板单步，快捷键同 VS Code）。自研同步：`xlwings-lite/README.md` 页眉 39 页 + 43 图、历史补 116/119 行、索引新增 event-handlers / officejs / debugging 三行；`references/15` 受限表「无调试器」行改为内置调试器能力、4.1 测试小节补调试器 bullet、5.1 Custom App bullet 补 Plotly/Altair 与事件订阅、L15 内容来源补新页；`SKILL.md` L245 资源地图补 event-handlers/officejs/debugging。manifest 已更新（`bcc37fd` / `1.0.0.119`）。三线复核：`track_upstream.py` 线① 19 源 OK、线② 3 锚点全一致、线③ PASS。备份：`D:\WPS灵犀WorkSpace\20261209-09-03-57-947\backup_sync_20261209`（SKILL.md / SYNCLOG.md / manifest.json / references 全部 md 与 upstream-facts.json / xlwings-lite/README.md）。
- 2026-12-09 发布：本轮同步经发布克隆提交 `6b769bb` 推 main（6 文件：SKILL.md / SYNCLOG.md / manifest.json / references/14 / references/15 / xlwings-lite/README.md，CRLF 归一后仅 6 处真实差异）；`gh skill publish --tag v1.0.30` 发布成功（https://github.com/kuailexiaozixin/xlwings-skill/releases/tag/v1.0.30），经 API 核验 tag 指向 `6b769bb`。安装：`gh skill install kuailexiaozixin/xlwings-skill`。
| 2026-12-10 | `xlwings` | codeload | `ae82fbc` | 463 个文件 |
| 2026-12-10 | `xlwings-server` | incremental（11 处变更） | `44bd5b6` | 432 个文件 |
| 2026-12-10 | `xlwings-lite` | web(新图 0) | `1.0.0.120` | 39 页 / 83 文件 |

> 2026-12-10 同步审计（三源均带同一实质变更：**xlwings Lite 品牌更名为 xlwings Studio**）：
> ① `xlwings` 主仓 `e937914`→`ae82fbc`（本地快照因混入 __pycache__ 且缺 dotfiles，增量护栏判定不适用，回退 codeload 全量重建）——上游 `docs/whatsnew.md` 新增 v0.37.17：加载项更名，错误消息与 docstring 改用新名。代码层 `base_classes.py` / `main.py` / `pro/_xlremote.py` 的大幅 diff 均为该次重命名的字符串/注释改动（如 "only supported in xlwings Studio" 守卫），无新 API 语义。上游 `AGENTS.md` 明确约定：正文用 "xlwings Studio"，`docs/whatsnew.md` 与 `requires_xlwings_lite` 一类 API/测试标识符保留旧名，Vega-Lite 等专有名词不动。
> ② `xlwings-server` `bcc37fd`→`44bd5b6`（增量 11 改）：changelog 新增 1.21.1（依赖更新），源码/测试/js 侧的 Studio 字样同为品牌重命名（含 custom_functions.md 中 name 参数的支持方描述），无端点或行为变更。
> ③ `xlwings-lite`（web）`1.0.0.119`→`1.0.0.120`：站点 changelog 记载更名，离线镜像正文已由上游站点换成 Studio 措辞，新官网为 studio.xlwings.org。
> **用户决定（最终）：完成更名**——2026-12-10 后续指令推翻了「暂不改名」的即时决定：SKILL.md 与 7 份 references/*.md 及 `xlwings-lite/README.md` 正文中的产品名已统一改为 `xlwings Studio`（含简称与官网 `studio.xlwings.org`），共 8 文件；标记锚点同步改写。`xlwings-lite/` 目录名、`15-xlwings-lite-guidance.md` 文件名、manifest 的 web 源键、`xlwings_lite` / `is_official_lite_addin` / `isOfficialLiteAddin` / `build_lite.py` 等标识符、公开仓库名 `xlwings/xlwings-lite` 与历史 changelog 原文均按约定保留。改名备份：`D:\WPS灵犀WorkSpace\20261210-15-33-36-677\backup_rename_20261210`（19 份）。三线复核：`track_upstream.py` 线① 19 源 OK、线② 3 锚点全一致、线③ PASS。
| 2026-12-14 | `xlwings-lite` | web(新图 0) | `2.0.0.121` | 42 页 / 86 文件 |
| 2026-12-14 | `xlwings-sqlookup` | codeload | `4f2dcbc` | 18 个文件 |
| 2026-12-16 | `xlwings-server` | incremental（3 处变更） | `e830bae` | 432 个文件 |
| 2026-12-21 | `xlwings-mcp-server` | codeload | `6e7c357` | 31 个文件 |

> 2026-12-21 同步审计（单源漂移：`xlwings-mcp-server` `ff6b32c`→`6e7c357`，codeload 31 文件）：上游 v1.0.5（2026-12-18）客户端兼容修复（issue #3，OpenCode on Windows 11）。实质变更：① `xlwings_impl/` 子包**已随 OSS 快照发布**（13 个实现模块 + `__init__.py`），`server.py` 工具函数全部改由该子包实现（源码注释 `All functions now use xlwings_impl - legacy imports removed`），旧快照"子包缺失致新 API ImportError"的断言已失实；② `open_workbook` 省略 `visible` 取 `EXCEL_MCP_VISIBLE`、工作簿已打开则挂载现有会话（响应含 `attached`，绝不关用户工作簿/Excel）、Windows 文件锁改快速共享模式检查、JSON-RPC id 原类型回显、stdio 仅 stdout 走 JSON-RPC、日志 ASCII-only+UTF-8；③ 新增 `EXCEL_MCP_ATTACH_EXISTING`/`EXCEL_MCP_LOG_DIR`/`EXCEL_MCP_DEBUG_LOG`/`EXCEL_MCP_MAX_SESSIONS` 与 `tests/test_issue3.py`。自研同步：`references/12` §3.2 架构特点补 v1.0.5 兼容项、模块表补 `xlwings_impl/`（13 个 `.py`）、注意段改写为"子包已随快照发布、legacy imports 已移除"。manifest 已更新（`6e7c357`）。三线复核：`track_upstream.py` 线① 19 源 OK（漂移清除）、线② 3 锚点全一致、线③ PASS。备份：`D:\WPS灵犀WorkSpace\20261210-15-33-36-677\_backup_20261221\xlwings`（references/12 / SYNCLOG / manifest）。
| 2026-12-23 | `xlwings-server` | codeload | `4e8e676` | 432 个文件 |
| 2026-12-23 | `xlwings-mcp-server` | codeload | `e6b6ef0` | 31 个文件 |

> 2026-12-23 同步审计（双源漂移，codeload 各全量重建）：`xlwings-server` `e830bae`→`4e8e676`（432 文件）、`xlwings-mcp-server` `6e7c357`→`e6b6ef0`（31 文件）。两路文件数与结构均未变：`xlwings_impl/` 仍为 13 个实现模块、server changelog 仍为 1.21.2（静态文件路径穿越修复），`references/12` §3.2 的既有断言继续成立，未改自研文档。manifest 已更新两路 pinned_sha。三线复核：`track_upstream.py` 线① 19 源 OK、线② 3 锚点全一致、线③ PASS。备份：`D:\WPS灵犀WorkSpace\20261210-15-33-36-677\_backup_20261223`（ecc / anthropic / addyosmani / kdocs 及 kdocs-cli 2.10.2 旧版）。

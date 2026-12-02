# 场景 C 验证通过的交付物示例（release_tool 便携运行时 + code-embed）

来源：`xlwings` 技能场景 C 实机验证通过的 `dist/`（白标加载项：巨潮公告下载器）。
对应技能库：`scripts/release_tool/`（release_clone.py / embed_code.py / runtime_embedded.py /
smoke_test.py 等）。

## 本目录内容（已验证）

| 文件 | 作用 |
|---|---|
| `announcement_downloader.xlam` | 白标加载项，Ribbon「公告查询」+ code-embed 内嵌业务代码 |
| `install_release.bat` / `.ps1` | 一键安装（复制运行时→改写 Interpreter_Win→配置修复→Ribbon 回注→受信任位置→注册加载项） |
| `uninstall_release.bat` / `.ps1` | 一键卸载（仅删 manifest 指定项与安装目录，不碰标准 xlwings.xlam） |
| `reinject_ribbon_after_com_save.py` | COM 保存后回注 customUI Ribbon |
| `rewrite_interpreter.py` | 安装期把占位 `Interpreter_Win` 改写为实际运行时路径 |
| `smoke_test.py` | 5 项冒烟（目录/配置/嵌入代码 import/后端触发/HTTP 200） |
| `安装说明.txt` | 安装/使用/卸载/FAQ |

## 验证状态（实机，2026-12-01/02）

- `smoke_test.py --install-dir <安装目录>`：**5/5 PASS**（含 [3/5] win32com 提取 + 捆绑运行时真实 import `announcement_downloader` 及 `src.*`、[5/5] 面板 API HTTP 200）。
- 决定性端到端：引擎 `runpython_embedded_code` 退出（atexit rmtree 已触发）后，面板从稳定目录
  `%LOCALAPPDATA%\announcement_downloader\_panel_code` 存活并出真实 cninfo 数据。
- 内嵌映射 10 条、无 `dist_release/rewrite_interpreter.py` 泄漏；sharedStrings 含行首空白的 `<si>` 均带 `xml:space="preserve"`。

## 关于 runtime/（未纳入本目录）

`runtime/`（约 152 MB、4600+ 文件）是**构建产物**，由 `scripts/release_tool/runtime_embedded.py`
从本机 Python 环境构建（捆绑 stdlib + pywin32/comtypes + pandas + requests + webview + uvicorn + fasthtml），
不入库。构建后放到与本目录同级的 `dist/runtime/`，供 `install_release.ps1` 复制。
目标机无需预装 Python。

## 重要边界（避免踩坑）

- 标准 `xlwings.xlam`（`xlwings addin install` 装入 XLSTART）与本白标加载项是**两套**，卸载白标不会删标准 addin。
- 引擎 `RunPython` 为首选触发；引擎链路不可用时才用 VBA `WshShell.Run` 降级（见 `references/10-deployment-delivery.md` §10.x.7）。

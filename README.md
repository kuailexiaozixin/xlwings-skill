# xlwings 开发技能（Agent Skill）

一个面向 AI Agent 的 xlwings 开发技能：把「用 Python 开发 Excel 应用」的全生命周期固化为可执行工作流——需求路由 → 场景执行 → 质量门禁 → 构建交付 → 安装分发。主干是**场景 C（VBA 宏 / VBA 加载项，13 步工作流 + 12 道质量门禁）**，支线覆盖自动化、Web/服务化与源码研读。

## 技能内容

技能本体位于 `skills/xlwings/`，包含：

- **`SKILL.md`**：技能主文档。场景路由（三维判定 + 决策树）、通用运行基础、场景 A/B/C/D 的工作流、调试排障。
- **`references/`**（18 份）：分场景深度指南——案例路由索引（00）、场景 C 各阶段细化（门禁、配置、Ribbon、UDF、部署、安装、验证、分发）、场景 A/MCP、Server/Lite/Office.js 专题、源码研读指引。
- **`scripts/`**：可执行脚本——12 道门禁（`gate_a` ~ `gate_l`）、构建脚本、配置激活、路由校验，以及场景 C 的 `release_tool` 分发工具链（`release_clone.py`、`embed_code.py`、`runtime_embedded.py`、`install_runtime.py`、`make_delivery_package.py`、`smoke_test.py` 等）。
- **`templates/`**：代码模板——VBA 模块、Ribbon XML、Python 桥接、UDF、面板入口、测试、安装脚本。
- **`docs/`**：坑点沉淀（`troubleshooting.md`、`troubleshooting-python.md`）。
- **`dist/`**：场景 C 验证通过的交付物示例——`announcement_downloader.xlam`（code-embed 白标加载项）、一键安装/卸载脚本、Ribbon 回注、`rewrite_interpreter.py`、`smoke_test.py`、安装说明。`runtime/` 是构建产物，按需生成，不入库。
- **`manifest.json` / `SYNCLOG.md`**：第三方上游快照的跟踪清单（源、ref、pinned SHA / 版本、同步时间）与同步历史；配合 `scripts/sync_upstream.py` 使用。

### 四大场景

| 场景 | 用途 | 备注 |
|---|---|---|
| A | Python 自动化操作 Excel（脚本 + MCP 通道） | 支线 |
| B | Web / 服务化 Excel（xlwings Server / Lite / Office.js） | 支线 |
| C | VBA 宏 / VBA 加载项（RunPython、UDF、Ribbon、UserForm、桌面面板、白标 xlam、便携运行时分发） | **主干**，13 步工作流 |
| D | xlwings 源码学习与二次开发 | 支线 |

## 功能与用途

- 为 Agent 提供**确定性的开发流程与门禁**：一步一交付物、一阶段一出口判据，避免"写完即算完"。
- **场景 C 白标加载项分发**：提供自研 `release_tool` 路线（便携运行时 + code-embed），目标机无需预装 Python，规避 LICENSE 提示；`dist/` 内是经过实机冒烟与端到端验证的样例。
- **上游快照可复现**：19 路上游源钉住版本/SHA，`--check` 检测、`--ensure` 补齐、`track_upstream.py` 核对自研文档锚点。

## 安装

```bash
gh skill install kuailexiaozixin/xlwings-skill
# 锁定版本（推荐）
gh skill install kuailexiaozixin/xlwings-skill xlwings --pin v1.0.29
```

安装后，`xlwings/`、`xlwings-server/`、`xlwings-lite/`、`xlwings-sqlookup/`、`MCP-Server/`、`examples/` 等大快照目录**只含占位 README**（避免仓库膨胀），属预期现象。

## 使用方法

1. **首次使用先补齐上游快照**（ Skill 第 0 步，必做）：
   ```bash
   python scripts/sync_upstream.py --ensure
   ```
   幂等：已完整且最新的源自动跳过。完成后再进入场景工作流。
2. **技能加载后**按 `SKILL.md` 的"场景路由决策树"判定场景，进入对应章节；主文档承载完成工作流所需的全部核心规则，`references/` 按需深度展开。
3. **检查上游更新**：`python scripts/sync_upstream.py --check`（只读）；确认后执行不带参数同步，再跑 `python scripts/track_upstream.py` 核对锚点。

## 注意事项

- 首次安装务必执行 `--ensure`，否则上游源码/文档缺失，部分场景无法完成。
- 禁止在技能内使用绝对路径：外发后所有路径按技能根目录相对计算。
- 场景 C 的架构约束（见 `SKILL.md` §6.1）必须遵守，例如：RunPython 不支持传参/返回值、面板 uvicorn 必须独立子进程、URL 一律用 `127.0.0.1`、改面板代码后须重启面板。
- 第三方源码/文档版权归各自所有者，请遵循其许可证；本仓库只分发技能文档、脚本与占位说明。
- 上游快照按 `manifest.json` 固定版本；自行同步后应跑 `track_upstream.py` 确认自研文档断言仍有效。

## 许可

本仓库内容为技能文档与脚本，按仓库 `LICENSE` 提供；引用的第三方仓库/源码版权归其各自所有者，遵循其各自许可证。

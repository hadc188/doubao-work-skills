# word 技能（脱离豆包独立版）

这是从豆包内置 `word` 技能（v67）改出的独立版本，去掉了依赖豆包宿主的 Canvas CLI / 连接器 CLI / 宿主工具调用，其余写作规范、体裁指南、16 个内置模板、DOCX 处理流程和脚本均原样保留。

## 和原版相比改了什么

| 项目 | 原版 | 独立版 |
|---|---|---|
| 修改已打开的 Word（Canvas 模式：`连接器 CLI docs +local-*`、`+ooxml-*`、`canvas_help.py`、`references/protocol/` 共 48 个文件） | 有 | 已删除，改为直接读写本地 `.docx` 文件 |
| `scripts/render.py`（调用 `连接器 CLI docs +word-to-pdf` 渲染预览） | 有 | 已删除 |
| 宿主工具调用（`文件交付`、`确认询问`、`宿主环境提示` 环境判定） | 依赖豆包 | 改为通用描述：回复里给绝对路径、直接向用户提问、按本地文件模式运行 |
| `docx-editing.md` / `local-docx-editing.md` 里的 Canvas 交接说明 | 有 | 已改写为本地文件触发条件 |
| 其余内容（SKILL.md 主体、style 13 份、templates 16 个、`docx_citations.py`、`doc2docx.py`） | — | 未改动 |

## 安装

技能目录名必须是 `word`（与 SKILL.md 里的 `name: word` 一致）。三选一：

```powershell
# OpenCode（本机已有 ~/.config/opencode/skills）
Copy-Item -LiteralPath 'E:\Desktop\opencode\word-skill-standalone' -Destination "$env:USERPROFILE\.config\opencode\skills\word" -Recurse

# Claude Code
Copy-Item -LiteralPath 'E:\Desktop\opencode\word-skill-standalone' -Destination "$env:USERPROFILE\.claude\skills\word" -Recurse

# Codex
Copy-Item -LiteralPath 'E:\Desktop\opencode\word-skill-standalone' -Destination "$env:USERPROFILE\.codex\skills\word" -Recurse
```

## 依赖

- Python 3.10+（本机 3.13 已满足）
- `python -m pip install -r requirements.txt`（本机已装 lxml、python-docx、PyMuPDF）
- 可选：LibreOffice，仅用于把旧版 `.doc` 转成 `.docx`（`scripts/doc2docx.py`）

## 使用

安装后正常提需求即可触发，例如：

- 「把 `E:\Desktop\opencode\实验四_静态路由.docx` 第二节改得更简洁，其余不动」
- 「按这份模板帮我写一份期末复习计划，输出 Word」
- 「把这几张截图里的表格转成 Word」

## 已知限制

- 不再支持豆包「在客户端里打开着的文档」的块级实时编辑（Canvas），所有修改都直接作用在本地文件上，改前会自动留一份时间戳备份。
- `references/workflows/local-docx-editing.md` 里部分命令示例沿用 POSIX shell 写法，Windows 上按 `windows-compat.md` 的约束改用 PowerShell / Python。
- 这份技能靠宿主 Agent 读取 SKILL.md 并执行 Python 来工作，不是双击即用的独立程序；脱离 Agent 宿主时只剩模板和脚本可用。
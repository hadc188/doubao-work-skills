# 豆包工作 18 个通用技能 · 独立脱敏版

从本机豆包工作技能目录（`.skills/`）提取的 18 个通用办公技能整理成的**可脱离豆包运行的独立版本**：去掉宿主平台耦合、清除内部标识与域名，保留产品名（豆包 / 飞书 / MediaKit 等）与全部可复用的方法论、规范、脚本和素材。

- 提取日期：2026-12-25
- 技能数量：18 个技能目录 + 1 个共享依赖目录（MediaKit 三件套须同级放置）
- 总体量：439 个文件，约 23.6 MB

## 仓库结构

```
doubao-work-skills/
├── docs/                              # 文档办公
│   ├── word/                          # Word 读写、改写、模板生成
│   ├── ppt/                           # 演示文稿设计规范与本地制作
│   ├── sheet/                         # 本地 Excel/CSV 全场景处理
│   └── pdf/                           # PDF 读取、生成与转换
├── web-viz/                           # 网页与可视化
│   ├── html/                          # 单文件 HTML 设计、生成与自检
│   └── doubao-visualization/          # ECharts / HTML-SVG / Canvas 2D / 原图叠加
├── design/                            # 视觉设计
│   ├── doubao-creative-design/        # 图片生成、编辑与视觉设计
│   └── doubao-creative-video/         # 视频生成、提示词规划与分镜
├── media/                             # 音视频与图像处理（MediaKit 三件套须一起使用）
│   ├── byted-mediakit-shared/         # 共享入口与工具白名单
│   ├── byted-mediakit-image/          # 图片去背、瘦身、OCR、打码等（6 工具）
│   └── byted-mediakit-video/          # 视频字幕/OCR/增强/转码/擦除等（15 工具）
├── assistant/                         # 效率助手与服务接入
│   ├── doubao-record/                 # 现场录音转写
│   ├── doubao-interpretation/         # AI 同传
│   ├── doubao-cron-scheduler/         # 定时任务调度规范
│   ├── doubao-map-moa/                # 地图路线、地点、公交查询
│   ├── doubao-enterprise-search/      # 企业内部知识检索路由与引用
│   └── gift-card-redemption/          # 豆包订阅礼品卡兑换
└── system/                            # 系统与技能开发
    ├── doubao-pc-optimizer/           # Windows/macOS 清理与性能优化
    └── skill-creator-for-work/        # 技能编写指南
```

## 一、技能清单

| 分类 | 技能 | 定位 | 文件 | 独立化处理 | 额外依赖 |
| --- | --- | --- | --- | --- | --- |
| docs | `word` | Word 文档读写、改写、模板生成 | 39 | 改写 SKILL.md 与 README，删在线文档实时编辑链路 | python-docx、lxml |
| docs | `ppt` | 演示文稿设计规范与本地制作 | 7 | 重写 SKILL.md，仅保留 6 套 style 指南 + 本地 python-pptx 流程 | python-pptx |
| docs | `sheet` | 本地 Excel/CSV 全场景处理 | 128 | 重写主文档与 4 篇参考，删飞书在线引擎及 11 个 lark/发布脚本 | Python 3 + openpyxl |
| docs | `pdf` | PDF 读取、生成与转换 | 11 | 原样保留（仅全局脱敏） | pymupdf 等 |
| web-viz | `html` | 单文件 HTML 设计、生成与自检 | 2 | 重写 SKILL.md 为本地单文件交付，删在线发布链路 | Playwright（可选，仅自检） |
| web-viz | `doubao-visualization` | ECharts / HTML-SVG / Canvas 2D / 原图叠加可视化 | 17 | 输出协议加独立版降级说明，其余保留 | ECharts（CDN） |
| design | `doubao-creative-design` | 图片生成、编辑与视觉设计 | 158 | 删 cli/，加独立版说明，保留 158 个规范与模板文件 | 图片生成/编辑工具、搜索 |
| design | `doubao-creative-video` | 视频生成、提示词规划与分镜 | 18 | 删 cli/，加独立版说明并修画布链接 | 视频生成工具 |
| media | `byted-mediakit-image` | 图片去背、瘦身、OCR、打码等（6 工具） | 9 | 改相对路径与交付段、去掉内部产品标识 | `mediakit-cli` + 鉴权 |
| media | `byted-mediakit-video` | 视频字幕/OCR/增强/转码/擦除等（15 工具） | 17 | 同上 | `mediakit-cli` + 鉴权 |
| media | `byted-mediakit-shared` | MediaKit 共享入口与白名单（依赖目录） | 3 | 与 image/video 同级共享，标注 audio/editing 领域未随包 | — |
| assistant | `doubao-record` | 现场录音转写 | 1 | 重写为独立能力规范 | 录音启动/查询工具 |
| assistant | `doubao-interpretation` | AI 同传 | 1 | 重写为独立能力规范 | 同传启动/查询工具 |
| assistant | `doubao-enterprise-search` | 企业内部知识检索路由与引用 | 5 | 加独立版映射说明，正文保留 | 企业检索工具 |
| assistant | `doubao-cron-scheduler` | 定时任务调度规范（RRULE 等） | 1 | 加独立版说明，改写登录引导与平台表述 | 定时任务工具 + 时间工具 |
| assistant | `doubao-map-moa` | 地图路线、地点、公交查询 | 1 | 重写工具闭环与结果交付协议，无卡片时降级文字 | 地图工具（MCP 等） |
| assistant | `gift-card-redemption` | 豆包订阅礼品卡兑换 | 3 | 加独立版说明，域名脱敏 | 礼品卡兑换工具 |
| system | `doubao-pc-optimizer` | Windows/macOS 清理与性能优化 | 10 | 改写运行环境判断与回收站链接说明 | PowerShell / bash |
| system | `skill-creator-for-work` | 技能编写指南 | 6 | 原样保留 | 无 |

## 二、安装与使用

本仓库遵循通用的 [Agent Skills 规范](https://agentskills.io/)：每个技能是一个带 `SKILL.md`（frontmatter 含 `name` + `description`）的目录，任何支持该规范的客户端（Claude Code、Codex、Cursor、OpenCode、Gemini CLI、GitHub Copilot 等 70+ 客户端）都能直接加载。

### 方式一：`npx skills` 一键安装（推荐）

[`skills`](https://github.com/vercel-labs/skills) 是 Agent Skills 生态的通用安装 CLI（skills.sh 官方工具），会自动扫描仓库里的 `SKILL.md`（包括本仓库的 `docs/`、`media/` 等分类子目录）。

**环境要求**：Node.js ≥ 22.20（用 `node --version` 检查；无需预先 `npm install` 任何东西）。

```bash
# 1. 先看看仓库里有哪些技能（只列出，不安装）——应显示 Found 19 skills
npx skills add hadc188/doubao-work-skills --list

# 2. 交互式安装（第一次推荐）：按提示勾选技能、目标客户端、项目级 / 全局
npx skills add hadc188/doubao-work-skills

# 3. 非交互：把全部技能装到全局，并指定多个客户端
npx skills add hadc188/doubao-work-skills --skill '*' -g -a claude-code -a codex -a opencode -a cursor

# 4. 只装某一个 / 某几个技能
npx skills add hadc188/doubao-work-skills --skill word --skill sheet

# 5. 按通配符装一组：MediaKit 三件套要一起装
npx skills add hadc188/doubao-work-skills --skill 'byted-mediakit-*' -g

# 6. 装到本机已检测到的全部客户端（不询问）
npx skills add hadc188/doubao-work-skills --all
```

常用选项：

| 选项 | 作用 |
| --- | --- |
| `-g, --global` | 装到用户级目录（所有项目可用）；不加则装到当前项目的 `./<agent>/skills/`，并生成 `skills-lock.json` |
| `-a, --agent <名字>` | 指定客户端，可重复：`-a claude-code -a opencode -a codex -a cursor`；`--agent '*'` 表示全部 |
| `-s, --skill <名字>` | 按技能名或 glob 选择：`--skill word`、`--skill 'byted-mediakit-*'`、`--skill '*'` 全部 |
| `-l, --list` | 只列出仓库中的技能，不安装 |
| `--copy` | 复制文件而不是创建符号链接（Windows 无符号链接权限时用） |
| `-y, --yes` | 跳过所有确认，适合脚本 / CI |
| `--exclude <名字>` | 排除某些技能，如 `--exclude gift-card-redemption` |

安装后的管理命令：

```bash
npx skills list            # 查看已安装技能（加 -g 只看全局）
npx skills check           # 检查上游是否有更新
npx skills update          # 更新已安装技能
npx skills remove word     # 卸载某个技能
```

不安装、临时试用单个技能：`npx skills use hadc188/doubao-work-skills@word --agent claude-code`。

> 说明：`npx skills` 默认会为每个客户端创建**符号链接**指向同一份技能副本，升级时只需更新一处；Windows 上如果创建符号链接失败，加 `--copy` 改为独立复制。`byted-mediakit-shared` / `byted-mediakit-image` / `byted-mediakit-video` 三个目录之间通过相对路径互相引用，请一起安装（`--skill 'byted-mediakit-*'`）。

### 方式二：手动复制（git clone / 下载 ZIP）

```bash
git clone https://github.com/hadc188/doubao-work-skills.git
```

把需要的技能目录放进对应客户端的 `skills/` 目录。注意复制的是**技能那一层**（如 `docs/word/` 目录本身），不是整个 `docs/` 分类目录。

| 客户端 | 项目级目录 | 用户级（全局）目录 |
| --- | --- | --- |
| Claude Code | `.claude/skills/` | `~/.claude/skills/` |
| Codex / Cline / Gemini CLI / GitHub Copilot 等通用约定 | `.agents/skills/` | `~/.agents/skills/` |
| OpenCode | `.agents/skills/` | `~/.config/opencode/skills/` |
| Cursor | `.agents/skills/` | `~/.cursor/skills/` |

**Windows（PowerShell）示例**——把 `word`、`sheet`、`ppt`、`pdf` 四个装进全局 Claude Code：

```powershell
git clone https://github.com/hadc188/doubao-work-skills.git
$repo = ".\doubao-work-skills"
$dst  = "$HOME\.claude\skills"
New-Item -ItemType Directory -Force -Path $dst | Out-Null
Copy-Item -Recurse -Force "$repo\docs\word", "$repo\docs\sheet", "$repo\docs\ppt", "$repo\docs\pdf" $dst
```

**macOS / Linux 示例**：

```bash
git clone https://github.com/hadc188/doubao-work-skills.git
mkdir -p ~/.claude/skills
cp -r doubao-work-skills/docs/{word,sheet,ppt,pdf} ~/.claude/skills/
```

MediaKit 手动安装时，把 `media/` 下的 `byted-mediakit-shared`、`byted-mediakit-image`、`byted-mediakit-video` 三个目录复制到**同一个** `skills/` 目录下，保持同级。

也可以直接在 GitHub 仓库页点 `Code → Download ZIP` 下载解压，再按上面的路径复制。

### 安装后确认

1. `npx skills list`（或直接查看 `~/.claude/skills` 等目录）能看到技能文件夹，且里面包含 `SKILL.md`。
2. 重启客户端或新开一个会话，说一句「用 word 技能帮我写一份通知」或让 Agent 列出可用技能，能看到 `word`、`sheet`、`doubao-visualization` 等技能名即为生效。
3. 每个 `SKILL.md` 开头都有「独立版说明」，写明它原本依赖哪些宿主能力、宿主没有时如何降级。

### 运行依赖

- **Python 3**：`docs/word`（python-docx、lxml）、`docs/sheet`（openpyxl）、`docs/pdf`（pymupdf）等。
- `docs/sheet` 的重算 / 转换 / 预览依赖本机 LibreOffice（`soffice`）；没有时自动跳过重算与预览，不影响建表与编辑。
- `web-viz/html` 的 `scripts/shot.py` 自检依赖 Playwright + Chromium（可选）。
- 外部能力型技能（`design/`、`assistant/`、`media/`）需宿主自备对应工具或 MCP：图片/视频生成、录音、同传、地图、定时任务、企业搜索、礼品卡兑换、`mediakit-cli` 等；`docs/`、`web-viz/`、`system/skill-creator-for-work` 可完全离线使用。

## 三、已知保留与限制

- **刻意保留**：豆包 / 飞书 / MediaKit / Seedream 等产品名与模型名；`gift-card-redemption` 中用户可见的 `www.doubao.com/member/quota-management` 官方页面链接；`doubao-pc-optimizer` 的 `trash://open` 回收站深链（已注明宿主不支持时降级为文字）；`doubao-visualization` 的 `Canvas 2D` 指浏览器 API，非平台。
- **有意保留的宿主概念说明**：`doubao-map-moa`、`doubao-enterprise-search`、`doubao-cron-scheduler`、`doubao-visualization` 的独立版说明中会提及原宿主工具名并给出映射，便于按需对接。
- **第三方元数据**：`design/doubao-creative-design/assets/fonts/*.json` 是开源字体库元数据，含 `author: bytedance`、`lark-attachment` 等许可证标识，不影响运行。
- **上游固有断链**：`design/doubao-creative-design/assets/模板库/` 下若干 md 索引指向的模板文件在源技能中即不存在（56 处，源损坏，未改动内容）。
- `sheet` 的 `excel_apply_edits.py` / `excel_build_workbook.py` 仍保留可选参数 `--publish-state` 的代码分支，但发布模块已删除；不传该参数时完全走本地路径。

## 四、校验记录

| 检查 | 结果 |
| --- | --- |
| 敏感关键词扫描（362 个文本文件） | 宿主工具名 / 内部域名 / 内部标识均已清零，仅剩上述说明性或公开项 |
| Markdown 相对链接检查 | 除上游固有断链与 `{图片URL}` 占位符外无失效链接；分类目录调整后复查通过 |
| `npx skills add hadc188/doubao-work-skills --list` | 识别出 19 个技能（18 个技能 + `byted-mediakit-shared`），分类子目录可被自动发现 |
| `sheet` 脚本编译（compileall） | 通过 |
| `excel_build_workbook.py` / `excel_apply_edits.py` 实测 | 生成 `.xlsx` 成功；越界坐标按预期拒绝且不改源文件 |
| `excel_recalculate.py`、`shot.py` `--help` | 正常退出 0 |

===== 全文完 =====
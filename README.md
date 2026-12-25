# 豆包工作 18 个通用技能 · 独立脱敏版

从本机豆包工作技能目录（`.skills/`）提取的 18 个通用办公技能整理成的**可脱离豆包运行的独立版本**：去掉宿主平台耦合、清除内部标识与域名，保留产品名（豆包 / 飞书 / MediaKit 等）与全部可复用的方法论、规范、脚本和素材。

- 提取日期：2026-12-25
- 技能数量：18 个技能目录 + 1 个共享依赖目录（MediaKit 三件套须同级放置）
- 总体量：438 个文件，约 23.6 MB

## 仓库结构

```
doubao-work-skills-standalone/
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

## 二、脱敏规则

用户口径：**仅做「去宿主耦合 + 清敏感信息」，产品名豆包 / 飞书保留**。

**已替换的宿主工具名**（→ 通用能力名）：`present_files`→文件交付、`present_cards`→卡片展示、`tool_search`→工具检索、`execute_defer_tool`→工具调用、`RichMediaCard`→媒体卡片、`interaction.ask / interaction_ask`→确认询问、`creative_design_preview`→HTML 预览工具、`video_token_compute`→额度预估工具、`video_generation`→视频生成工具、`image_gen / image_edit`→图片生成/编辑工具、`start_recording / get_recording`→录音启动/查询工具、`start_interpretation`→同传启动工具、`gift_card_redemption`→礼品卡兑换工具、`enterprise_agentic_search`→`enterprise_search`、`host_delivery`→交付回执；`MainAgent / Main Agent / OrganizerAgent / SubAgent / Sub Agent`→主代理 / 协作代理 / 子代理；`system-reminder`→宿主环境提示；`云电脑 / 本地电脑`→云端环境 / 本地环境；`lark-cli`→连接器 CLI（随后在 sheet 中整体移除在线链路）。

**已替换的内部域名与地址**：`lf-flow-web-cdn.doubao.com/.../fonts/v1`→`fonts.example.invalid/fonts/v1`、`api5-normal-lq.doubao.com`→`api.example.invalid`、`bytedance.larkoffice.com`→`docs.example.com`、`www.larkoffice.com`→`office.example.com`、`tosv.byted.org`→`assets.example.com`、`lf9-cdn-tos.draftstatic.com`→`cdn.example.com`、`miaoda.feishu.cn`→`fonts.example.com`、`schemas.bytedance.com`→`schemas.example.com`；MediaKit 内部标识 `product: mediakit-cli-doubao/skill-experiment4s`→`product: mediakit-cli`。

**凭证核查**：全目录扫描未发现真实密钥、令牌或密码。`sk-` 命中均为字体名 / `sk-typeface` 等标识，非凭证。

**结构性裁剪**：`sheet` 移除飞书在线引擎（25 篇 lark-sheets 参考、`ref-local-compat.md`、11 个 `lark_*.py` / `excel_publish.py`）；`ppt` 仅保留 `references/style/` 6 篇；`html` 移除在线发布链路；`doubao-creative-design`、`doubao-creative-video` 移除 `cli/` 目录；MediaKit 未随包的 audio/editing 领域从白名单链接改为文字说明。

## 三、如何使用

1. 按需复制对应分类目录下的技能目录到目标 Agent 的技能目录，例如本机 opencode 的 `~/.config/opencode/skills/`（claude、codex 等按其技能目录约定放置）。
   - `media/` 下的 `byted-mediakit-shared/`、`byted-mediakit-image/`、`byted-mediakit-video/` 三个目录必须一起复制且保持同级。
   - `SKILL.md` 的 frontmatter 均为标准 `name` + `description`，可被各类支持 Agent Skills 的客户端直接识别。
2. 每个 SKILL.md 顶部都有「独立版说明」，写明它原本依赖哪些宿主能力、宿主没有时如何降级。
3. 运行环境：Python 3（`openpyxl`、`python-docx`、`lxml`、`pymupdf`）。`sheet` 的 LibreOffice 相关能力需本机有 `soffice`（无则跳过重算/预览，不影响建表与编辑）。
4. 需要外部能力的技能（图片/视频生成、录音、同传、地图、定时任务、企业搜索、礼品卡兑换、MediaKit 转码等）需宿主自备对应工具或 MCP；纯文档类技能（`docs/`、`web-viz/`、`system/skill-creator-for-work`）可完全离线使用。

## 四、已知保留与限制

- **刻意保留**：豆包 / 飞书 / MediaKit / Seedream 等产品名与模型名；`gift-card-redemption` 中用户可见的 `www.doubao.com/member/quota-management` 官方页面链接；`doubao-pc-optimizer` 的 `trash://open` 回收站深链（已注明宿主不支持时降级为文字）；`doubao-visualization` 的 `Canvas 2D` 指浏览器 API，非平台。
- **有意保留的宿主概念说明**：`doubao-map-moa`、`doubao-enterprise-search`、`doubao-cron-scheduler`、`doubao-visualization` 的独立版说明中会提及原宿主工具名并给出映射，便于按需对接。
- **第三方元数据**：`design/doubao-creative-design/assets/fonts/*.json` 是开源字体库元数据，含 `author: bytedance`、`lark-attachment` 等许可证标识，不影响运行。
- **上游固有断链**：`design/doubao-creative-design/assets/模板库/` 下若干 md 索引指向的模板文件在源技能中即不存在（56 处，源损坏，未改动内容）。
- `sheet` 的 `excel_apply_edits.py` / `excel_build_workbook.py` 仍保留可选参数 `--publish-state` 的代码分支，但发布模块已删除；不传该参数时完全走本地路径。

## 五、校验记录

| 检查 | 结果 |
| --- | --- |
| 敏感关键词扫描（362 个文本文件） | 宿主工具名 / 内部域名 / 内部标识均已清零，仅剩上述说明性或公开项 |
| Markdown 相对链接检查 | 除上游固有断链与 `{图片URL}` 占位符外无失效链接；分类目录调整后复查通过 |
| `sheet` 脚本编译（compileall） | 通过 |
| `excel_build_workbook.py` / `excel_apply_edits.py` 实测 | 生成 `.xlsx` 成功；越界坐标按预期拒绝且不改源文件 |
| `excel_recalculate.py`、`shot.py` `--help` | 正常退出 0 |

===== 全文完 =====
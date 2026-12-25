---
name: html
version: 1.0.90-standalone
description: 专门设计、生成和修改可直接在浏览器中打开的 HTML 页面。交付物以独立 .html 文件为主，可包含内联或本地 CSS、JavaScript，支持页面布局、视觉样式、交互效果、响应式适配、组件设计和内容展示。适用于静态网页、单页展示、活动页、原型页、HTML 模板及页面片段。不处理前后端工程、应用框架、服务端接口、数据库、用户系统、构建部署或运营数据。
---

# 单页 HTML 交付

> **独立版说明**：本版从豆包内置 `html` 技能（v1.0.90）提取，仅保留**单文件 HTML 的设计、生成与本地自检规范**。原版的网页发布链路（在线链接发布、可见范围管理与源码导出）依赖原平台托管服务，已整体移除。需要发布到线上时，请自行接入对应的静态托管服务。

## 一、基础规范

- **单文件自包含**：一个 `.html` 文件到手就可用。
  - CSS 写在 `<style>`、JS 写在 `<script>` 内联块里，**不拆出** `.js` / `.css` / 额外 HTML 文件。
  - 多「页面」用页内 hash 路由切换视图，大段代码用分段注释组织（`<!-- ===== 视图：xxx ===== -->`）。
  - **原生 JS**：不用 React / Vue / JSX / Babel / 任何构建工具。状态管理用普通对象 + 重渲染函数。
  - 页面必须是完整 HTML 文档：含 `<!DOCTYPE html>`、`<html lang="zh-CN">`、`<meta charset="utf-8">`、`<meta name="viewport" content="width=device-width, initial-scale=1">` 和非空的 `<title>`（按内容命名，避免 `Untitled`）。

- **静态资源引用**：
  - 图片、音视频等**由元素 `src` 或 CSS `url()` 加载**的素材，先下载到与 `.html` 同级的 `assets/` 目录，用相对路径引用（如 `<img src="assets/hero.png">`），不写绝对路径。
  - 素材很小（图标、装饰）时可内联为 SVG 或 data URI；大图、视频不要转 Base64 内嵌，避免文件膨胀。
  - **数据文件（JSON / CSV / TXT）不适用**：`file://` 页面不能依赖 `fetch` 或 `XMLHttpRequest` 读取本地数据文件。固定数据内联进 JS；用户要求更新时，按数据源选择可访问的 URL 或文件选择入口。
  - **图片路径只能写在 `src` 属性或 CSS `url()` 里**：推荐 `<img src="assets/img1.jpg">`；不要写在 JS 常量数组里，也不要用 `data-src` / `srcset` / `poster` 等替代属性（本地打开或迁移目录时容易裂图）。

- **响应式与可访问性**：
  - 布局优先用 Flex/Grid + `clamp()`/媒体查询；移动端 375 px 宽下不横向滚动。
  - 交互元素用语义化标签（`<button>`、`<a>`、`<label>`），键盘可操作；图片有 `alt`。
  - 动画尊重 `prefers-reduced-motion`。

- **交付**：把最终 `.html` 写到任务工作目录（可带 `assets/` 子目录），在回复中给出 `.html` 文件的绝对路径与简要说明；除非用户要求，不把 HTML 当作内部实现藏起来。不要为调整留白、字号等视觉细节反复截图打磨。

## 二、外部资源

- **JS 库统一走 jsDelivr**：`https://fastly.jsdelivr.net/npm/<包名>@<版本>/…`。故障时的备用镜像是 **cdnjs**（`https://cdnjs.cloudflare.com/ajax/libs/<lib>/<ver>/…`）。**禁止** bootcdn、staticfile、polyfill.io（均有供应链投毒历史），unpkg 不作首选。能不用外部库就不用，优先原生实现。
- **字体**：优先使用系统字体栈（如 `system-ui, -apple-system, "PingFang SC", "Microsoft YaHei", sans-serif`），保证离线可用。需要 Web 字体时，可用公共字体 CDN（如 `https://fonts.googleapis.com/css2?family=...`）或把字体文件放到 `assets/fonts/` 自托管。每个 `font-family` 都要带完整的系统字体 fallback 栈，字体加载失败时页面仍然成立。

## 三、自检脚本

| 工具 | 何时用 |
| --- | --- |
| [`shot.py`](scripts/shot.py) | 仅用于排查修复语法报错、控制台报错或页面白屏崩坏等 critical 级错误（用法见 `python <SKILL_DIR>/scripts/shot.py --help`；无 `python` 时改用 `python3`）；**无 critical 错误即直接交付，禁止为调整留白、对齐、字号或视觉细节反复截图打磨** |

## 四、工作流程

1. 先明确用途、受众、信息层级与交互需求；有多页/多视图时先列出视图清单。
2. 直接编写单文件 `.html`（大文件可分段写入：先写骨架与样式，再追加脚本）。
3. 有语法错误或白屏风险时用 `shot.py` 做一次 critical 级自检；无问题直接交付。
4. 在回复中说明产物路径、包含哪些视图/交互，以及如何使用（双击用浏览器打开）。

===== 全文完 =====
---
name: sheet
version: 4.4.0-standalone
description: "本地表格全场景（Excel/CSV）：创建、读写、分析、计算、财务建模、语义处理、可视化与美化。若用户上传或指向 .xlsx/.xls/.csv 文件，或要求任何表格操作，必须加载本技能。"
metadata:
  requires:
    bins: ["python"]
---

> ⚠️ **强制前置条件**：本文档为独立版主入口，指令与约束分散在各节及 references 中。动手前必须读到末行「全文完」；被截断就调整 `offset` 续读。

# 表格全场景处理技能（sheet · 独立版）

> **独立版说明**：本版从豆包内置 `sheet` 技能（v4.4.0）提取，**只保留可在本地运行的 Excel/CSV 引擎**（`openpyxl` + `scripts/excel_*.py` 与本地参考文档）。原版的飞书在线表格引擎（`lark-cli sheets` 协议文档、在线发布 `excel_publish.py`、Canvas 实时编辑、在线默认交付）已移除。需在线表格协作时请另接对应服务。

覆盖本地 Excel 与 CSV。**本技能不负责获取外部信息**（标准值、行情、法规参数），所需外部字段先用已授权来源取得，保留口径、单位与缺失原因，不把缺失值补 0；来源受阻时说明限制。

## 0. 先确定模式，再读业务参考文档

按本轮完整需求分流，必要时先读数据；续轮可复用已加载规则，模式或动作变化时补读。

1. **标准模式**：编辑已有工作簿、模板或前轮产物（含同簿新增结果页、另存副本；仅参考原表建独立新作品除外）；多源异构合并或非结构化文本提取；复核/校验/审计/验收；统计推断、回测、跨期模拟、多指标时序风险或先估计再预测；外部事实核查、开放式语义判断、口径推断、异常溯源、全面勾稽或影响不明删改。规则明确、公式已给定、改动少也不降级。
2. **速度优先**：排除标准模式后，同时满足下表三项即选速度优先（信息不足先读必要数据，仍不明则标准模式；职业、金融字段、格式、表数与步骤数不单独决定模式）：

| 条件 | 判断标准 |
| --- | --- |
| 口径明确 | 输入结构、字段、口径、范围及重复/未匹配处置已明确，不自行补设业务口径 |
| 计算直接 | 独立新产物中的逐行公式/公式串联、固定键关联、给定分组/分箱汇总、同构数据合并或常规图表 |
| 覆盖直观 | 一组代表性记录即可覆盖各规则与受影响子表的关键值、公式及数据范围 |

**速度优先立即读 [mode-speed-first.md](references/mode-speed-first.md)**：按该文档执行，不叠加标准必读，后续轮次重判。保护、授权与交付不变。

## 一、通用流程

**定位文件 → 选入口 → 执行 → 交付**。用户明确要求仅本地处理时不联网、不上传。

**最小处理**：

- **最小触碰**：复用已有数据；未点名子表时仅处理目标工作表，隐藏表与非目标页原样不动；局部回填只改授权格，不刷非目标样式、不覆写非目标原值/文本类型与公式列（不擅包 `IFERROR`）、不在授权区外加辅助列；新增关联列写指定或预留列（无指定且允许扩列时紧邻基准列，不破原引用），不删空行、不覆盖分页占位行；点名多文件逐一处理。
- **保真合并与匹配**：多表合并取全部源表有效字段并集（不按首表截断，右侧有效额外列不截丢）；汇总排除含纵向 `SUM/SUBTOTAL` 或标识列全空仅数值的表尾/分组汇总行（不误删含行内计算的正常明细）；表头、附注与批注中的例外条款编入计算；精确匹配区分版本/型号尾缀，精确同名命中优先于近似/带修饰变体及表内历史参考列，无命中留空（不跨版本代填）；清洗仅用于比对，回填保留前导符号（`/`、`-`、`0`、空格）与内部空格。
- **公式与数字格式**：派生值与分组汇总默认写公式覆盖完整目标区与模板公式列（引用源格，无命中/空输入由公式分支返空或 0，仅业务/模板明确要求时保留物理空白；禁硬编码 Python 算值或行级常量，不只在合计行写 `SUM`）；说明列禁裸 `=` 开头（加前缀或文本态防 `#NAME?`/`#N/A`）；数值列缺失/无数据默认留空（不把缺失占位改写为 `0`），真实零值写数值 `0`（可用格式显 `-`），禁写 `—`/`N/A` 文本；日期、百分比与小数列显式设 `number_format`（不留 `General`），长编号（≥15位）文本态设 `@`。不额外自检，纯文件操作不打开重存。

### 1. 运行环境

本版面向本地文件运行：输入是本地 `.xlsx` / `.xls` / `.csv`，产物是本地文件。Windows 平台必须完整读取 [`references/ref-windows-compat.md`](references/ref-windows-compat.md)（PowerShell 语法、编码、路径约定）。

### 2. 引擎：本地 Excel 引擎

- **附件读取**：`.xlsx` 直接用 `openpyxl`，`.xls` 用 `xlrd` 或 `pandas.read_excel(engine='xlrd')`，不预读文件头；仅当库按扩展名拒绝时看前 4 字节：`PK\x03\x04` 复制为 `.xlsx` 后用 `openpyxl` 读取，`\xd0\xcf\x11\xe0` 用 `xlrd`。只读用 `openpyxl.load_workbook(path, read_only=True, data_only=False)`，尺寸不明先 `ws.reset_dimensions()`，一次 `iter_rows` 后 `close()`；超大表用 `python scripts/excel_read_rows.py ./source.xlsx --sheet '明细' --columns A:F --output-path ./rows.ndjson`，结构不明用 `python scripts/excel_preview_rows.py ./source.xlsx --rows 5 --max-columns 40 --max-chars 8000`。编辑直接用下表加载器，缺包用同一解释器安装（`python -m pip install ...`）。
- **图表/透视/条件格式**：要求图表、透视表、条件格式时用 `openpyxl` 建原生对象（`openpyxl.chart` 等），不以公式表或 `matplotlib` 等静态图片替代；已有对象复用。
- **Excel 主题与视觉组件（标准模式按需启用）**：用户指定配色与既有模板优先；标准模式新建表**默认不调用 `Book` 视觉组件**，按 `references/ref-excel-visual-standards.md` 简洁建表，不擅自加总览页、KPI 卡或图表。**仅当用户明确要求美观 / 美化 / 设计感 / 看板 / 仪表盘 / 可视化展示 / 汇报级模板，或明确要 KPI、月历、甘特图组件时**，才读 `references/ref-excel-components.md` 并从 `Book` 起步（既有 `.xlsx` 加展示页用 `Book.open(path)`；财务用 `financial`；单行 KPI 3–4 张，示例见 `scripts/excel_designer_example.py`）。速度优先按 `references/mode-speed-first.md`。
- **按修改类型选入口**：已有结构内仅改值、改公式、清洗或追加记录时免读组件；编辑沿用原簿，不新建空簿复刻，只补内容保留原样式，结构/样式不走内容补丁器。新增区表头、值、公式及格式共用字段映射，不手改 XML 或为调用脚本重复取数。
- `scripts/` 相对已加载的技能目录；自写脚本把技能根目录加入 `sys.path` 后导入 `scripts.*`，不安装同名包。业务文件用工作目录相对路径，示例见 `references/guide-data-processing.md`。

| 当前操作与适用范围 | 可直接调用的入口 | 动手前读 |
| --- | --- | --- |
| 原簿新增结果页或改结构/样式 | `from scripts.excel_load_workbook import load_workbook; wb = load_workbook('./source.xlsx')`，用 `wb.create_sheet(...)` 追加分析页，原页及全部记录保留；只改授权范围，不从空簿重建；明细区已有筛选且扩行/扩列时同步扩 `ws.auto_filter.ref`（不含表外备注/合计） | `references/guide-execution-flow.md`；改样式再读视觉规范 |
| 原 xlsx 布局/样式不变，只补值、普通公式或原文片段；特殊对象除外 | `python scripts/excel_apply_edits.py --source ./before.xlsx --output ./output.xlsx --changes ./changes.json --scope '明细!D2:D20'`；精确普通值关联用 `--lookup ./lookup.json` **替代** `--changes`（非清洗/聚合/动态联动） | `references/guide-excel-content-edit.md` |
| 从零新建字段表，分块有收益；不用于已有表/模板 | `python scripts/excel_build_workbook.py --spec ./book.json --output ./report.xlsx`；小表、已有 CSV/DataFrame/流式链沿用原方法 | 仅实际调用本脚本时读 `references/guide-excel-build.md` |
| 异构字段/完整匹配候选，无等价实现 | `from scripts.sheet_data import MappedTable, UniqueLookup`；追加用 `table.write_rows(worksheet, start_row=start_row, column_map=target_columns)`；`match.value` 取唯一值，`match.project(fields)` 列全 | `references/guide-data-processing.md` |
| 固定利率、等间隔期末还款，无等价实现；其他合同不适用 | `from scripts.loan_schedule import write_schedule`；`write_schedule(calc_ws, principal="'输入'!$B$2", rate="'输入'!$B$3", periods="'输入'!$B$4", method="annuity", capacity=60, start_row=2, digits=None)` | `references/ref-financial-modeling-standards.md` |
| 需计算值、用户核验或定位计算异常（不拆表重算、调版式不重算） | `python scripts/excel_recalculate.py ./output.xlsx --read-range '汇总!B2:D6'`（多区合并单次，≤16 区/1000 格） | 仅调用时读 `references/guide-excel-calculation.md` |
| 转换/预览：用户要求、后续依赖或已知具体版式异常 | `python scripts/excel_lo_convert.py ./output.xlsx pdf --outdir ./preview` | `references/ref-excel-visual-standards.md`；重复 CSV/XLSX 转换读 `references/guide-excel-calculation.md` |

**LibreOffice 只走随包脚本且尽量少调**：不直跑 `soffice`/`libreoffice`/`unoconv`、不预跑 `which soffice` 探查或清进程。仅在用户要求格式转换 / 预览、后续依赖转换结果或已知具体版式异常时转换；未触发上述条件时不主动渲染 PNG / PDF 预览。改完按需单次重算，不反复改格重算、不删 `.sheet-calculated` 缓存、纯版式不重算、不循环逐表调 `excel_lo_convert.py png`；按回执 `status`/`action` 恢复，可选预览超时停该分支。缺 LibreOffice 不安装，**严禁改用其他引擎（Excel App、Excel COM/`win32com`/`xlwings`、WPS、Numbers/AppleScript、Python 公式库 `formulas`/`xlcalculator`/`pycel`、HTML/浏览器截图）**，说明未完成项并继续原交付。

另附 `excel_chart_layout_info.py`（读布局）与 `excel_chart_export_pdf.py`（单图导 PDF），用法见 `references/ref-excel-components.md`。

### 3. 交付契约

- **产物载体**：直接交付本地 `.xlsx`（或用户指定的 `.csv` 等）文件；用户要求什么格式就交什么格式，不擅自改格式、不双交。
- **文件名与路径**：沿用用户指定的名称；工作簿标题去掉扩展名，附件保留全名，`/` 换成 `-`；已有表不因此改名。产物写到任务工作目录，在回复中给出绝对路径。
- **按需求交付**：用户要求表格、明细清单、榜单文件、计算过程或可联动模型，或基于上传表格做多表比对、跨表交集/差异名单、多维汇总/分组极值统计、全表概率/排名对比、相关性/趋势或归因分析、或需附图表的分析报告（且未明确只要文字或指定其他非表格文档）时，复用已有取数与计算结果生成所需产物并将汇总数据表与所需原生图表落入表格产物，结论写入对应结果区。正文摘要、Markdown 或静态截图不能代替产物，不为制表重复计算或增加未要求的字段。正文关键数值直接复用表内最终结果；明确仅由文件承载时不额外输出文字表。仅当用户只做简短事实查询、口径解释或文字建议，或明确只要文字时不额外制表。仅请求分析不等于授权修改原表。
- **交付范围**：默认只交用户要求的最终产物；构建脚本和临时预览仅在用户明确要求时提供。
- **交付答复**：依据执行回执说明已完成的操作、产物位置及未完成项，不声称做过未执行的校验。

### 4. 开工纪律（执行期）

**只恢复失败部分**：同一输出单写入者；同源取数与连续加工沿用同一处理链，不因子表或阶段不同重复委派。独立的脚本局部修改可同次合并提交，终态失败只恢复当前阶段，见 `references/guide-execution-flow.md`。

**模板与时间参数**：集中设置输入参数；新建含时间模板且未指定固定期间时，提供可编辑起始日期/年份/周期并注明初值，派生数值、日期、标题、汇总、图表与条件格式均用公式联动。

**语义与来源**：处理完整记录，保留原文、身份键、期间、单位及来源，不把推断写成事实。提取回填原串，用原始偏移连续切片，不删字拼接；翻译/改写保留原意（不改删标点、迁入已有列对齐前缀）。匹配冲突不取首条，同实体连续先归一化归组（原文不变）再排组内；等级排序优先用给定序/编码，按称谓匹配时先识别带修饰词的完整称谓再判主词，顺序不明保留原序；真实 0 与缺失分开。详规则读 `references/guide-data-processing.md`。

**新建总览或摘要页含指标卡时，指标卡置于标题与期间口径后、子表导航与长说明前**（用户指定顺序和既有模板优先）。

**图表标签（通用）**：折线图及组合图折线系列默认关逐点标签，仅用户要求时开启；末点、峰值等单点可按需单设。

**图表/透视/条件格式**：按用户要求建原生对象；不满足于静态图片或公式表。条件格式用于随数据变化自动更新的着色，固定着色用于用户点名的静态单元格。

## 二、标准模式动手前必读的 References

**标准模式先读当前动作命中的所有 reference；速度优先按 `references/mode-speed-first.md`，不叠加强制预读**。Windows 平台先读 `references/ref-windows-compat.md`。

| 动作触发条件 | 动手前读 |
| --- | --- |
| 读取/处理已有表内容（非纯文件操作） | `references/guide-execution-flow.md`；保留原表，未指定结果位置写新页；追加不丢旧行，指定就地改时按授权 |
| 财务/金融数据整理、建模或分析（含营收/成本/利润/损益/现金流/折旧/资产负债/预算/税务/薪酬/贷款/债券/利率/投资/估值/DCF/LBO/EBITDA/IRR/NPV/三表） | `references/ref-financial-modeling-standards.md`；公式生成先按生效时点、资格/豁免分支，再应用费率与滚动余额；派生指标不因历史期而留空 |
| 需处理语义/来源歧义、匹配冲突、异构字段映射或模型分块写入；规则与实现已明确时不触发 | `references/guide-data-processing.md`；规则明确的填值、求和、排序等直接复用现有链路，不追加阅读或取数 |
| 新建或修改样式、尺寸、合并布局，或制作报表、打印预览；模板只补内容且保留原格式时不触发 | `references/ref-excel-visual-standards.md` |
| 用户明确要求美观 / 美化 / 看板 / 仪表盘 / 展示组件（KPI、月历、甘特图） | `references/ref-excel-components.md`——标题、表格、KPI、导航、月历、图表与甘特图组件 |
| 多表进销存 / 出入库联动台账或库存模板（简单登记表免读） | `references/ref-scene-ledger-inventory.md` |
| 日历、预约或学习计划 | `references/ref-scene-calendar-plan.md` |
| 生产进度、工程报价、施工或人员/机械计划 | `references/ref-scene-project-resources.md` |
| 排行、占比、统计、回归、聚类、时序或其他数据建模 | `references/ref-data-analysis.md` |

## 六、参考文档地图

| 文件 | 说明 |
| --- | --- |
| `references/mode-speed-first.md` | 速度优先模式执行规范 |
| `references/guide-execution-flow.md` | 执行流程与失败恢复 |
| `references/guide-excel-build.md` / `guide-excel-content-edit.md` / `guide-excel-calculation.md` | 建表 / 内容编辑 / 重算脚本用法 |
| `references/guide-data-processing.md` | 数据语义处理与匹配规则 |
| `references/ref-excel-components.md` / `ref-excel-visual-standards.md` / `ref-financial-modeling-standards.md` | 视觉组件、表格视觉规范、财务建模规范 |
| `references/ref-data-analysis.md` / `ref-scene-*.md` | 数据分析、场景模板 |
| `references/ref-windows-compat.md` | Windows 平台命令与编码约束 |
| `scripts/excel_*.py`、`scripts/sheet_data.py`、`scripts/loan_schedule.py` 等 | 本地 Excel 处理入口（见上表） |
| `assets/` | 图标等设计素材 |

===== 全文完 =====
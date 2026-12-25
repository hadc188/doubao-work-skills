# 按需计算取值（本地 Excel 引擎 · 独立版）

> 从豆包内置 `sheet` 技能提取，移除了原版文件末尾的在线发布脚本（`excel_publish.py` 导入/发布/回执）相关章节，保留全部本地重算与取值规范。

后续操作需要公式计算值、用户要求核验计算结果或需定位已知计算异常时，用独立副本重算；**尽量减少 LibreOffice 调用次数**——不预先执行 `which soffice/libreoffice` 或 `ls scripts/` 探查环境（缺引擎由脚本退出码 4 统一回报）；全部公式与版式改完后再按需单次调用，同轮涉及多张子表时将全部所需区域用多个 `--read-range`（上限 16 区 / 1000 格）合并为**单次**调用，不按子表拆跑多次。正在使用内容补丁器（`excel_apply_edits.py`）时同次传这些区域即可，严禁先单独跑 `excel_recalculate.py` 再重复取数，也不另用 calculator / Python 重复计算。禁止为测试“公式联动”复制临时工作簿改假设格反复重算，禁止 `rm -rf .sheet-calculated` 破坏缓存；仅首次出现 `error_cells` 或明确数值异常修复公式后再重算一次。写入公式、调整版式（列宽/行高/字体/配色）或缓存为空本身不触发重算。解析脚本 JSON 回执先检查 `status` / `exit_code`，非成功或未传 `--read-range` 时不直接索引 `receipt['ranges']`。

本地生成过程中只为下一步确需的值触发重算，不在每次修改或排版微调后重算，不循环逐表调用 `excel_lo_convert.py png --sheet ...` 串行启多次 LibreOffice（确需多表预览时单次转整簿 PDF 或仅转已知异常页）。回执 `exit_code` 与进程退出码一致：成功后直接消费 `ranges`，缺其它必要值时只读 `output`；读取失败不重算。非零回执的 `action` 指向失败阶段，`retry_without_change=false` 表示未改变输入或相关运行条件时不原样重跑，不表示修改输入后的正常重算被禁用。直接执行或保存 stdout/stderr，不用 `2>&1 | tail` 掩盖状态；回执不要求额外取数核验。

**缺少 LibreOffice 时不下载安装引擎，明文禁止改用其他引擎**：`excel_recalculate.py` 退出 4 表示缺少引擎；`excel_lo_convert.py` 退出 4 还可能表示导出格式不可用。相应操作未完成，不反复重跑；可选预览直接跳过。本地工作簿因缺少 LibreOffice 无法重算或转换时，直接说明依赖该能力的部分未完成，**严禁改用任何其他引擎进行公式计算、格式转换或视觉校验（包括 Excel App、Excel COM / `win32com` / `pywin32` / `xlwings` / `New-Object -ComObject Excel.Application`、WPS、Numbers / AppleScript、Python 公式计算库如 `formulas`/`xlcalculator`/`pycel`，以及 HTML 镜像或浏览器截图链路）**。仅导出格式不支持时，可用已有可用能力完成或说明限制。缺少引擎或导出格式不改变保存与交付契约，不用 HTML / 图片替代表格，也不用 `| tail` 掩盖退出状态。

```bash
python scripts/excel_recalculate.py ./output.xlsx --read-range '汇总!B2:D6'
```

例如同时需要明细与汇总时用 `python scripts/excel_recalculate.py ./output.xlsx --read-range '明细!D2:E6' --read-range '汇总!B2:B4'`，不要分别启动两次。所需格即使相距很远也按每表一次稀疏扫描读取，不构建包含所有中间空格的大矩形。

`--read-range` 可重复，最多 16 个有界区域、合计 1000 格；`ranges[].values` 保留数字 / 文本 / 布尔 / 空值类型，日期时间为 ISO 文本，公式错误按原值返回并列于该区域的 `error_cells`。未指定时不额外读表。退出 5 且 `status=recalculated, read_status=failed` 表示重算成功但范围读取失败，保留并读取回执 `output`，不因此重算；范围名取实际子表名，不猜默认 sheet。

重算默认安全复用：首次调用、输入变化或回执不可复用时会自动重算，无需加 `--fresh`。省略 `--output` 时在源旁 `.sheet-calculated/` 管理副本，重算自动选新路径、不覆盖旧文件。后续取值使用回执 `output`，无需换名重试。同一 xlsx 输入重复转 CSV/XLSX 可显式开启复用，PDF/PNG 始终重新渲染：

```bash
python scripts/excel_lo_convert.py ./output.xlsx csv --outdir ./converted --reuse
```

仅在明确需要绕过已有复用结果（如排查旧回执）时使用 `--fresh`；它不是“第一次算”或“输入改过”的标记，`--output` 仍可省略：

```bash
python scripts/excel_recalculate.py ./output.xlsx --fresh
```

仅自包含 `.xlsx` 的输入、参数、引擎运行库 / 注册配置、区域 / 时区设置与已有输出内容匹配回执时复用，返回 `cached=true, cache_reason=hit, attempts=0`；否则 `cached=false` 与具体原因说明未启用、内容变化、布局不支持、加载配置受限或扫描失败。易变 / 未知函数、外部依赖、特殊公式对象或指纹不可靠时不复用，输出路径可用时正常执行。重算显式 `--output` 或 CSV/XLSX 转换开启 `--reuse` 时，已有输出不匹配回执则拒绝覆盖；重算可省略 `--output` 改用管理副本，转换改用新 `--outdir`。重算的 `--reuse` 与 `--fresh` 互斥；PDF/PNG 始终重新渲染。删除隐藏回执不能绕过已有输出保护。

依赖计算值的 Python 处理直接消费成功回执；跨工具步骤需复用时保存这份回执，后续读它而不是重新调用重算，不用 `| tail` 隐藏退出状态：

```python
import json
import subprocess
import sys
from pathlib import Path

workbook_path = './output.xlsx'
receipt = json.loads(subprocess.run(
    [sys.executable, 'scripts/excel_recalculate.py', workbook_path,
     '--read-range', '明细!D2'],
    check=True, capture_output=True, text=True).stdout)
Path('calculated.json').write_text(json.dumps(receipt, ensure_ascii=False), encoding='utf-8')
calculated_value = receipt['ranges'][0]['values'][0][0]
```

`receipt.output` 的角色是 `values_only`，仅供取值，可能改变格式；不用于后续编辑或交付，也不覆盖原件。后续编辑使用本轮保存的 `workbook_path`，交付时给出最终产物文件路径。仅改原布局内容时按 `references/guide-excel-content-edit.md` 处理，无可用引擎时说明受影响部分未完成。

**后续步骤沿用同一回执**：源内容未变时，先复用 `ranges` 中已有值；确需其他范围时，从保存的回执取得准确的 `output` 并一次只读加载，保留 `.sheet-calculated` 及隐藏回执供本任务后续使用。源确实变化后再重算并绑定新回执；不靠目录排序猜输出，交付只选择交付文件，不以清空工作目录作为交付步骤。

===== 全文完 =====
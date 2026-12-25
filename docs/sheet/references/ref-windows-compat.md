# Windows 兼容性（独立版）

用于运行环境判定为 Windows 的会话，表明当前设备是 Windows。Windows 上需要用 PowerShell 替换 Bash 工具调用，本 Skill 默认的 bash 示例（`jq --rawfile`、`--data "$(...)"`、`&&` 组合、`--output C:\...`、`ls -la`、`$PID` 等）会直接失败，故需要替换成其他命令来执行。macOS / Linux 不受本文件约束。

## 硬规则
1. **避免 shell 命令链与重复决策**：禁止依赖 `&&` / `||` / Bash heredoc / `$(...)` / `<<<`；已知依赖的加工放进一个 `.py`，一次 PowerShell 执行。每个子命令用 `subprocess.run([...], check=True)` 保留错误，前一步失败就停止；依赖新结果或授权的操作仍分开。
2. **脚本文件参数使用相对路径**：部分 CLI 的 `--file` / `--output-path` / `--image` 只接受当前工作目录内的相对路径（如 `./xxx`），传 `C:\...` 这类绝对路径会被拒。开工第一步 `cd` 到任务目录，之后一律 `./xxx`。
3. **禁止在命令行内联 JSON**：PowerShell 对引号和转义符的处理与 Bash 不同，内联 JSON 的引号可能被剥离、参数被拆散，导致 `invalid JSON` 或 `unrecognized arguments`。必须先用文件写入工具（如 Write；或 Python `open(..., encoding='utf-8')`）保存 UTF-8 JSON 文件，再通过支持文件参数的选项传入（如 `--changes "@./changes.json"`，`@文件` 须加双引号）；相对路径以命令当前工作目录为基准。
4. **不假设 Unix 工具存在**：PowerShell 不支持 `jq` / `wget` / `unzip` / `sed` / `awk` / `pdftotext` / `base64` / `file` / `head` / `tail` / `grep` / `which` 这些 Unix 命令。
5. **同名指令的不同含义**：PowerShell 中 `curl` 是 `Invoke-WebRequest` 的别名，`ls` / `dir` 是 `Get-ChildItem` 的别名，参数与 Unix 不同。
6. **按进程退出码与业务回执判断结果**：stderr 同时承载错误、进度和警告，PowerShell 的 `NativeCommandError` 不单独证明 CLI 业务失败。需要准确结果时，分别保留进程退出码、stdout 和 stderr，不合流解析；退出 0 但 stdout 缺失属于回执未取得，先读取原任务输出或已有文件确认结果，不为拿输出连续编写探测脚本或重新创建表格。
7. **`python -c "..."` 里禁止出现 `\"`、`'''` 内含 `"`、`"""` 或任何双引号相关的转义**：凡是脚本里要用双引号的场景，一律 Write 到 `.py` 文件后 `python xxx.py`。
8. **不使用 PowerShell 自动变量作赋值目标**：`$PID / $HOME / $PWD / $args / $input / $error / $host / $true / $false / $null`，改用带前缀的命名。
9. **文件读写走工具本身或 Python**：不要用 `>` / `Out-File` / `Get-Content ... | ... -` ——PowerShell 5 默认非 UTF-8、加 BOM、走 stdin 时非 ASCII 字节会被重编码。让脚本用 `--output-path` / `--file`，让 Python 用 `open(..., encoding='utf-8')`。
10. **`python3` 调不通时改用 `python`**：Windows 上 `python3` 这个名字不一定存在。正文里以 `python3` 开头的脚本命令先按原样执行；报「找不到命令」时换成 `python` 重跑，路径与参数不变。
11. **安装依赖使用 `python -m pip install <包名>`**：使用与运行脚本相同的 Python 解释器，不直接调用 `pip`。
12. **缺少 LibreOffice 时严禁调用 Excel App / COM / WPS 等替代引擎**：本地无 LibreOffice 导致 `excel_recalculate.py` 或 `excel_lo_convert.py` 返回缺引擎（退出码 4）时，**严禁**通过 `New-Object -ComObject Excel.Application`、`win32com` / `pywin32`、`xlwings`、WPS、Python 公式计算库（`formulas`/`xlcalculator`/`pycel`）或浏览器/HTML 截图替代做重算、导出或视觉校验，也不下载安装引擎；说明依赖重算/转换的部分未完成，并继续保存与交付流程。

## 禁用命令 → 兼容替代

### shell 组合

| 禁用 | 症状 | ✅ 替代 |
|---|---|---|
| `cmd1 && cmd2` | 部分终端不支持或无法可靠保留错误 | 已知依赖落成 `process.py`，其中用 `subprocess.run([...], check=True)` 顺序调用，再 `python ./process.py`；需新结果再决定的步骤分开 |
| `<<'EOF' ... EOF` / `<<<` | PowerShell 不支持 Bash 的 heredoc 写法 | 先 Write 到文件（`.py` / `.json`）再引用 |
| `"$(cmd)"` / `` `cmd` `` | PowerShell 的 `$(...)` 是表达式插值，非命令替换 | 让 Python 跑外部命令，shell 层只做一件事 |
| `cmd 2>&1 \| Select-Object -Last 5` | native stderr 被 PowerShell 视为 error-record，`2>&1` 语义不同 | 直接跑命令；截断输出用 Python 读末几行 |
| `mkdir -p dir` | PowerShell 5 的 `mkdir` 不支持 `-p` | `python -c "import pathlib; pathlib.Path('dir').mkdir(parents=True, exist_ok=True)"` |
| `ls -la <path>` | `Get-ChildItem: A parameter cannot be found that matches parameter name 'la'` | 用文件读取工具；或 Python `os.path.exists` / `os.path.getsize` |

### Unix-only 工具

| 禁用 | ✅ 替代 |
|---|---|
| `jq ...` | 写一段 `build_payload.py` 用 `json.dump(..., ensure_ascii=False)` 生成文件，再通过 `@./payload.json` 传入 |
| `wget URL -O file` | `python -c "import urllib.request; urllib.request.urlretrieve('URL','file')"` |
| `curl -L -o file URL` | 同上；或显式 `curl.exe -L -o file URL`（`.exe` 后缀绕过 PowerShell 别名） |
| `unzip file.zip` | `python -c "import zipfile; zipfile.ZipFile('file.zip').extractall('.')"` |
| `sed -i` / `awk` | Python `re.sub` / 处理逻辑 |
| `pdftotext file.pdf -` | `python -c "import fitz; print(''.join(p.get_text() for p in fitz.open('file.pdf')))"` |
| `base64 -d` | `python -c "import base64,sys; sys.stdout.buffer.write(base64.b64decode(sys.stdin.read()))"` |

### 编码 / BOM / CRLF

| 禁用 | 症状 | ✅ 替代 |
|---|---|---|
| `'{"k":"v"}' \| Out-File params.json` | Out-File 默认 UTF-16 LE + BOM，下游 JSON 解析失败 | 用 Write 工具生成；或 `python -c "import json; json.dump({'k':'v'}, open('params.json','w',encoding='utf-8'), ensure_ascii=False)"` |
| shell 重定向 `> out.xlsx` | PowerShell 5 默认 UTF-16 LE + BOM | 让工具自己写文件（`--output-path "./out.xlsx"`），或 Python 写 |

### 中文与 JSON 参数

| 禁用 | 症状 | ✅ 替代 |
|---|---|---|
| `--options '["待制作","测试中"]'`（命令行内联中文 JSON） | `invalid JSON: invalid character '待' looking for beginning of value` | Write 成 UTF-8 文件后 `--options "@./options.json"`；多个 payload 参数各写一个文件 |
| `Get-Content file.json -Raw \| 工具 ... -` | 中文 UTF-8 字节被 PowerShell 管道重编码 | 改 `@./file.json` 文件参数 |

===== 全文完（共 52 行）=====
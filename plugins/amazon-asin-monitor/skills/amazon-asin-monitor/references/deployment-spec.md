# Deployment Spec

## Root Paths

- Main root: `D:\Codex`
- Main script: `D:\Codex\amazon_frontend_check.py`
- Guard script: `D:\Codex\install_amazon_asin_monitor_task.ps1`

Windows Task Scheduler is forbidden for this workflow. The guard script must not call `schtasks.exe`.

## Desktop Input Discovery

Every run scans:

- `C:\Users\111\Desktop`
- `D:\桌面`

Input filename format:

`<项目名称>-ASIN检查基础信息.xlsx`

Example:

`A23饮水机-ASIN检查基础信息.xlsx`

Extract `<项目名称>` as the project name.

## Project Directory Rules

For each project, create exactly these first-level directories:

- `1_输入需求信息`
- `2_输出信息`
- `3_系统运行缓存`

Move newly discovered desktop input workbooks into:

`D:\Codex\<项目名称>\1_输入需求信息`

Daily runs must continue scanning existing project directories even when no new desktop workbook exists.

## Input Workbook Rules

Preferred sheet:

`ASIN清单`

Fallback:

First sheet.

Common columns:

- `父ASIN`
- `子ASIN`
- `子SKU`
- `父ASIN网址`
- `子ASIN网址`
- `是否启用检查`
- `备注`

Enabled values:

- `是`
- `Y`
- `yes`
- `1`
- `True`
- empty value defaults to enabled

If URL is missing, compose:

`https://www.amazon.com/dp/<子ASIN>`

## Output Workbooks

All human-readable results go only to:

`D:\Codex\<项目名称>\2_输出信息`

Workbook A:

`ASIN检查总表.xlsx`

Rules:

- First sheet is the latest exception summary.
- Latest exception sheet name: `YYYY-MM-DD异常汇总`
- Delete old exception summary sheets before writing the newest one.
- Daily detail sheet: `YYYY-MM-DD`
- Same-day reruns append suffixes: `YYYY-MM-DD-1`, `YYYY-MM-DD-2`, `YYYY-MM-DD-3`

Workbook B:

`ASIN异常汇总表.xlsx`

Rules:

- Every run creates a new exception history sheet.
- Sheet naming follows the same unique date/suffix rule.

If Excel is open and save raises `PermissionError`, save as:

`ASIN检查总表_updated_<timestamp>.xlsx`

or:

`ASIN异常汇总表_updated_<timestamp>.xlsx`

and report the updated path.

## Codex Scheduling

Use Codex scheduled automation, not Windows Task Scheduler.

Recommended automation:

- Name: `Amazon ASIN Frontend Monitor 0800`
- Daily trigger: 08:00 Asia/Shanghai
- Command behavior: run `python D:\Codex\amazon_frontend_check.py`
- After each run, read `D:\Codex\last_run_summary.json` when available.

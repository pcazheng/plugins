---
name: amazon-asin-monitor
description: Deploy, run, schedule, or audit the Amazon ASIN frontend daily monitor. Use when the user asks for 亚马逊 ASIN 巡检, ASIN 前台监控, Buy Box/购物车监控, ASIN Excel reports, PDCA check rules, Codex scheduled ASIN checks, or to 封装/更新/运行 this workflow.
---

# Amazon ASIN Monitor

This skill packages the command workflow for the Amazon ASIN frontend daily monitor.

## When To Use

Use this skill when the user wants to:

- Deploy or update the local monitor at `D:\Codex\amazon_frontend_check.py`.
- Run the current ASIN frontend inspection manually.
- Create or update the Codex scheduled automation for daily 08:00 Asia/Shanghai runs.
- Audit output workbooks, embedded screenshots, Buy Box logic, breadcrumbs, rankings, prices, and baselines.
- Convert updated PDCA feedback into a new monitor script revision.

## Required References

Before acting, read:

- `references/deployment-spec.md`
- `references/check-rules.md`

## Command Name

Use the user-facing command name:

`amazon-asin-monitor`

Suggested invocation examples:

- `使用 amazon-asin-monitor 部署新版 ASIN 巡检系统`
- `使用 amazon-asin-monitor 运行今天的 ASIN 检查`
- `使用 amazon-asin-monitor 检查当前脚本是否满足新版需求`

## Execution Rules

- Prefer implementing or running real scripts over prose-only instructions.
- Use Python + Playwright + openpyxl + Pillow for the monitor code.
- Use Windows paths exactly as defined in the deployment spec unless the user explicitly changes them.
- Do not silently keep old `D:\项目检查表` behavior when the latest requirements require `D:\Codex`.
- Do not create or register Windows Task Scheduler tasks for this monitor. Scheduling must use Codex automation.
- If writing outside the current workspace, request escalation with a concise reason.
- If creating or updating the scheduled run, use the Codex `automation_update` tool.
- After deployment or run, final replies must include the verifiable output fields listed in `check-rules.md`.

## Packaged Files

This plugin includes deployable files under `scripts/`:

- `scripts/amazon_frontend_check.py`
- `scripts/install_amazon_asin_monitor_task.ps1`
- `scripts/README.md`

The PowerShell file is a guard script that explains Windows Task Scheduler is disabled for this workflow.

## Implementation Shape

The deployed monitor is a single maintainable Windows script:

- Main script: `D:\Codex\amazon_frontend_check.py`
- Guard script: `D:\Codex\install_amazon_asin_monitor_task.ps1`
- Project folders discovered from desktop input files:
  - `D:\Codex\<项目名称>\1_输入需求信息`
  - `D:\Codex\<项目名称>\2_输出信息`
  - `D:\Codex\<项目名称>\3_系统运行缓存`

## Codex Automation

Use a Codex cron automation instead of Windows Task Scheduler:

- Name: `Amazon ASIN Frontend Monitor 0800`
- Automation id suggestion: `amazon-asin-frontend-monitor-0800`
- Timezone: `Asia/Shanghai`
- Daily trigger: 08:00
- Prompt should run `python D:\Codex\amazon_frontend_check.py`, then read `D:\Codex\last_run_summary.json` when present and report key outputs.

## PDCA Mapping

- Plan: clarify updated requirements, update script and check rules when needed, then generate deployable code.
- Do: run scripts only; avoid fabricated results.
- Check: validate output workbooks, sheet names, screenshots, Buy Box logic, breadcrumb category, ranking source, baseline quality gate, and Codex automation.
- Act: report gaps and propose the next revision when user feedback or run output reveals mismatches.

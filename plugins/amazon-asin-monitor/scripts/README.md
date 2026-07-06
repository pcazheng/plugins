# Amazon ASIN Monitor Scripts

This directory contains the deployable monitor implementation.

- `amazon_frontend_check.py`: main Windows-local monitor script. Deploy to `D:\Codex\amazon_frontend_check.py`.
- `install_amazon_asin_monitor_task.ps1`: guard script. It intentionally does not register Windows Task Scheduler.

Scheduling must be handled by Codex automation, daily at 08:00 Asia/Shanghai.

# pcazheng Codex Plugins

This repository contains shareable Codex plugins.

## Plugins

- `amazon-asin-monitor`: Amazon ASIN frontend daily monitor for Excel-based inspection reports.

## Install

Add this repository as a Codex plugin marketplace, then install:

```powershell
codex plugin marketplace add .
codex plugin add amazon-asin-monitor@pcazheng
```

The ASIN monitor uses Codex scheduled automation. It does not use Windows Task Scheduler.

# Frontier-lab coding harnesses

Comparison of the eleven coding-agent harnesses shipped by frontier model labs, as of 29 November 2026. The workbook is `frontier-lab-harnesses-2026-11-29.xlsx`. Start with the **00 Read me** sheet, then **01 Scorecard**.

`data/github_metrics.json` and `data/registry_downloads.json` are the registry snapshot. `collect_metrics.py` refreshes them from the GitHub, npm, and PyPI APIs. `build_workbook.py` rebuilds the workbook from that snapshot and from the figures transcribed in the script. Every transcribed figure names its source on the **08 Sources** sheet, and anything that was not found is listed on **09 Not collected** rather than filled in.

```bash
python3 collect_metrics.py   # needs the gh CLI and network
python3 build_workbook.py
```

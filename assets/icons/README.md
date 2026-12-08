# PPT Master Icon Assets

The searchable icon catalog is derived from:

- Source: https://github.com/hugohe3/ppt-master
- License: MIT

`raw/` contains the upstream SVG files and is intentionally ignored by Git so the
main repository stays small. Generate it and refresh the compact indexes with:

```powershell
.\.venv\Scripts\python.exe scripts\sync_ppt_master_icons.py
```

`icon_index.json` and `zh_alias_map.json` are committed so tests and deployment
can validate the catalog without storing all 12,000+ source files in Git.

Runtime integration: `core.icon_service` and `core.svg_slot_injector`.

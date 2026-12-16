# Product Sourcing Analysis

Use the operational workflow in [docs/research_workflow.md](docs/research_workflow.md) when the user asks to research products, update sourcing decisions, reconcile inventory, or refresh Excel.

- Default to the operational SQLite workspace and workbook under `.local/`. Keep original evidence, normalized import files, and research notes under `.local/research/`. Keep private data out of Git and external destinations.
- For current marketplace research, use accessible public sources, authorized exports, or evidence the user supplies. Keep observation and sale dates distinct. Record actual sold prices and active asks separately. Never substitute synthetic data or infer missing prices, dates, costs, condition, or sale status.
- If a marketplace blocks access or the evidence lacks a required field, record the specific gap and continue with verified evidence. Ask for the missing listing link, screenshot, copied observation, CSV, or Excel export only when it would resolve the gap.
- Reuse stable IDs from SQLite. Register exact research targets even when no listing has been verified. Import verified records, recompute rankings, and refresh with `python main.py refresh`. Include `--sync` when the user has saved workbook edits and wants them preserved. Keep conflicting or unresolved evidence in the local research notes.
- Report what was imported, which comparisons or offers remain unsupported, the top supported decisions when available, and the workbook path. Never imply an import, source check, or Excel refresh succeeded without verification.

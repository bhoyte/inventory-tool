# inventory-tool

Unified **Inventory Investigation Platform** for Nabis ROC warehouse operations — METRC + InfoPlus discrepancy resolution.

## Quick start

1. Open `index.html` in a browser (Chrome recommended).
2. Drop your InfoPlus / PICC migration workbook (`.xlsx` or `.csv`).
3. Work investigations from the **Needs investigation** queue.
4. Export session JSON to preserve case work between reloads.

## Features

- **Investigate** — queues, priority scoring, filters, pagination, case checklists, findings, audit trail
- **Dashboard** — zone inventory, investigation status, variance charts
- **By Location / By SKU** — grouped views that drill into the investigate table
- **METRC Lineage** — paste package history from METRC to visualize splits and adjustments
- **Physical count** — triangulate floor count vs on-hand vs METRC
- **Re-import diff** — highlights new flags and quantity changes when reloading workbooks
- **Keyboard shortcuts** — `/` search, `j`/`k` navigate, `l` lineage, `c` copy tag, `?` help

## Data

All investigation state is stored in browser `localStorage`. Use **Export session** before clearing browser data or switching machines.

## Source apps

This platform consolidates four iterative HTML prototypes:

- Inventory Forensic Audit
- Investigation Command Center
- METRC Package Lineage Explorer
- Migration Inventory Visualizer

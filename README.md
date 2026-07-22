# inventory-tool

Unified **Inventory Investigation Platform** for Nabis ROC warehouse operations — METRC + InfoPlus discrepancy resolution.

Static web app — no build step. Open `index.html` or run a local server (recommended).

## Quick start

### Option A — local server (recommended)

```bash
git clone https://github.com/bhoyte/inventory-tool.git
cd inventory-tool
npm start
```

Open **http://localhost:8080** in Chrome.

### Option B — open the file directly

Double-click `index.html`. Some browsers restrict file uploads when opened as `file://`; use Option A if imports fail.

### Daily workflow

1. **Add files one at a time** — single CSVs, multiple CSVs, or a full workbook.
2. For each import, choose how it should land (see below).
3. Work investigations from the **Needs investigation** queue.
4. Export session JSON (or an evidence package) to preserve work between reloads.

## Development

| Command | Purpose |
|---------|---------|
| `npm start` | Serve the app at http://localhost:8080 |
| `npm test` | Syntax-check `app.js` |

**Branching:** `main` is the stable branch. Use `cursor/<feature-name>-dcd1` for changes, then open a pull request.

**CI:** GitHub Actions runs `node --check app.js` on every push/PR to `main`.

**Repo hygiene:** Consider enabling [branch protection](https://docs.github.com/repositories/configuring-branches-and-merges-in-your-repository/managing-protected-branches/about-protected-branches) on `main` (require PR reviews, block force-push).

## Deployment

The app is fully static. Options:

- **Local / shared drive:** Copy the repo or run `npm start` on a warehouse machine.
- **GitHub Pages** (if enabled on the repo): Settings → Pages → deploy from `main` / root → visit `https://<user>.github.io/inventory-tool/`.
- **Internal hosting:** Drop `index.html`, `app.js`, and assets on any static file host.

No server-side code or database — all data stays in the browser (`localStorage` + IndexedDB).

## Iterative multi-source import

You do **not** need one monolithic workbook. Build the picture over time:

| Import mode | When to use |
|-------------|-------------|
| **Add as new source tab** | Default for CSVs. InfoPlus export → add. METRC export → add. Stakeholder file → add. Each becomes its own tab. |
| **Merge into existing records** | METRC CSV to fill in compliance qty on rows you already have from InfoPlus. Match by tag, SKU+location, etc. Conflicts are **flagged**, not silently overwritten. |
| **Replace all data** | Fresh start from one full workbook export. |

**Source types** (auto-detected or pick manually):

- InfoPlus / PICC
- METRC export (`Label`, `Quantity`, etc.)
- Migration log
- Stakeholder / other — shows **column mapping** UI for non-standard headers

Use the **All sources** tab to search across every import at once. The sidebar **Data sources** list shows what you've loaded and when.

## Photo evidence

Attach photos to any investigation (bin labels, floor counts, METRC screens):

- **Add photo** in the case detail panel, or drag-and-drop onto the drop zone
- Photos are compressed and stored locally (IndexedDB) — not embedded in CSVs
- Linked to cases and archived with **Impact** wins when you close
- **Evidence package** export (ZIP) includes session + all photos for management or backup
- **Import evidence** to restore on another machine

CSV/XLSX imports remain spreadsheet-only; photos attach to investigation **cases**, not rows in the file.

## Impact & management reporting

Closed investigations are **permanently archived** in the **Impact** tab — separate from live inventory data.

- **Resolved YTD**, **YoY comparison**, monthly trend charts
- **Variance units addressed**, average days to resolve
- **By investigator** and **by issue type** breakdowns
- **Download management report** (plain-text, ready to email)
- **Export wins CSV** for spreadsheets

Wins survive **Clear data** and workbook re-imports. Use **Export session** to back up wins + cases together.

## Leader approval workflow

Investigators **cannot close cases directly**. When your work is complete:

1. Finish the **closure checklist** and **findings** (12+ characters).
2. Click **Submit for approval** — the case moves to **Awaiting approval**.
3. Your leader signs in via the **Leader** button (PIN required) and either **Approves & closes** or **Returns for revision**.

| Role | What you can do |
|------|-----------------|
| **Investigator** | Work cases, submit when eligible, withdraw a pending submission |
| **Leader** | Review submitted cases, approve closure (archives to Impact), or send back |

On first use, the leader sets a shared PIN (stored locally in browser settings). Leader sessions expire after 30 minutes.

## Features

- **Investigate** — queues, priority scoring, filters, pagination, case checklists, findings, leader approval, audit trail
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

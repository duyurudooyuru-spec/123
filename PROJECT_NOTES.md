# Project Notes

## Purpose

This project is a local bill-of-quantities checking and learning tool for construction cost work.

The current goal is not full pricing or enterprise quota costing. The tool first helps compare project BOQ items against measurement standards, find unmatched or suspicious items, and add a light operating judgment layer for quantity changes and expected revenue.

## Current Stack

- Vite
- React
- TypeScript
- Plain CSS
- `lucide-react` for icons
- `xlsx` for temporary client-side Excel parsing
- Local Node API in `server/index.mjs`
- SQLite via Node built-in `node:sqlite`

Local services:

- Frontend: `http://127.0.0.1:5175/`
- API: `http://127.0.0.1:8787`

Commands:

```bash
npm run dev
npm run dev:api
npm run build
```

After a computer restart, this is not a redeploy. The local services only need to be started again.

The easiest startup method is double-clicking:

```text
start-local.command
```

This script starts the local API and Vite frontend, then opens `http://127.0.0.1:5175/`.

## Data Storage

SQLite database path:

```text
data/cost-checker.sqlite
```

The `data/` directory is ignored by git.

Current database tables:

- `collections`: global reference datasets, such as a measurement standard.
- `standard_items`: standard measurement items under one collection.
- `projects`: project records.
- `project_items`: project BOQ records.

The database is now the primary local store for standard collections, project records, project BOQ rows, and the light operating judgment fields. Browser localStorage remains only as a fallback cache. Original files should later be stored in local folders, with file paths recorded in the database.

## Current Business Model

There are two major data areas:

- Global reference library:
  - measurement standards
  - later: quota standards, price information, notes from Obsidian
- Project data:
  - project BOQ
  - matching results
  - later: manual confirmations, notes, operating judgment

Standard library imports should update an existing collection when the collection identity is the same. They should not keep stacking duplicates.

Collection identity should be based on fields like:

- type
- region
- specialty
- standard number
- year

Current exported standard CSV includes identity columns:

- `资料类型`
- `地区`
- `标准号`
- `年份`
- `资料集名称`

Then the item columns:

- `标准编码`
- `项目名称`
- `专业`
- `章节`
- `计量单位`
- `项目特征`
- `工程量计算规则`
- `工作内容`
- `来源标准`
- `校对状态`

## Implemented Features

- Multi-project entry page.
- Project management is the entry point for project-specific work. BOQ comparison and operating judgment are shown inside the selected project detail instead of as global sidebar entry points.
- Project detail uses a horizontal tab switcher for `清单对比` and `经营判断`; do not stack both large panels vertically.
- Global standard library page as a reference-library style page.
- Standard collection cards, loaded from SQLite API when available.
- Project records and project BOQ items load from SQLite API when available.
- Project import writes to SQLite first and falls back to browser cache if the API is unavailable.
- Operating judgment edits are written back to SQLite for database-backed projects.
- Click a database collection to load its standard items.
- Chapter filtering for standard items.
- Standard library import from CSV, XLS, XLSX.
- Project BOQ import from CSV, XLS, XLSX.
- Project BOQ import rule: only the `项目管理` page imports project BOQ files. Import queries projects by file name: same name updates the existing project, no match creates a new project. Other pages should not expose project BOQ import.
- PDF import is detected but not parsed yet.
- Project BOQ matching by the first 9 digits of the project code.
- Project comparison grouped by standard code.
- A standard item can expand to show multiple project BOQ rows under the same first 9 digits.
- Standard collection CSV export.
- CSV parser handles quoted cells with line breaks.
- Basic project-level operating judgment panel was added.
- Sidebar has a `成本测算` entry, but this currently means quantity and expected revenue judgment, not enterprise quota costing.
- The `成本测算` page uses a compact project switcher and a dense table layout so long BOQ descriptions do not hide the input and amount columns.
- Current UI direction borrows from the `evidence-platform` dashboard: top navigation, project workbench overview, stats cards, dense project list rows, a right-side reference status panel, and sticky project detail header.

## Important Current Decision

The operating judgment layer should stay light for now.

Do not handle enterprise quota costing yet. Cost unit price, estimated cost, and gross profit belong to enterprise quota / company internal costing and should be postponed.

Near-term operating judgment currently focuses on:

- tender BOQ quantity
- control price unit price as a reference
- bid unit price
- site estimated quantity
- expected revenue
- quantity increase/decrease
- notes

Avoid building a full costing or pricing engine until the BOQ comparison and quantity-risk workflow is stable.

## Known Limitations

- Standard collection export is CSV, not Excel.
- No delete/archive UI for standard collections yet.
- No delete/archive UI for projects yet.
- No import-update UI dedicated to the currently selected collection yet.
- No original file management yet.
- No OCR/PDF parsing yet.
- Excel parsing is still client-side through `xlsx`.

## Suggested Next Steps

1. Add export/import update flow for the selected standard collection.
2. Add archive/disable for standard collections instead of hard delete.
3. Move project records and project items from localStorage to SQLite.
4. Decide the practical import templates for project BOQ, tender control price, bid price, and site estimated quantity after testing real spreadsheets.
5. Later revisit enterprise quota costing only after the quantity-risk workflow is stable.

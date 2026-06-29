# AGENTS.md

## Project

- This is a local prototype for bill-of-quantities checking.
- Keep the current version focused on global standard collections, project BOQ records, CSV/Excel import/export, matching by the first 9 code digits, issue prompts, and price-source placeholders.
- Do not add authentication, cloud sync, AI calls, or desktop packaging until the local database workflow is useful.

## Stack

- Vite
- React
- TypeScript
- Plain CSS
- lucide-react for icons
- xlsx for temporary client-side Excel import. Consider moving Excel parsing to a backend before production use.
- Node local API in `server/index.mjs`
- SQLite via Node's built-in `node:sqlite`; database files are under `data/` and ignored by git.

## Data Flow

- SQLite is the primary local store for standard collections, projects, project BOQ items, and operating judgment fields.
- Browser localStorage is only a fallback cache. Do not add new primary data flows that depend only on localStorage.
- Project-specific work should enter through project management and the selected project detail. Keep standard collections global.

## Commands

- Install dependencies: `npm install`
- Start dev server: `npm run dev`
- Start local API: `npm run dev:api`
- Build check: `npm run build`

## Self-update

- Update this file whenever project structure, scripts, stack choices, or workflow assumptions change in a way future agents need to know.

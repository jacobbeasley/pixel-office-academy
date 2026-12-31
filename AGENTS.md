# AGENTS.md — Pixel Office Academy

## Overview
**Pixel Office Academy** is part of the 14-repo **Family Quest Arcade** ecosystem — a zero-dependency, static HTML5/CSS3/Vanilla ES Modules 8-bit learning PWA hosted on GitHub Pages (`https://jacobbeasley.github.io/pixel-office-academy/`).
Zero-dependency browser Office Suite & interactive 20-mission learning academy supporting genuine open-standard `.docx`, `.xlsx`, `.pptx`, `.sql`, `.csv`, and `.json` files.

## Commands
Requires Node.js 20+ (no `npm install` needed):
- `npm test` — Run Node's built-in test runner (`node --test tests/*.test.js`). Always run before committing.
- `npm run build` — Build cache-busted static bundle into `dist/` (`scripts/build.mjs`) and auto-generate `sw.js` precache manifest.
- `npm run serve` — Serve locally for manual browser testing.

## Architecture & Key Files
- `index.html`, `styles/main.css` — App shell (`#app`, `#modalRoot`) and retro 8-bit UI styles.
- `src/main.js` — Scene router and crash-safe startup restoration.
- `src/storage.js` — `localStorage` persistence under `poa_office_state_v1` plus append-only star event logging to `profile.starHistory` and shared `fqa_star_ledger_v1` for the Family Star Trophy Room.
- `src/main.js`, `styles/office.css` — Fully docked edge-to-edge Top/Left/Right shell, Tabbed Mini-Ribbon (`Home | Insert | Layout | File` + contextual `🛠️ Table Tools` in Writer & `🎨 Item Tools` in Slides), editable top-bar filename pill, `ℹ️ About` modal, and session-only `showMissions` dismiss button (reappears on refresh).
- `src/ooxml/zip.js`, `docx.js`, `xlsx.js`, `pptx.js` — Standards-compliant ZIP+XML exporters/importers:
  - `.docx`: genuine `<w:tbl>` tables, `word/styles.xml`, fonts, US Letter margins, lists, colors, highlights, and callouts.
  - `.xlsx`: multi-sheet workbooks, `xl/styles.xml` (Bold/Currency/Percent/Fill), numeric column sorting, `<cols>` auto-widths, and cached `t="str"` formula results.
  - `.pptx`: `slideMaster1.xml`, `slideLayout1.xml`, `theme1.xml`, per-slide `.rels`, deck backgrounds, rounded cards, and coordinate/color round-trip.
- `src/formula-engine.js` — 32+ spreadsheet formulas (`SUM`, `SUMIF`, `COUNTIF`, `AVERAGEIF`, `VLOOKUP`, `INDEX/MATCH`, `IFERROR`, `MEDIAN`, `FV`, `PMT`, cross-sheet refs) + Pivot Tables.
- `src/sql-engine.js`, `src/data-io.js` — Offline SQL engine (DDL, PK/FK, `JOIN`, `GROUP BY`, optional Pyodide SQLite3), Multi-Format Import Wizard (CSV/TSV/XLSX/JSON/SQL), Multi-Format Exporter, and Interactive Dashboard Builder (KPI/Bar/Line/Pie/Top-N widgets).
- `docs/` — Full interactive documentation opened via the top-bar `Docs` link.
- `sw.js`, `manifest.webmanifest`, `src/pwa.js` — Offline PWA precaching, auto-update reload.

## Shared Ecosystem Invariants & Conventions
- **Zero runtime npm dependencies**: Keep all app code vanilla ES modules; do not introduce build-required frameworks or runtime packages.
- **Relative asset paths (`./...`)**: Required so GitHub Pages subpath hosting (`/pixel-office-academy/`) works cleanly.
- **Same-origin PWA isolation**: Keep `manifest.id` set to `"/pixel-office-academy/"`, `STORAGE_KEY = "poa_office_state_v1"`, and `sw.js` cache cleanup strictly scoped to `CACHE_PREFIX = "poa-pwa-"` so sibling apps on `jacobbeasley.github.io` are never wiped.

- **Open-Source Attribution**: Maintain `LICENSE` (Apache-2.0, Copyright 2026 Jacob Beasley), `NOTICE` (Section 4(d) attribution), and the `🐙 GitHub Repo` link in the UI.

## Repo-Specific Invariants
- **Strict brand-neutrality guard**: `tests/office-core.test.js` asserts zero occurrences of restricted vendor names (`!/\b(microsoft|google)\b/i`) across HTML, JS, manifest, README, and `docs/*.md`. Always use neutral terms ("Spreadsheets (.xlsx)", "Documents (.docx)", "Presentations (.pptx)").
- **Progressive topbar breakpoints**: Maintain `1140px` (drop `.tab-ext`), `860px` (icon-only inactive tabs & utility buttons), and `640px` (hide topbar filename pill) so the `Base` tab never clips.
- **Session-only Guided Missions**: Keep `showMissions = true` in memory (not persisted in `localStorage`) so dismissing it expands the workspace for the session and reappears on refresh.
- **Sheets drag-resize**: Keep Pointer Events + `touch-action: none` on `.col-resizer` / `.row-resizer` and persist `colWidths` / `rowHeights` per sheet.
- **OOXML validity**: Any change to `src/ooxml/*.js` must pass both `npm test` and strict XML/relationship validation.

## Testing
Run `npm test` before every commit and update `tests/*.test.js` whenever changing game logic, storage schemas, or ecosystem invariants.

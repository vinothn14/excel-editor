# SketchSheet — Client-Side Angular 22 Excel Editor & Viewer

A playful, handwritten-sketchbook **Excel & CSV Editor and Viewer** built with **Angular 22** (standalone components + Signals) and **SheetJS (`xlsx`)** — 100% client-side with zero backend required.

## Features

- **Pure Client-Side Parsing & Exporting:** Upload `.xlsx`, `.xls`, or `.csv` files via drag-and-drop or file picker (`FileReader` + `XLSX.read`), edit in memory, and download an updated `.xlsx` via `XLSX.writeFile`.
- **One-Click Sample Workbook:** Click **Load Sample Sketchbook (.xlsx)** to explore a multi-sheet demo (`Sprint Tasks` and `Budget Tracker`) immediately.
- **Multi-Sheet Notebook Tabs:** Switch across all worksheets, delete tabs, or add blank tabs with **`+ New Sheet`**.
- **Interactive Data Grid:**
  - Inline click-to-edit cells and column headers (`Enter` commits, `Escape` cancels)
  - Live `isDirty` unsaved-edits counter
  - Instant keyword search filtering and A–Z / Z–A column sorting
  - Toggleable `First Row Headers` vs `A, B, C...` column headers
  - **`+ Add Row`**, **`+ Add Column`**, and row delete controls
- **Sketchbook Aesthetic:** Dot-grid paper canvas (`#FFFDF7`), thick ink borders, hard offset comic shadows, tactile press animations, and Google Fonts (`Caveat`, `Patrick Hand`, `Space Grotesk`).

## Development

```bash
npm install
npm start
```

## Build & Test

```bash
npm run build
npm test -- --watch=false
```

## Deployment

Includes a root [`vercel.json`](vercel.json) SPA rewrite so the app deploys cleanly as a static bundle on Vercel.

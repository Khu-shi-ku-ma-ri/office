# IDRISI PACKAGE

**Your Complete Office Productivity Suite**

IDRISI PACKAGE brings six integrated productivity applications together inside a unified Microsoft 365-inspired Dark Navy & Gold workspace:

- **IDRISI SHEET** — Spreadsheets with live formula evaluation (`SUM`, `AVERAGE`, `COUNT`, `MAX`, `MIN`, `IF`, `AND`, `OR`, `VLOOKUP`, `XLOOKUP`, `SUMIF`, `COUNTIF`), multi-sheet tabs, sorting, filtering, conditional formatting, embedded Recharts graphs, and XLSX / CSV / ODS import & export.
- **IDRISI DOC** — Rich-text word processor with page layout, margins, headers/footers, page numbering, outline navigation, find & replace, spell check, DOCX import & export, TXT export, and print/PDF output.
- **IDRISI PRESENT** — 16:9 slide editor with layouts, themes, transitions, element inspector, speaker notes, fullscreen slideshow (`F5`), PPTX import & export, and PDF printing.
- **IDRISI DATA** — Multi-table relational registry with CRUD record editing, sorting, search, read-only SQL `SELECT` console, CSV/XLSX import & export, SQLite `.sql` dump export, and JSON backup/restore.
- **IDRISI PDF** — PDF viewer and manager with canvas rendering, text search, zoom, rotation, multi-PDF merge, page range extraction, and local PDF creation.
- **IDRISI NOTES** — Folder-organized notes with pinning, search, AutoSave, TXT export, and PDF export.
- **IDRISI AI Assistant** — Integrated side panel backed by server-side Gemini Interactions API routes (`/api/ai/assist` and `/api/ai/generate-slides`).

## Run Locally (Full-Stack Web App)

```bash
npm install
# Set GEMINI_API_KEY in .env (server-side only) for IDRISI AI Assistant
npm run dev
```

## Build for Netlify (Frontend)

The office applications, file processors (XLSX, DOCX, PPTX, PDF, CSV, ODS), and local AutoSave run directly in the browser. Netlify can host the compiled frontend via `netlify.toml`:

```bash
npm run build
```

> **Note:** Server-side AI routes (`/api/ai/*`) require a Node/Express server or serverless function environment with `GEMINI_API_KEY` configured.

## Windows Desktop EXE & Setup Installer

Download ready-to-use `desktop/main.py`, `backend/requirements.txt`, and `idrisi_installer.iss` from inside **Settings → Desktop & PWA**, or run:

```bash
pip install -r requirements.txt
pyinstaller --windowed --onefile --name "IDRISI PACKAGE" desktop/main.py
```

Compile `idrisi_installer.iss` with Inno Setup to generate `IDRISI_PACKAGE_Setup.exe`.

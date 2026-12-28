# MarkItDown

Convert PDF, Word (`.docx`, `.doc`, `.odt`, `.rtf`), PowerPoint (`.pptx`, `.ppsx`, `.pptm`), Excel/Spreadsheets (`.xlsx`, `.xlsm`, `.xls`, `.xlsb`, `.ods`, `.csv`, `.tsv`), HTML/MHTML, XML/RSS/Atom, JSON/JSONL, Jupyter notebooks (`.ipynb`), emails (`.eml`, `.msg`), calendars/contacts (`.ics`, `.vcf`), EPUB, ZIP, images, audio metadata, web URLs, and plain text/code to Markdown.

## Quick start (Windows)

Double-click **`start.bat`**.
- If **Node.js 20+** is installed, it installs dependencies on first run, starts the local server, and opens `http://localhost:3000` automatically.
- If Node.js is not installed, it opens the offline `public/standalone.html` converter directly in your browser.

## Run manually (macOS / Linux / Windows)

```bash
npm install
npm start
```
Then open `http://localhost:3000`.

## Zero-install offline file

Open `public/standalone.html` directly in any modern browser—no server or internet required.

## Environment variables

No `.env` file is required for local conversion. `.env` files are ignored by `.gitignore` so secrets are never pushed to GitHub.

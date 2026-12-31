# GENERATE EASY

A Bolt.new-compatible React + TypeScript starter for an all-in-one file workspace.

## Run locally

1. Install Node.js 20 or newer.
2. Open this folder in Bolt.new, or run:
   ```bash
   npm install
   npm run dev
   ```
3. Open the local URL printed by Vite.

## Implemented in this starter

- Responsive dashboard, navigation and dark/light theme.
- Local draft autosave and local conversion history.
- Text export to PDF, DOCX, XLSX, CSV, TXT, HTML, JSON and Markdown.
- File conversion: CSV to XLSX, XLSX to CSV, JSON to CSV, CSV to JSON, XLSX to JSON, TXT to PDF and TXT to DOCX.
- Multi-file selection and per-file conversion controls.
- File size limit of 50 MB per file.
- Real browser downloads.

## Important scope and limitations

This is a functional starter, not the full 622-line production specification. The UI deliberately does not advertise unfinished PDF-to-Word, PDF-to-Excel, Office-to-PDF, OCR, image editing, PowerPoint conversion, PDF manipulation, AI tools, batch ZIP packaging, or server-side processing as available.

The PDF text export is intentionally basic: it uses a single-page PDF layout and is not a full word processor or pagination engine. XLSX/CSV imports currently convert the first worksheet for CSV/JSON output. Formula and rich formatting preservation is not guaranteed.

## Before production

- Add a backend conversion service (e.g. isolated LibreOffice workers) for complex PDF/Office conversions.
- Add server-side upload validation, malware scanning, rate limits, temporary-file cleanup and request limits.
- Add authentication only if cloud storage/history is introduced.
- Add tests for every conversion pair and verify outputs in target applications.
- Add a privacy policy and terms that accurately describe actual data handling.
- Configure HTTPS and deployment environment variables.
- Never expose AI provider secrets in frontend code.

## Dependencies

React, Vite, TypeScript, docx, pdf-lib, SheetJS, file-saver and lucide-react.

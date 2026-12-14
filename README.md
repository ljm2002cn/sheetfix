# SheetFix — Dedupe and Clean Excel/CSV in Your Browser (No Upload)

Clean and dedupe Excel/CSV in your browser, no upload—plus instant VLOOKUP `#N/A`, `#REF!`, `#VALUE!`, and `#SPILL!` formula debugging.

- **Live Tool (GitHub Pages):** https://ljm2002cn.github.io/sheetfix/
- **Live Tool (Cloudflare Edge + Stats):** https://sheetfix.jimmycfnew261202.workers.dev/
- **Ready-to-Use Excel Cleanup & Bookkeeping Toolkits:** https://liujimmy4.gumroad.com/l/excel-cleanup-spreadsheet-merge

## What It Solves

1. **VLOOKUP / XLOOKUP `#N/A` Mismatch Detector**: Paste two cells that *look* identical and detect invisible `CHAR(160)` non-breaking spaces, trailing whitespace, case differences, or leading-zero text-vs-number mismatches—then copy the exact Excel/Google Sheets fix formula.
2. **Formula Error Fixer**: Select `#N/A`, `#REF!`, `#VALUE!`, `#NAME?`, `#SPILL!`, or `#DIV/0!`, paste your formula, and get a `$`-locked, `IFERROR`-wrapped fix.
3. **Browser CSV Scrubber & Deduplicator**: Paste messy CSV lines to strip hidden Unicode spaces, deduplicate rows, and normalize quoted currency strings (`"$1,200.50"` → `1200.50`) locally in your browser.

## Screenshots

![VLOOKUP Mismatch Debugger](screenshots/01-vlookup-mismatch-debugger.png)
![Formula Error Fixer](screenshots/02-formula-error-fixer.png)
![CSV Scrubber and Guide](screenshots/03-csv-scrubber-and-guide.png)

## Privacy & Scope

- 100% client-side JavaScript—zero file uploads, zero macros, zero sign-up.
- Built for quick troubleshooting (up to ~2,000 pasted rows). For full multi-sheet small business bookkeeping, inventory COGS, or freelancer invoice tracking workbooks, see our [Gumroad Excel Toolkits](https://liujimmy4.gumroad.com/l/excel-cleanup-spreadsheet-merge).

## License

MIT

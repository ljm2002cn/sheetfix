export interface Env {
  DB: D1Database;
}

export const HTML_PAGE = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>SheetFix — Dedupe and Clean Excel/CSV in Your Browser (No Upload)</title>
  <meta name="description" content="Dedupe and clean Excel/CSV in your browser with zero file upload. Instantly debug VLOOKUP #N/A, #REF!, #VALUE!, #NAME?, and #SPILL! formula errors in Excel and Google Sheets." />
  <link rel="canonical" href="https://ljm2002cn.github.io/sheetfix/" />
  <script type="application/ld+json">
  {
    "@context": "https://schema.org",
    "@type": "SoftwareApplication",
    "name": "SheetFix",
    "applicationCategory": "BusinessApplication",
    "operatingSystem": "Web Browser",
    "url": "https://ljm2002cn.github.io/sheetfix/",
    "description": "Free client-side Excel & Google Sheets VLOOKUP/formula error debugger and CSV deduplication scrubber. Runs 100% in your browser with no file upload.",
    "offers": {
      "@type": "Offer",
      "price": "0",
      "priceCurrency": "USD"
    }
  }
  </script>
  <style>
    :root { --bg:#0b1120; --card:#111827; --border:#1f2937; --text:#f8fafc; --muted:#94a3b8; --accent:#10b981; --warn:#f59e0b; --err:#ef4444; }
    * { box-sizing:border-box; }
    body { margin:0; font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif; background:var(--bg); color:var(--text); line-height:1.6; }
    .wrap { max-width:900px; margin:0 auto; padding:28px 16px 56px; }
    h1 { font-size:clamp(1.6rem,4vw,2.25rem); margin:0 0 8px; line-height:1.25; }
    .sub { color:var(--muted); margin:0 0 24px; }
    .card { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:20px; margin-bottom:20px; }
    h2 { margin:0 0 12px; font-size:1.15rem; }
    h3 { margin:16px 0 8px; font-size:1rem; color:#e2e8f0; }
    label { display:block; font-size:0.85rem; color:var(--muted); margin:10px 0 4px; }
    input, select, textarea { width:100%; padding:10px 12px; border-radius:8px; border:1px solid var(--border); background:#090d16; color:var(--text); font-family:ui-monospace,SFMono-Regular,Menlo,monospace; font-size:0.9rem; }
    .row { display:grid; grid-template-columns:repeat(auto-fit,minmax(240px,1fr)); gap:12px; }
    .btn { margin-top:12px; background:var(--accent); color:#052e16; border:none; border-radius:8px; padding:10px 16px; font-weight:700; cursor:pointer; font-size:0.92rem; }
    .btn:hover { opacity:0.92; }
    .out { margin-top:14px; padding:14px; border-radius:8px; background:#090d16; border:1px solid var(--border); font-size:0.9rem; white-space:pre-wrap; }
    .pill { display:inline-block; padding:2px 8px; border-radius:999px; font-size:0.78rem; font-weight:700; margin-right:6px; }
    .ok { background:rgba(16,185,129,.15); color:#34d399; }
    .bad { background:rgba(239,68,68,.15); color:#f87171; }
    .guide p, .guide li { color:var(--muted); font-size:0.95rem; }
    .cta { margin-top:24px; padding:16px 20px; border-radius:10px; background:#0f172a; border:1px solid #1e293b; font-size:0.95rem; color:var(--muted); }
    .cta a { color:#34d399; font-weight:600; text-decoration:none; }
    .cta a:hover { text-decoration:underline; }
    .buy { margin:18px 0 24px; padding:16px 20px; border-radius:10px; background:#0f172a; border:1px solid #34d399; font-size:0.95rem; color:#cbd5e1; }
    .buy strong.price { color:#f8fafc; }
    .buy a.go { display:inline-block; margin-top:10px; background:#10b981; color:#052e16; font-weight:700; padding:9px 16px; border-radius:8px; text-decoration:none; }
    .buy a.go:hover { opacity:0.92; }
  </style>
</head>
<body>
<div class="wrap">
  <h1>SheetFix — Dedupe &amp; Clean Excel/CSV in Your Browser (No Upload)</h1>
  <p class="sub">100% client-side. No sign-up, no file upload. Fix <code>#N/A</code>, <code>#REF!</code>, <code>#VALUE!</code>, and invisible VLOOKUP mismatches in seconds.</p>

  <div class="buy">
    <strong>Need it done for you instead of clicking through the steps?</strong><br />
    <strong class="price">Excel cleanup service — from $9</strong> (Single-sheet cleanup tier): I remove duplicates and blank rows, trim stray spaces, standardise column names and date formats, and send back a clean <code>.xlsx</code> plus a short note listing every change. Done in 24 hours; the same product also has multi-sheet merge at $28.
    <br /><a class="go" href="https://liujimmy4.gumroad.com/l/excel-cleanup-spreadsheet-merge" target="_blank" rel="noopener">Get my spreadsheet cleaned — $9 on Gumroad &rarr;</a>
  </div>

  <section class="card">
    <h2>1. Why Is My VLOOKUP / XLOOKUP Returning <code>#N/A</code>? (Cell Mismatch Detector)</h2>
    <p style="color:var(--muted);font-size:0.9rem;margin:0 0 8px;">Paste the value from your lookup cell and the value from your reference table that <em>looks</em> identical:</p>
    <div class="row">
      <div>
        <label for="valA">Lookup Cell Value</label>
        <input id="valA" value="A-1004 " placeholder="e.g. 00123 or SKU-104 " />
      </div>
      <div>
        <label for="valB">Table Column A Value</label>
        <input id="valB" value="a-1004" placeholder="e.g. 123 or SKU-104" />
      </div>
    </div>
    <button class="btn" id="btnDiff">Diagnose Mismatch</button>
    <div id="diffOut" class="out">Click "Diagnose Mismatch" to inspect hidden characters, spaces, and type differences.</div>
  </section>

  <section class="card">
    <h2>2. Formula Error Fixer (<code>#N/A</code>, <code>#REF!</code>, <code>#VALUE!</code>, <code>#NAME?</code>, <code>#SPILL!</code>)</h2>
    <div class="row">
      <div>
        <label for="errType">Error Shown in Sheet</label>
        <select id="errType">
          <option value="#N/A">#N/A (Value not found)</option>
          <option value="#REF!">#REF! (Invalid cell reference)</option>
          <option value="#VALUE!">#VALUE! (Wrong data type / text in math)</option>
          <option value="#NAME?">#NAME? (Unrecognized function or missing quotes)</option>
          <option value="#SPILL!">#SPILL! (Blocked dynamic array range)</option>
          <option value="#DIV/0!">#DIV/0! (Division by zero or blank)</option>
        </select>
      </div>
      <div>
        <label for="formulaIn">Your Formula</label>
        <input id="formulaIn" value="=VLOOKUP(A2, Sheet2!A2:D100, 3, FALSE)" />
      </div>
    </div>
    <button class="btn" id="btnFix">Generate Safe Fix</button>
    <div id="fixOut" class="out"></div>
  </section>

  <section class="card">
    <h2>3. Quick CSV Scrubber &amp; Deduplicator (Strip Invisible Spaces &amp; Currency Text)</h2>
    <label for="csvIn">Paste messy column or CSV lines (runs locally in your browser)</label>
    <textarea id="csvIn" rows="4">  A-1004 , "$1,200.50"
A-1005 , €85.00
  A-1004 , "$1,200.50"</textarea>
    <button class="btn" id="btnScrub">Clean &amp; Dedupe Data</button>
    <div id="scrubOut" class="out"></div>
  </section>

  <section class="card guide">
    <h2>How SheetFix Works &amp; Common Spreadsheet Pitfalls</h2>
    <p>When a spreadsheet lookup fails with <code>#N/A</code> or a sum returns <code>0</code> even though the numbers look right, the culprit is almost always invisible formatting rather than a bad formula. Exports from Shopify, Stripe, QuickBooks, and ERP systems routinely inject non-breaking spaces (<code>CHAR(160)</code>), zero-width Unicode characters, text-formatted currency strings like <code>"$1,200.50"</code>, or leading-zero IDs stored as text on one sheet and numbers on another.</p>
    <h3>How to Use This Tool</h3>
    <ul>
      <li><strong>Step 1 — Check Cell Mismatches:</strong> Paste one lookup cell and one reference cell into Tool 1. SheetFix inspects byte-level characters, whitespace, non-breaking spaces, and leading-zero differences, then outputs a ready-to-paste Excel/Google Sheets formula.</li>
      <li><strong>Step 2 — Wrap &amp; Lock Broken Formulas:</strong> Select the exact error code in Tool 2 and paste your formula. SheetFix locks your lookup range with <code>$</code> signs and wraps it in <code>IFERROR</code> or <code>INDEX/MATCH</code> alternatives.</li>
      <li><strong>Step 3 — Scrub &amp; Dedupe CSV Lines:</strong> Paste messy CSV rows into Tool 3 to strip hidden whitespace, remove duplicate rows, and normalize quoted currency values into plain numbers.</li>
    </ul>
    <h3>Privacy &amp; Scope Boundaries</h3>
    <p>Everything in SheetFix runs 100% locally in your browser using plain JavaScript—your data never leaves your computer and nothing is stored on a server. For best performance, keep pasted batches under 2,000 rows in the browser scrubber; for multi-sheet workbooks or recurring bookkeeping workflows, use dedicated offline Excel templates.</p>
  </section>

  <p><strong>Free workbook file pack</strong> &mdash; <a href="https://liujimmy4.gumroad.com/l/fwmdjo?currency=USD" target="_blank" rel="noopener">the 20 spreadsheet files that go with the chapters</a> (20&ndash;30 rows of fictional sample data each, formulas in place, no macros, nothing uploaded). $0 download, no card needed.</p>

  <p><strong>Free sample (real before/after CSV)</strong> &mdash; <a href="https://liujimmy4.gumroad.com/l/free-csv-sample" target="_blank" rel="noopener">one real dirty CSV and the exact cleaned output the tool produced from it</a>. $0 download, no card needed.</p>
  <p><strong>Free sample: the Google Sheets auto-report</strong> &mdash; <a href="https://liujimmy4.gumroad.com/l/free-sample-sheets" target="_blank" rel="noopener">the real daily digest it sends, the exact 7-step setup and the limits page</a>. $0 download, no card needed.</p>

  <p><strong>Merging several CSVs?</strong> <a href="merge-multiple-csv-files-into-one.html">Merge multiple CSV files into one file</a> &mdash; a local merger that lines columns up by header name, plus the four row-count checks that prove nothing was lost. No upload.</p>

  <p><strong>Want to dedupe and merge in one tab?</strong> <a href="csv-dedupe-merge-tool.html">CSV dedupe &amp; merge tool</a> &mdash; paste or pick CSV files, remove duplicate rows, merge files by header name, download the result. Runs locally in your browser; nothing is uploaded.</p>

  <p><strong>Free sample chapter</strong> &mdash; <a href="clean-merge-csv-sample-chapter.html">Clean &amp; Merge CSV/Excel Without Code: the full 5-step no-code cleanup chapter</a>, with the exact clicks and copy-paste formulas. Read it without buying anything.</p>

  <div class="cta">
    <h2 style="margin-top:0;color:#f8fafc;">Ready-Made Toolkits by Scenario (Gumroad)</h2>
    <div class="row" style="margin-top:12px;">
      <div class="card" style="margin-bottom:0;">
        <h3>Excel Data Cleanup &amp; Merge — $28</h3>
        <p style="font-size:0.88rem;color:var(--muted);margin:0 0 10px;">适合手头有多份格式混乱的 Excel/CSV，需要快速去重、统一表头并直接拿到干净成品的人。</p>
        <a href="https://liujimmy4.gumroad.com/l/excel-cleanup-spreadsheet-merge" target="_blank" rel="noopener">Get Cleanup &amp; Merge ($28) &rarr;</a>
      </div>
      <div class="card" style="margin-bottom:0;">
        <h3>Excel Dashboard &amp; Chart Pack — $45</h3>
        <p style="font-size:0.88rem;color:var(--muted);margin:0 0 10px;">适合想把流水表直接变成带可视化趋势图和 KPI 看板的业务负责人。</p>
        <a href="https://liujimmy4.gumroad.com/l/excel-dashboard-chart-build" target="_blank" rel="noopener">Get Dashboard Pack ($45) &rarr;</a>
      </div>
      <div class="card" style="margin-bottom:0;">
        <h3>Python CSV Batch Cleanup — $29</h3>
        <p style="font-size:0.88rem;color:var(--muted);margin:0 0 10px;">适合每月要重复处理多份导出表格、想本地双击离线跑完不想写代码的人。</p>
        <a href="https://liujimmy4.gumroad.com/l/python-csv-batch-cleanup" target="_blank" rel="noopener">Get Python Batch Pack ($29) &rarr;</a>
      </div>
      <div class="card" style="margin-bottom:0;">
        <h3>Spreadsheet Automation Bundle — $59</h3>
        <p style="font-size:0.88rem;color:var(--muted);margin:0 0 10px;">适合同时需要 Apps Script 自动邮件报表、n8n/Make 流程与批量清洗工具的一站式团队。</p>
        <a href="https://liujimmy4.gumroad.com/l/spreadsheet-automation-bundle" target="_blank" rel="noopener">Get Full Bundle ($59) &rarr;</a>
      </div>
      <div class="card" style="margin-bottom:0;">
        <h3>Google Sheets Auto-Report — $19</h3>
        <p style="font-size:0.88rem;color:var(--muted);margin:0 0 10px;">适合想让表格自动生成汇总、并按时把邮件日报发出去、不想手动整理的人。</p>
        <a href="https://liujimmy4.gumroad.com/l/google-sheets-auto-report" target="_blank" rel="noopener">Get Auto-Report Script ($19) &rarr;</a>
      </div>
    </div>
  </div>
</div>

<script>
const $ = (id) => document.getElementById(id);

function inspectMismatch() {
  const a = $('valA').value;
  const b = $('valB').value;
  const issues = [];
  if (a === b) {
    $('diffOut').innerHTML = '<span class="pill ok">EXACT MATCH</span>Both strings are byte-for-byte identical. Check your VLOOKUP column index or range lock ($A$2:$D$100).';
    return;
  }
  if (a.trim() === b.trim()) issues.push('Leading/trailing whitespace detected.');
  if (/[\\u00A0\\u200B]/.test(a) || /[\\u00A0\\u200B]/.test(b)) issues.push('Non-breaking space (CHAR(160)) or zero-width character detected—standard TRIM() alone misses CHAR(160).');
  if (a.trim().toLowerCase() === b.trim().toLowerCase() && a.trim() !== b.trim()) issues.push('Letter case differs (note: Excel VLOOKUP is case-insensitive, but exact-match scripts/SQL/Python are case-sensitive).');
  if (/^0+\\d+$/.test(a.trim()) || /^0+\\d+$/.test(b.trim())) {
    if (Number(a.trim()) === Number(b.trim())) issues.push('Text with leading zeros vs. Number mismatch ("00123" vs 123).');
  }
  if (!issues.length) issues.push('Strings differ in characters or length (' + a.length + ' vs ' + b.length + ' chars).');

  const fixFormula = '=VLOOKUP(TRIM(SUBSTITUTE(A2,CHAR(160)," ")), Sheet2!$A$2:$D$100, 3, FALSE)';
  $('diffOut').innerHTML = '<span class="pill bad">MISMATCH FOUND</span>' + issues.join(' ') + '\\n\\nRecommended Excel/Sheets fix:\\n' + fixFormula;
}

function diagnoseFormula() {
  const err = $('errType').value;
  const f = $('formulaIn').value.trim();
  const clean = f.startsWith('=') ? f.slice(1) : f;
  let advice = '';
  let fixed = '';

  if (err === '#N/A') {
    advice = 'Causes: (1) missing $ absolute lock on lookup range when dragging down, (2) trailing/CHAR(160) spaces, or (3) text-vs-number key.';
    const locked = clean.replace(/([A-Z]+)(\\d+):([A-Z]+)(\\d+)/g, '$$$1$$$2:$$$3$$$4');
    fixed = '=IFERROR(' + locked + ', "Not Found")';
  } else if (err === '#REF!') {
    advice = 'Causes: (1) a referenced row/column/sheet was deleted, or (2) VLOOKUP col_index_num is larger than the table width.';
    fixed = 'Check col_index_num <= total columns in table_array, or switch to INDEX/MATCH: =IFERROR(INDEX(Sheet2!$C$2:$C$100, MATCH(A2, Sheet2!$A$2:$A$100, 0)), "")';
  } else if (err === '#VALUE!') {
    advice = 'Causes: math operation on text (e.g. "$1,200" stored as text) or hidden spaces in numeric cells.';
    fixed = '=IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(A2,"$",""),",","")), 0)';
  } else if (err === '#NAME?') {
    advice = 'Causes: misspelled function name, unquoted text criteria, or using XLOOKUP in an older Excel version.';
    fixed = 'Wrap text criteria in double quotes ("Paid") and verify function spelling; for Excel 2016/2019 replace XLOOKUP with INDEX/MATCH.';
  } else if (err === '#SPILL!') {
    advice = 'Causes: non-empty cells blocking a dynamic array formula output range.';
    fixed = 'Clear all cells below/right of the formula, or wrap with @ for single-cell evaluation.';
  } else {
    advice = 'Causes: denominator cell is 0 or blank.';
    fixed = '=IFERROR(' + clean + ', 0)';
  }
  $('fixOut').textContent = advice + '\\n\\nSafe formula:\\n' + fixed;
}

function parseCsvLine(line) {
  const cells = [];
  let cur = '', inQ = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') { inQ = !inQ; continue; }
    if (ch === ',' && !inQ) { cells.push(cur); cur = ''; continue; }
    cur += ch;
  }
  cells.push(cur);
  return cells;
}

function scrubData() {
  const lines = $('csvIn').value.split(/\\r?\\n/).filter(l => l.trim().length > 0);
  const seen = new Set();
  const out = [];
  let dupes = 0;
  for (const line of lines) {
    const cleaned = parseCsvLine(line).map(cell => {
      let c = cell.replace(/[\\u00A0\\u200B]/g, ' ').trim();
      if (/^[$€£¥]?[\\d,]+(\\.\\d+)?$/.test(c)) c = c.replace(/[$€£¥,]/g, '');
      return c;
    }).join(', ');
    if (seen.has(cleaned.toLowerCase())) { dupes++; continue; }
    seen.add(cleaned.toLowerCase());
    out.push(cleaned);
  }
  $('scrubOut').textContent = out.join('\\n') + (dupes ? '\\n\\n[Removed ' + dupes + ' duplicate row(s)]' : '');
}

$('btnDiff').onclick = inspectMismatch;
$('btnFix').onclick = diagnoseFormula;
$('btnScrub').onclick = scrubData;
inspectMismatch();
diagnoseFormula();
scrubData();
</script>
</body>
</html>`;

export const CSV_TOOL_PAGE = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Dedupe &amp; merge CSV in your browser — free, no upload</title>
<meta name="description" content="Free CSV dedupe and merge tool that runs entirely in your browser. Paste or pick CSV files, remove duplicate rows, merge files by header name, and download the result CSV. Files never leave your computer.">
<link rel="canonical" href="https://ljm2002cn.github.io/sheetfix/csv-dedupe-merge-tool.html">
<script type="application/ld+json">
{
  "@context": "https://schema.org",
  "@type": "SoftwareApplication",
  "name": "SheetFix CSV dedupe and merge tool",
  "applicationCategory": "BusinessApplication",
  "operatingSystem": "Web Browser",
  "url": "https://ljm2002cn.github.io/sheetfix/csv-dedupe-merge-tool.html",
  "description": "Browser-local CSV tool: paste or pick CSV files, merge them by header name, remove duplicate rows, and download the cleaned CSV. Runs 100% in the browser; no file is uploaded.",
  "offers": {
    "@type": "Offer",
    "price": "0",
    "priceCurrency": "USD"
  }
}
</script>
<style>
  :root { --bg:#0b1120; --card:#111827; --border:#1f2937; --text:#f8fafc; --muted:#94a3b8; --accent:#10b981; --warn:#f59e0b; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif; background:var(--bg); color:var(--text); line-height:1.65; }
  .wrap { max-width:860px; margin:0 auto; padding:28px 16px 56px; }
  h1 { font-size:clamp(1.6rem,4vw,2.15rem); margin:0 0 10px; line-height:1.25; }
  .sub { color:var(--muted); margin:0 0 24px; font-size:1.02rem; }
  h2 { font-size:1.22rem; margin:0 0 12px; }
  h3 { font-size:1.02rem; margin:20px 0 6px; color:#e2e8f0; }
  p, li { color:var(--muted); }
  code { font-family:ui-monospace,SFMono-Regular,Menlo,monospace; background:#090d16; border:1px solid var(--border); border-radius:5px; padding:1px 5px; font-size:0.88em; color:#a7f3d0; }
  a { color:#34d399; }
  .card { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:18px 20px; margin:0 0 26px; }
  .card h2 { margin-top:0; }
  .btn { background:var(--accent); color:#052e1f; border:none; border-radius:8px; padding:9px 15px; font-size:0.92rem; font-weight:650; cursor:pointer; }
  .btn.secondary { background:#1f2937; color:#e2e8f0; }
  .btn:disabled { opacity:.45; cursor:not-allowed; }
  .out { margin-top:14px; font-size:0.9rem; color:var(--muted); white-space:pre-wrap; }
  .pill { display:inline-block; font-size:0.72rem; font-weight:700; letter-spacing:.04em; border-radius:999px; padding:2px 8px; margin-right:6px; }
  .pill.ok { background:#064e3b; color:#6ee7b7; }
  .pill.bad { background:#7f1d1d; color:#fca5a5; }
  textarea { width:100%; background:#090d16; color:#e2e8f0; border:1px solid var(--border); border-radius:8px; padding:10px 12px; font-family:ui-monospace,Menlo,monospace; font-size:0.85rem; }
  label { display:block; font-size:0.9rem; color:var(--muted); margin:0 0 6px; }
  .opt { display:flex; align-items:center; gap:8px; font-size:0.9rem; color:var(--muted); margin-top:10px; }
  .opt input { width:auto; }
  .privacy { background:#0f172a; border:1px solid #34d399; border-radius:10px; padding:12px 16px; font-size:0.92rem; color:#cbd5e1; margin:0 0 22px; }
  .buy { margin:18px 0 24px; padding:16px 20px; border-radius:10px; background:#0f172a; border:1px solid #34d399; font-size:0.95rem; color:#cbd5e1; }
  .buy strong.price { color:#f8fafc; }
  .buy a.go { display:inline-block; margin-top:10px; background:#10b981; color:#052e16; font-weight:700; padding:9px 16px; border-radius:8px; text-decoration:none; }
  .buy a.go:hover { opacity:0.92; }
  footer { margin-top:34px; font-size:0.9rem; color:var(--muted); border-top:1px solid var(--border); padding-top:18px; }
</style>
</head>
<body>
<div class="wrap">
  <h1>Dedupe &amp; merge CSV in your browser — free, no upload</h1>
  <p class="sub">Paste CSV or pick CSV files: duplicate rows are removed, several files are merged by header name, and the result downloads as a CSV. Runs 100% locally — your files never leave your computer.</p>

  <div class="privacy"><strong>Private by design.</strong> This tool runs entirely in your browser with plain JavaScript. A file you pick is read locally with <code>FileReader</code> and never uploaded — no request is sent to any server, and nothing is stored after you close the tab.</div>

  <div class="buy">
    <strong>Need it done for you instead of clicking through the steps?</strong><br />
    <strong class="price">Excel cleanup service — from $9</strong> (Single-sheet cleanup tier): I remove duplicates and blank rows, trim stray spaces, standardise column names and date formats, and send back a clean <code>.xlsx</code> plus a short note listing every change. Done in 24 hours; the same product also has multi-sheet merge at $28.
    <br /><a class="go" href="https://liujimmy4.gumroad.com/l/excel-cleanup-spreadsheet-merge" target="_blank" rel="noopener">Get my spreadsheet cleaned — $9 on Gumroad &rarr;</a>
  </div>

  <div class="card">
    <h2>CSV dedupe &amp; merge</h2>
    <p style="font-size:0.9rem;margin:0 0 14px;">Option A — paste one CSV (first row is the header). Option B — pick one or more CSV files; several files are merged into one table by matching column names, then duplicates are removed across the whole result.</p>

    <label for="csvPaste">Paste CSV (first row = header)</label>
    <textarea id="csvPaste" rows="6" placeholder="Name,Email,Amount&#10;Ana,ana@example.com,120&#10;Ben,ben@example.com,85&#10;Ana,ana@example.com,120"></textarea>

    <label for="csvFiles" style="margin-top:14px;">…or pick CSV file(s) (read locally, nothing is uploaded)</label>
    <input id="csvFiles" type="file" accept=".csv,.tsv,.txt,text/csv,text/plain" multiple>

    <div class="opt"><input type="checkbox" id="optCase" /><label for="optCase" style="margin:0;display:inline;">Ignore letter case when comparing rows</label></div>

    <div style="margin-top:12px;display:flex;gap:10px;flex-wrap:wrap;">
      <button class="btn" id="btnRun">Dedupe &amp; merge</button>
      <button class="btn secondary" id="btnDownload" disabled>Download result.csv</button>
      <button class="btn secondary" id="btnClear">Clear</button>
      <button class="btn secondary" id="btnExample">Load example</button>
    </div>
    <div id="toolOut" class="out">Paste CSV or pick files, then click “Dedupe &amp; merge”.</div>
  </div>

  <section>
    <h2>What counts as a duplicate row</h2>
    <p>A row is a duplicate when every cell matches a row already seen exactly, after trimming spaces at the start and end of each cell. Quotes are handled properly, so <code>"ACME, Inc.",1200</code> stays two cells and is not split on the comma inside the quotes. Tick “Ignore letter case” to treat <code>Ana</code> and <code>ana</code> as the same.</p>
    <p>The header row is kept once. When several files are merged, the merged header is the union of their column names; a file that lacks a column contributes blank cells there instead of a shifted value.</p>
  </section>

  <section>
    <h2>What it does not do</h2>
    <ul>
      <li>It does not reformat dates or currencies — <code>"$1,200.50"</code> stays as text. Use the <a href="./">SheetFix scrubber</a> for that.</li>
      <li>It does not merge two files side by side by a key column (a join). It stacks rows.</li>
      <li>It does not handle files over a few MB comfortably in the browser — for those, run the work locally with a spreadsheet import instead.</li>
    </ul>
    <p>Need the spreadsheet route rather than a browser tab? <a href="merge-multiple-csv-files-into-one.html">How to merge multiple CSV files into one file</a> walks through the same merge with row-count checks, and <a href="find-duplicate-rows-excel-csv.html">finding duplicate rows in Excel/CSV</a> covers the formula side.</p>
    <p>Already looking at a file you cannot open? <a href="clean-merge-csv-sample-chapter.html">The 5-step no-code cleanup chapter</a> answers the same problem in Excel.</p>
  </section>

  <div class="cta" style="margin-top:30px;padding:18px 20px;border-radius:10px;background:#0f172a;border:1px solid #1e293b;font-size:0.95rem;color:var(--muted);">
    <p><strong style="color:#f8fafc;">Free, no account, no upload.</strong> Every tool on this site runs locally in your browser. Your files never leave your computer.</p>
    <p><strong>Want the dedupe done on a real workbook?</strong> The <strong>Spreadsheet Cleanup Toolkit</strong> ($19) merges, dedupes and reconciles tables and returns three worked outputs with notes on the key and rows in/out. <a href="https://liujimmy4.gumroad.com/l/yaeed?currency=USD" target="_blank" rel="noopener">Get the Spreadsheet Cleanup Toolkit ($19) &rarr;</a></p>
    <p><strong>Doing this every month?</strong> The <strong>Spreadsheet Automation Bundle</strong> ($59) adds the Apps Script auto-report, the n8n / Make / Zapier recipes and the Python batch cleanup tool. <a href="https://liujimmy4.gumroad.com/l/spreadsheet-automation-bundle?currency=USD" target="_blank" rel="noopener">Get the Automation Bundle ($59) &rarr;</a></p>
    <p><strong>Want to check the output first?</strong> <a href="https://liujimmy4.gumroad.com/l/free-csv-sample" target="_blank" rel="noopener">Free sample (real before/after CSV)</a> &mdash; one real dirty export and the exact cleaned table the tool wrote from it. $0, no card needed.</p>
  </div>

  <footer>
    <a href="./">Back to SheetFix</a> &middot; <a href="merge-multiple-csv-files-into-one.html">Merge multiple CSV files</a> &middot; <a href="find-duplicate-rows-excel-csv.html">Find duplicate rows</a> &middot; <a href="clean-merge-csv-sample-chapter.html">Free sample chapter: the 5-step cleanup workflow</a>
    <p>Every tool on this page runs in your browser; no file is uploaded.</p>
  </footer>
</div>

<script>
const out = document.getElementById('toolOut');
const pasteEl = document.getElementById('csvPaste');
const fileEl = document.getElementById('csvFiles');
const optCase = document.getElementById('optCase');
const btnDownload = document.getElementById('btnDownload');
let resultText = null;

function detectDelimiter(firstLine) {
  const counts = { ',': 0, ';': 0, '\\t': 0 };
  let inQuotes = false;
  for (const ch of firstLine) {
    if (ch === '"') inQuotes = !inQuotes;
    else if (!inQuotes && (ch === ',' || ch === ';' || ch === '\\t')) counts[ch]++;
  }
  let best = ',', bestN = -1;
  for (const [d, n] of Object.entries(counts)) if (n > bestN) { bestN = n; best = d; }
  return bestN > 0 ? best : ',';
}

function parseCsv(text, delim) {
  const rows = [];
  let row = [], field = '', inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; }
        else inQuotes = false;
      } else field += ch;
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delim) {
      row.push(field); field = '';
    } else if (ch === '\\n') {
      row.push(field); rows.push(row); row = []; field = '';
    } else if (ch === '\\r') {
      /* swallow */
    } else field += ch;
  }
  if (field.length || row.length) { row.push(field); rows.push(row); }
  return rows.filter(r => r.some(c => (c || '').trim() !== ''));
}

function csvCell(v) {
  const s = v == null ? '' : String(v);
  return /[",\\n\\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

function readFile(file) {
  return new Promise((resolve, reject) => {
    const fr = new FileReader();
    fr.onload = () => resolve(String(fr.result));
    fr.onerror = () => reject(fr.error);
    fr.readAsText(file, 'UTF-8');
  });
}

// srcs: [{name, text}] -> {outText, report}
function dedupeMerge(srcs, ignoreCase) {
  const parsed = [];
  for (const src of srcs) {
    const text = (src.text || '').replace(/^\\uFEFF/, '');
    if (!text.trim()) continue;
    const firstLine = text.split('\\n')[0] || '';
    const delim = detectDelimiter(firstLine);
    const rows = parseCsv(text, delim);
    if (!rows.length) continue;
    parsed.push({ name: src.name, delim, header: rows[0].map(h => (h || '').trim()), rows: rows.slice(1) });
  }
  const union = [];
  parsed.forEach(p => p.header.forEach(h => { if (h && !union.includes(h)) union.push(h); }));
  if (!parsed.length) return { outText: '', report: { files: 0, inputRows: 0, dupes: 0, outputRows: 0, columns: 0 } };

  const header = union;
  const seen = new Set();
  const outRows = [];
  let inputRows = 0, dupes = 0;
  for (const p of parsed) {
    const idx = new Map(p.header.map((h, i) => [h, i]));
    for (const r of p.rows) {
      inputRows++;
      const cells = union.map(h => {
        const i = idx.get(h);
        return i === undefined ? '' : (r[i] === undefined ? '' : r[i]);
      });
      const key = cells.map(c => {
        const t = (c || '').trim();
        return ignoreCase ? t.toLowerCase() : t;
      }).join('\\u0001');
      if (seen.has(key)) { dupes++; continue; }
      seen.add(key);
      outRows.push(cells);
    }
  }
  const lines = [header.map(csvCell).join(',')];
  for (const r of outRows) lines.push(r.map(csvCell).join(','));
  return {
    outText: lines.join('\\n'),
    report: { files: parsed.length, inputRows, dupes, outputRows: outRows.length, columns: header.length },
  };
}

document.getElementById('btnRun').addEventListener('click', async () => {
  const files = Array.from(fileEl.files || []);
  const srcs = [];
  for (const f of files) srcs.push({ name: f.name, text: await readFile(f) });
  if (pasteEl.value.trim()) srcs.push({ name: 'pasted', text: pasteEl.value });
  if (!srcs.length) { out.textContent = 'Nothing to process — paste CSV or pick at least one file.'; return; }
  const res = dedupeMerge(srcs, optCase.checked);
  const r = res.report;
  if (!r.files) { out.textContent = 'No non-empty CSV input was found.'; return; }
  resultText = res.outText;
  btnDownload.disabled = false;
  out.innerHTML = '<span class="pill ok">DONE</span>' +
    r.files + ' input(s) · ' + r.inputRows + ' data rows in · ' + r.dupes + ' duplicate row(s) removed · ' +
    r.outputRows + ' rows out (' + r.columns + ' columns). Nothing was uploaded.\\n\\n' +
    res.outText.split('\\n').slice(0, 12).join('\\n') + (res.outText.split('\\n').length > 12 ? '\\n…' : '');
});

document.getElementById('btnDownload').addEventListener('click', () => {
  if (!resultText) return;
  const blob = new Blob([resultText], { type: 'text/csv;charset=utf-8' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'result.csv';
  document.body.appendChild(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
});

document.getElementById('btnClear').addEventListener('click', () => {
  pasteEl.value = '';
  fileEl.value = '';
  resultText = null;
  btnDownload.disabled = true;
  out.textContent = 'Paste CSV or pick files, then click “Dedupe & merge”.';
});

document.getElementById('btnExample').addEventListener('click', () => {
  pasteEl.value = 'Name,Email,Amount\\nAna,ana@example.com,120\\nBen,ben@example.com,85\\nAna,ana@example.com,120\\nCara,cara@example.com,40';
  out.textContent = 'Synthetic example loaded — 4 data rows, 1 duplicate. Click “Dedupe & merge”.';
});
</script>
</body>
</html>
`;

function isAutomatedRequest(request: Request, url: URL): boolean {
  if (url.searchParams.get('nolog') === '1') return true;
  const ua = (request.headers.get('User-Agent') || '').toLowerCase();
  return !ua || /curl|wget|python|node|bot|crawl|spider|headless|monitor|uptime|httpie/.test(ua);
}

export default {
  async fetch(request: Request, env: Env, ctx: ExecutionContext): Promise<Response> {
    const url = new URL(request.url);
    const now = Math.floor(Date.now() / 1000);

    if (url.pathname === '/api/health') {
      return new Response(JSON.stringify({ ok: true, service: 'sheetfix', ts: now }), {
        headers: { 'Content-Type': 'application/json; charset=utf-8' },
      });
    }

    if (url.pathname === '/api/stats') {
      const { results } = await env.DB.prepare('SELECT key, count, updated_at FROM page_hits').all<{
        key: string;
        count: number;
        updated_at: number;
      }>();
      const map = Object.fromEntries(results.map((r) => [r.key, r.count]));
      const humanViews = map['human_views'] ?? 0;
      const botOrProbeHits = map['bot_or_probe_hits'] ?? 0;
      return new Response(
        JSON.stringify({
          ok: true,
          humanViews,
          botOrProbeHits,
          totalHits: humanViews + botOrProbeHits,
          ts: now,
        }),
        { headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' } }
      );
    }

    if (url.pathname === '/robots.txt') {
      return new Response('User-agent: *\nAllow: /\nSitemap: ' + url.origin + '/sitemap.xml\n', {
        headers: { 'Content-Type': 'text/plain; charset=utf-8' },
      });
    }

    if (url.pathname === '/sitemap.xml') {
      return new Response(
        `<?xml version="1.0" encoding="UTF-8"?><urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9"><url><loc>${url.origin}/</loc></url></urlset>`,
        { headers: { 'Content-Type': 'application/xml; charset=utf-8' } }
      );
    }

    if (url.pathname === '/' && request.method === 'GET') {
      const key = isAutomatedRequest(request, url) ? 'bot_or_probe_hits' : 'human_views';
      ctx.waitUntil(
        env.DB.prepare('UPDATE page_hits SET count = count + 1, updated_at = ? WHERE key = ?').bind(now, key).run()
      );
    }

    if (url.pathname === '/csv-dedupe-merge-tool.html' && request.method === 'GET') {
      const key = isAutomatedRequest(request, url) ? 'bot_or_probe_hits' : 'human_views';
      ctx.waitUntil(
        env.DB.prepare('UPDATE page_hits SET count = count + 1, updated_at = ? WHERE key = ?').bind(now, key).run()
      );
      return new Response(CSV_TOOL_PAGE, {
        headers: { 'Content-Type': 'text/html; charset=utf-8' },
      });
    }

    return new Response(HTML_PAGE, {
      headers: { 'Content-Type': 'text/html; charset=utf-8' },
    });
  },
};

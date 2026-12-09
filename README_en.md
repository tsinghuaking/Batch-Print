English | [简体中文](README.md)

<div align="center">
  <img src="docs/logo.png" alt="Batch Print Tool" width="260">
</div>

<div align="center">

![License](https://img.shields.io/badge/License-MIT-green.svg)
![Python](https://img.shields.io/badge/Python-3.8%2B-blue.svg)
![OS](https://img.shields.io/badge/OS-Windows-blue.svg)
[![Release](https://img.shields.io/github/v/release/tsinghuaking/Batch-Print?label=Release)](https://github.com/tsinghuaking/Batch-Print/releases)
[![Download](https://img.shields.io/github/downloads/tsinghuaking/Batch-Print/total?label=Downloads)](https://github.com/tsinghuaking/Batch-Print/releases)

</div>

## Introduction

**Batch Print Tool** is a small local utility for Windows that batch-prints **Word / Excel / PDF** files,
with per-file control over **duplex / simplex, copies, color / monochrome, and page ranges**.
Everything runs on your own machine — no file is ever uploaded to any network.

> Why this exists: Windows' built-in right-click "Print" cannot configure these details per file. This tool puts
> them all in one web page — pick your settings once and hit "Print".

Key features:

- 📄 **PDF / Word(.doc/.docx) / Excel(.xls/.xlsx) / PPT(.ppt/.pptx)** (PPT upload and printing fully work since V1.7) — Word/Excel/PPT print via local Microsoft Office directly, and PDF via the system's default PDF reader (V2.0, requires Adobe / Edge / Chrome / WPS or any reader with print support). No intermediate conversion.
- 🖨️ **Per-file settings**: duplex (long-edge / short-edge flip), copies, color / monochrome, page range (e.g. `1-3`, `1,3,5-7`)
- 📋 **Tabular task list**: auto-sorted by filename; columns for index, file, duplex, copies, color, page range, **real-time page count**, status
- 🎯 **Global + per-file control**: set defaults in the "Global settings" row and click "Apply to all", or tweak any single row
- ⚫ **Monochrome by default**: newly added files print in black & white to avoid wasting color ink
- 💾 **Remember the default printer**: click "Set as default" and it is auto-selected next time — no more dropdown hunting
- 🔄 **One-click reprint of failures**: failed files are marked red; the "Reprint failed files" button retries just those — no need to start over
- ✅ **Honest status feedback (V1.8)**: it no longer counts as success just because the job was submitted. The app checks the Windows print queue and only shows green "Done" when the job really printed. If the printer is disconnected, offline, paused, out of paper, jammed, or the job never reached the queue, the row turns red "Failed" with the reason (hover the status cell for the full message)
- 🛑 **Pre-print check + virtual printer block**: offline / paused / no paper / jam / no toner are rejected up front; save-to-file targets like Microsoft Print to PDF, WPS PDF and XPS Document Writer are rejected with a hint to pick a real printer
- 🎨 **Modern UI**: Neve-inspired design, Apple system font stack, custom rounded overlay dropdowns (no layout shift, no native browser dropdowns), soft palette, with a header logo and "Batch Print 批量打印工具" title
- 🔗 **Header shortcut button**: a single GitHub button on the top-right to open the project repository
- 🪟 **No black window, opens in your browser**: built only on the Python standard library (no third-party web framework); the
  printing is done by your local Office and WPS, so no extra engine is bundled — double-click opens the page in your system's default browser (no console window),
  and the "Exit program" button on the top-right stops the service.
- ⚡ **Faster prints**: calls your local Office and WPS directly — no intermediate conversion; WPS reuses its instance, so batch jobs get faster

## Preview

<div align="center">
  <img src="docs/preview.png" alt="UI preview (V2.0)">
</div>

## Quick Start (regular users, recommended)

1. Download **`BatchPrint.exe`** from [Releases](https://github.com/tsinghuaking/Batch-Print/releases)
   (single file, with the local print capability built in, ~16MB).
2. **Double-click** `BatchPrint.exe`:
   - It opens the print page in your system's default browser automatically (no black box);
   - If it doesn't open, visit `http://127.0.0.1:5001` manually.
3. When done, click "Exit program" on the top-right to close the window and stop the service.

> If port `5001` is already taken (a previous instance is running), the app simply opens your browser to the
> existing service instead of starting a second one.

## How to use

1. **Pick a printer**: choose a real printer from the top dropdown; click "Refresh" to re-scan; click "Set as default" for your usual one.
2. **Upload files**: click the dashed box or drag files in — multiple PDF / Word / Excel at once; files are auto-sorted by name and the table shows the real-time page count for each.
3. **Set options**:
   - Same for all: choose in the "Global settings" row, then click "Apply to all";
   - Per file: edit each row in the table;
   - Page syntax: `1-3` (pages 1–3), `1,3,5-7` (specific pages), empty = all pages.
4. **Print**: click "Print":
   - PDFs go to local WPS for silent printing, Word/Excel/PPT to local Office; no intermediate conversion;
   - Each row updates live to "Done / Failed";
   - If any fail, click "Reprint failed files" to retry only those.
5. **Inspect the log**: the log panel below the page shows the printer, settings and return for each submission; failures include the error detail for easier debugging.

## Run from source (developers)

```bash
pip install -r requirements.txt
python app.py
# open http://127.0.0.1:5001 in your browser
```

## Build the exe

```bash
pip install pyinstaller pywin32 pypdf
python build_exe.py
```

Output: `dist/BatchPrint.exe`. The script uses `--add-data` to embed `templates/` and `assets/`
into the exe, so distribution needs only that one file (self-contained, double-click to run).

> Note: GitHub's web upload caps attachments at 25MB. Publish via the CLI instead:
> `gh release create vX.Y "dist/BatchPrint.exe"` (uses the uploads API, supports up to 2GB).

## Project layout

```
批量打印工具/
├── app.py              # web service (Python stdlib http.server, no third-party deps)
├── print_core.py       # print core: enumerate printers / local Office direct print / WPS PDF print
├── templates/
│   └── index.html      # web UI
├── requirements.txt
├── build_exe.py        # build script
├── LICENSE
└── .gitignore
```

## FAQ

**1. Nothing prints / it reports failure?**
- Make sure you selected a **real printer**. "Microsoft Print to PDF / WPS PDF / Adobe PDF" are virtual printers that
  pop a "Save As" dialog and don't suit silent batch printing.
- In Windows Settings → Printers, check whether the printer is "Paused" or "Offline".
- If a previous print job is stuck in the queue, clear the queue before retrying.

**2. The "WPS PDF" printer name shows garbage characters?**
That's a bad name WPS wrote into the system at install time (not a bug here), and it's a virtual printer — don't use it for real prints.

**3. What do I need to print Word / Excel / PPT?**
Just have Microsoft Office (Word/Excel/PowerPoint) installed locally. The tool prints through Office's built-in COM interface directly — no intermediate conversion. PDF printing relies on the system's associated PDF reader (e.g. Edge, Adobe Acrobat) — no extra install needed.

**4. Where do uploaded files go?**
They are temporarily stored in `%USERPROFILE%/.batch_print/uploads/` and are not auto-deleted after printing — clean up manually if needed.

**5. The printer does nothing / is super slow?**
- The first time you switch printers, the app enumerates all system printers (~1–2s) and caches the list for 120 seconds;
- The tool calls your local Office / WPS directly, so paper usually comes out fast; if nothing happens, make sure you selected a real printer and it is not "Paused / Offline". If WPS is hung, end all WPS processes in Task Manager and retry;
- Virtual printers (Microsoft Print to PDF / WPS PDF / Adobe PDF) pop a "Save As" dialog and don't suit silent batch printing.

**6. It is a real printer, so why does it say "Failed"?**
Since V1.8 the status reflects the real print queue instead of always reporting success. Common causes:
- Printer is off, unplugged, or its network address changed (Windows reports it as offline);
- Out of paper, paper jam, open cover, empty toner;
- Old failed jobs are stuck in the queue - clear them in Windows "Printers & scanners -> Open print queue";
- The PDF was intercepted by its associated app (e.g. Edge) which popped a print dialog instead of printing:
  try another PDF reader, or print once manually to confirm it works.
Hover the status cell for the full reason; details are also in the log.

## Changelog

### V2.0 (2026-12-09)
- **PDF now prints via the system default reader**: no longer depends on WPS. Uses `os.startfile` to call the system's default PDF reader's print verb — works on any machine with Adobe / Edge / Chrome / WPS or any print-capable reader installed
- **Removed WPS dependency**: deleted all WPS-related code (WPS path lookup, registry query, install-dir scan), making the exe lighter
- **Compatibility hint**: if the default PDF app doesn't support printing, the app clearly prompts the user to change the default program

### V1.9 (2026-11-17)
- **PDF now prints via WPS**: no longer relies on the system-associated PDF reader's "print" verb. Printing works even if the default PDF app is something like KillerPDF with no print capability
- **Fixed completion detection**: job-ending states ("deleted" / "printed") are no longer mistaken for failures, so a normal print reliably shows green "Done"
- **WPS instance reuse**: the app no longer force-kills WPS after printing (doing so broke its single-instance IPC and blocked later jobs), making batch printing faster and steadier

### V1.8 (2026-10-28)
- **No more fake success**: previously any submitted job showed "Done" even with no printer attached.
  Now the app checks the Windows print queue and only reports "Done" when the job really entered the queue and finished
- **Pre-print check**: offline / paused / no paper / jam / open cover / no toner are rejected immediately
- **Virtual printer block**: save-to-file targets (Microsoft Print to PDF, WPS PDF, XPS Document Writer) are rejected with a hint
- **Batch stop-loss**: after 2 consecutive failures the remaining files are skipped and logged as such
- **Hover for reason**: the status cell shows the full failure reason on hover

### V1.7 (2026-10-28)
- **Real PPT support**: `.ppt/.pptx` were documented but rejected on upload; now accepted and printed by local PowerPoint
- **Fixed PPT page-range printing**: the old call passed a wrong argument and failed; page ranges are now submitted per segment, same as Word/Excel
- **Removed WeChat and Xiaohongshu buttons**: only the GitHub button remains in the header
- **Dead code cleanup**: dropped leftover SumatraPDF / LibreOffice implementations (`print_pdf`, `build_settings`, `find_soffice`, ...)
- **Smaller exe**: 20.7MB -> 16.1MB (excluded unused PIL / numpy)
- **Docs**: fixed the Python badge (3.8+), updated PPT notes and added this changelog

### V1.6 (2026-08-19)
- Switched to local Office direct printing + system PDF reader "right-click print"; dropped SumatraPDF / LibreOffice

### V1.5 (2026-08-18)
- Neve-style UI overhaul, tabular task list, one-click reprint of failed files

### V1.0 (2026-08-18)
- First usable release

## Third-party licenses

- This tool uses only the Python standard library (no Flask or other web framework) for the web service; printing is done by the local Office and WPS, with no bundled third-party print engine.
- Released under the [MIT License](LICENSE).

## License

Released under the [MIT License](LICENSE).

<p align="center"><img src="docs/banner.png" alt="A.S.D Excel" width="760"></p>

# A.S.D Excel

A spreadsheet for Windows and Android phones with a familiar ribbon layout, Microsoft Excel (.xlsx) and CSV support, 300+ functions, live pivot tables, charts, filters, conditional formatting, templates, printing and a built-in AI data assistant. It's the companion to [A.S.D Wordprocessing](https://github.com/alastairstewartduncan/asdwordprocessing) and shares its look, settings and AI providers.

## Features

**Sheets and editing**
- Ribbon with Home, Insert, Page Layout, Formulas, Data, Review, View and AI tabs, a quick access toolbar, a File backstage, sheet tabs and a status bar with Sum, Average and Count of the selection.
- Fast grid for up to 1,048,576 rows × 16,384 columns: type straight into cells, F2 to edit, Enter/Tab to move, Ctrl+arrows to jump, Shift to extend, Ctrl+click for several ranges.
- Formula bar and Name Box, function autocomplete with argument hints, click or arrow to point at references, F4 to cycle `$`.
- Fill handle (series of numbers, dates, weekdays, months, "Item 1"…), Fill Down/Right, Fill Series, AutoSum.
- Copy, cut and paste within the app and with Excel, Word and the web (values, formulas, formats, transpose, column widths).
- Insert/delete rows, columns and cells, resize and AutoFit, hide/unhide, merge & centre, freeze panes, zoom.
- Multiple sheets: add, rename, duplicate, colour, drag to reorder, cross-sheet formulas (`=Sheet2!B4`).
- Undo and redo for everything (Ctrl+Z / Ctrl+Y).

**Formulas** — maths, statistics, logic, text, dates and times, lookups (XLOOKUP, VLOOKUP, INDEX/MATCH, FILTER, SORT, UNIQUE…), information and finance (PMT, NPV, IRR…), engineering, with defined names and the Excel error values. Results that fill several cells spill, as in Microsoft 365, and LET, LAMBDA, MAP, REDUCE, GROUPBY, PIVOTBY, TEXTSPLIT, VSTACK, REGEXEXTRACT and the rest of the newer functions are there. Insert Function (Shift+F3) lists them all with help.

**Formatting** — fonts from your PC, sizes, bold/italic/underline/strike, font and fill colours, borders, alignment, wrap, indent, number formats (currency in £ by default, accounting, dates in UK format, percentages, fractions, custom codes), Format Cells (Ctrl+1), Format Painter, cell styles, Format as Table and conditional formatting (highlight rules, top/bottom, data bars, colour scales, icon sets and your own formulas).

**Data** — sort (with several levels), AutoFilter drop-downs with search, remove duplicates, text to columns, find & replace (with wildcards, across the workbook), Go To Special, notes and links. Data Validation gives cells a drop-down list (Alt+Down, with search for long lists) or limits what can be typed.

**Pivot tables** — Insert ▸ PivotTable makes a summary on a new sheet and opens a pane to choose the rows, columns, values, filter and order. The table is a formula, so it's always up to date: there's no Refresh button to forget.

**Workbook Check** — finds errors, formulas that break the pattern of their neighbours, numbers typed over formulas, totals that miss a row, numbers stored as text and stray spaces, and fixes most of them with one click.

**Goal Seek** — finds the input that makes a formula give the result you want.

**Charts** — column, bar, line, area, pie, doughnut and scatter charts from your data. Move, resize and edit them; they're saved as real Excel charts, printed and exported to PDF, and charts made in Excel open here too. Sparklines draw a tiny line, column or win/loss chart inside a cell.

**Files**
- Open: Excel workbooks (.xlsx, .xlsm), Excel templates (.xltx, which open as a new copy), Excel 97-2003 (.xls), Excel binary (.xlsb), OpenDocument (.ods, .fods), Apple Numbers, XML Spreadsheet 2003, SYLK, DIF, dBASE, CSV and tab-separated text. Drag a file onto the window to open it.
- Save and export: Excel (.xlsx) by default, plus Excel template (.xltx), OpenDocument (.ods, .fods), Excel 97-2003 (.xls), Excel binary (.xlsb), CSV, tab-separated text, web page (.html) and PDF. Save As has a file type list with Excel first.
- Only Excel (.xlsx and .xltx) keeps everything. OpenDocument keeps values and formulas; .xls and .xlsb keep values, with formulas saved as their results; fonts, colours, borders, charts and notes aren't kept in any of them. Saving a file that's in one of these formats offers to save an Excel copy instead. The other formats use [SheetJS](https://sheetjs.com), loaded only when needed.
- Excel files keep values, formulas, styles, number formats, merges, column widths, row heights, frozen panes, conditional formatting, data validation, charts, sparklines, filters, notes, links, defined names, hidden sheets, page setup and tab colours.
- When a workbook holds something the app can't keep (macros or pictures, say), it tells you what, turns AutoSave off for that file and offers to save a copy instead of changing the original.
- Print with page size, orientation, margins, print area, fit to page width, gridlines, headings, headers and footers, and a live preview.

**AI assistant** (Ctrl+Shift+A)
- Write a formula from a description, explain (and fix) the formula in a cell, analyse data or pull out key insights, clean up messy data, suggest and insert a chart, and create whole tables from a prompt. Results go straight into the sheet with one click.
- The same choice of AI services as A.S.D Wordprocessing: Claude, OpenAI, Google Gemini and Gemma, OpenRouter (many free models), Groq, Mistral, DeepSeek, xAI, any OpenAI-compatible service, or fully offline with [Ollama](https://ollama.com) or [LM Studio](https://lmstudio.ai). Keys are stored encrypted with Windows data protection.

**Templates** — monthly budget (with chart), invoice with VAT, expenses tracker, to-do list, loan calculator with repayment schedule and weekly timesheet.

**Safety and speed** — AutoSave (for workbooks saved as .xlsx), crash recovery and version history (a snapshot on every save, last 50 kept), command palette (Ctrl+Shift+P), dark mode, full screen, automatic updates.

## Install

Download the latest installer (`ASD-Excel-Setup-x.y.z.exe`) or the portable `.exe` from the **Actions** tab (latest "Build Windows app" run ▸ Artifacts) or from **Releases**.

The installer isn't code-signed yet, so Windows SmartScreen may warn you the first time. Choose **More info ▸ Run anyway**.

## Android phone app

The same app, with the same formula engine, file support, templates and AI assistant, laid out for a phone:

- The ribbon sits at the bottom within reach of your thumb; tap the open tab to fold it away. Undo, redo, save, AI and a menu are in the green bar at the top.
- **Touch:** swipe to scroll, pinch to zoom, tap a cell to select it, tap it again (or double-tap) to type. Drag the round handle to select more cells, drag across the row or column headings to select rows or columns, and press and hold for the cell menu (cut, copy, paste, insert, delete, sort, filter, notes, AI). The back button closes menus, dialogs and panes.
- **Files:** opens .xlsx, .xlsm, CSV and text files from the phone, Google Drive or any file app, and from email attachments or the Files app with **Open with A.S.D Excel**. Saves into **Documents ▸ A.S.D Excel** (visible in the Files app). **Share a copy** sends the workbook by email, WhatsApp, Drive and so on.
- **Print or save as PDF** uses Android's own print screen.
- AI keys are kept in the app's private storage on the phone.

### Install on your phone

1. On your phone, open the repository's latest **Release** and download `ASD-Excel-x.y.z.apk` (or download the "ASD-Excel-Android" artifact from the latest "Build Android app" run in **Actions** and unzip it).
2. Open the downloaded file. Android asks you to allow installing apps from your browser or Files app the first time; allow it and tap **Install**.
3. The app checks GitHub releases when it starts and offers newer APKs as they come out.

Needs Android 8 or newer.

### Signing

Android only installs an update over the app when both are signed with the same key. Add the key to the repository once under **Settings ▸ Secrets and variables ▸ Actions**: `ANDROID_KEYSTORE_BASE64` (the keystore file, base64), `ANDROID_KEYSTORE_PASSWORD` and `ANDROID_KEY_ALIAS` (plus `ANDROID_KEY_PASSWORD` if the key has its own password). Without them, the workflow signs with a temporary debug key and warns.

## Set up the AI assistant

Open **AI ▸ AI Settings** (or click the provider name at the top of the AI pane) and pick a provider.

| Free options | How |
|---|---|
| Google Gemini and Gemma | Free key from [Google AI Studio](https://aistudio.google.com/apikey), no card needed. |
| OpenRouter | Free account and key from [openrouter.ai](https://openrouter.ai/keys). Tick **Free models only** and press **Load models**. |
| Groq, Mistral | Free tiers; get a key from their consoles. |
| Ollama | Install [Ollama](https://ollama.com), then choose a model under **Download a free model**. Runs offline. |
| LM Studio | Load a model and start the local server, then press **Load models**. Runs offline. |

Paid: Claude ([console.anthropic.com](https://console.anthropic.com)), OpenAI ([platform.openai.com](https://platform.openai.com/api-keys)), DeepSeek, xAI. Press **Load models** to see every model your key can use, or type any model name.

The AI sees the selected cells (or the table around the active cell, up to 250 rows) only when you ask it something.

## Updates

The installed app checks GitHub releases when it starts and every few hours, downloads new versions in the background and offers **Restart to update**. You can also use **View ▸ Check for Updates**. The portable app tells you when a new version is out and links to the download.

## Develop

Requires Node.js 22+.

```bash
npm install
npm run dev          # build and launch the app
npm test             # unit tests (formula engine, number formats, xlsx/csv round trips)
npm run test:e2e     # launches the app and exercises the UI (Linux needs xvfb-run)
npm run dist         # build the Windows installer into release/ (run on Windows)

# Android (needs Node.js 24+, Java 21 and the Android SDK)
npm run test:mobile  # builds the phone version and drives it in a phone-sized touch browser
npm run android:sync # build the phone version into android/ (then open android/ in Android Studio)
npm run android:apk  # build a release APK into android/app/build/outputs/apk/release
```

The Android app is a [Capacitor](https://capacitorjs.com) wrapper round the same page as the Windows app: `src/mobile` replaces Electron's bridge (files, settings, printing, sharing, AI) and adds the phone styles, and `android/` holds the native project, including a small plugin for printing, links and files opened from other apps.

To publish a new version, bump `version` in `package.json`, then create a release on GitHub (Releases ▸ Draft a new release, with a new tag such as `v0.2.0`). The workflows build the Windows installer, the portable app and the Android APK and attach them to the release.

Project layout:

| Path | What's there |
| --- | --- |
| `src/main` | Electron main process: window, file dialogs, printing/PDF, settings, AI calls, updates |
| `src/preload` | The safe bridge between the page and the main process |
| `src/renderer/engine` | The spreadsheet engine: addresses, formula parser and evaluator, functions, number formats, workbook model with undo |
| `src/renderer/grid` | The canvas grid, selection and the cell editor / formula bar |
| `src/renderer/io` | Excel (.xlsx) reading and writing, CSV/TSV and HTML |
| `src/renderer/features` | Charts, filters, conditional formatting, templates, updates |
| `src/renderer/ui`, `panels` | Ribbon, backstage, sheet tabs, command palette, AI pane |
| `test` | Unit tests and the end-to-end smoke test |

## Known limitations

- Macros (VBA), pictures, shapes, slicers, links to other workbooks, data connections, sheet protection and row/column groups aren't kept. The app lists them and asks before saving over a file that has them.
- Pivot tables made in Excel open as their figures. Excel tables open as ordinary ranges, and formulas that use them still work.
- Charts that combine two kinds open as one kind, and kinds the app doesn't draw (such as maps, treemaps and waterfalls) aren't kept.
- Pivot tables made here need a version of Excel with GROUPBY and PIVOTBY (Microsoft 365) to recalculate; older versions show the saved figures.

Excel is a trademark of Microsoft Corporation. This project is not affiliated with Microsoft.

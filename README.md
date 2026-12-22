# BGA Ballout Viewer

View a BGA ballout from a CSV or Excel file, set the voltage of each bank and the net of each ball.

## Build

```
make          # -> dist/bga_viewer.html
make test     # build and run the browser tests
make exe      # build the desktop app -> desktop/target/release/bga_viewer(.exe)
make clean
```

A prebuilt copy is committed as `dist/bga_viewer.html`: just download and open it.

The output is one fully self-contained HTML file (styles, script, the SheetJS library and the
demo data are all inside it). It makes no network requests: copy it anywhere and open it in a browser.

The tests need Node 22+ and Playwright, once: `npm install && npx playwright install chromium`.
The viewer itself needs neither.

## Desktop app

`bga_viewer.exe` is the same page in its own window (using [Tauri](https://tauri.app)), working on the file itself:

- Open a file with the button, by dropping it, with *Open with…* or as `bga_viewer.exe file.xlsx`.
- **Save** (Ctrl+S) writes the nets and voltages into the file. The first save after opening keeps the
  previous version next to it as `<name>.bga-backup.<ext>` (replacing an older backup).
- When another program changes the file, it is reloaded; with unsaved changes the app asks first.
- `.xls` and `.ods` files can only be saved as a copy.
- While Excel has the file open, Windows usually doesn't let the app save it: close it in Excel first.

Every push builds the exe on GitHub: *Actions* → latest *build* run → *Artifacts* → `bga_viewer-windows`.
It needs no installation, only the WebView2 runtime (part of Windows 11 and of most Windows 10 systems).
It is not signed, so Windows may warn when it is first started.

To build it yourself, install [Rust](https://rustup.rs) and run `cargo build --release` in `desktop/`
(on Linux also `libwebkit2gtk-4.1-dev`).

## Layout

```
src/
  index.html               page markup; links the files below
  style.css
  app.js                   the application
  desktop.js               open, save and reload in the desktop app
  csv_patch.js             edits single fields of a CSV file, keeping everything else
  xlsx_patch.js            edits single cells inside an .xlsx file, keeping everything else
  demo_*.csv               demo packages (BGA, VBGA, irregular, staggered, rectangular,
                           two-die SiP, WLCSP, large, messy data); used by the tests
  vendor/xlsx.full.min.js  SheetJS (Apache-2.0, see vendor/xlsx.LICENSE)
desktop/                   the desktop app (Rust): window, dialogs, reading and saving files
tests/                     browser tests of the built file (open, edit, export, desktop app)
Makefile                   inlines every linked file into dist/bga_viewer.html
```

`make` replaces each whole-line `<link rel="stylesheet" href=…>`, `<script src=…></script>` and
`<script … data-src=…></script>` in `src/index.html` with the file's contents. Add new files the
same way and list them in `SOURCES` in the Makefile.

`src/index.html` also opens directly while editing.

## Features

- CSV/TSV or Excel input; choose the sheet, header row and columns: X, Y, Pin, Bank, and optional
  Name (pin name), Alt (comma-separated alt names), Net and Voltage. Name and Alt are shown as they are in the file.
- A file without X/Y columns (e.g. an FPGA vendor's pinout) can be drawn from its ball names (A1, A2, B1…). The viewer
  asks first: the balls are evenly spaced, which doesn't match staggered or variable-pitch packages.
- Each ball has a **voltage**, which comes from its bank, and its own **net**.
  - Click a ball, or drag a box around several (Ctrl+click adds or removes one), and set their net
    in the panel on the right. What you typed is applied when you go on; Esc discards it.
  - Set bank voltages in the Banks list on the right. A bank has one voltage: if the file has different ones,
    a warning is shown and saving writes the most common one to all its balls.
  - Click a bank or net in the lists to highlight its balls, Ctrl+click to highlight several; *Show all* ends it.
  - The eye next to a net hides its balls (e.g. GND): only faint circles remain, which can't be clicked or box-selected.
    This only changes the view, not the file.
  - Undo and redo.
- **Stateless** (in the browser): nothing is stored in the browser. The file is the only state:
  - Opening reads nets from the Net column and bank voltages from the Voltage column (if present).
  - **Export** downloads a copy (`<name>_export.<ext>`, same format and separator) with Net and Voltage filled in,
    adding each column if it is missing and you entered something for it. In `.xlsx` and `.xlsm` files only the edited cells change;
    formatting, charts, images, macros and other sheets stay as they are, and so do the encoding,
    quoting and line endings of text files. `.xls` and `.ods` files keep
    all sheets, rows, columns and formulas, but lose their formatting, charts and images (SheetJS
    limitation). The original file is never changed.
  - Changes not yet exported are counted next to the file name; closing the page or opening
    another file asks first.
- Orientation: say how the file is drawn (top/bottom view, Y up/down), then view as top or
  bottom and rotate in 90° steps.
- Variable-pitch packages: each ball is sized from its own spacing, so fine-pitch areas never overlap.
- Find by pin, name, alt name or net.

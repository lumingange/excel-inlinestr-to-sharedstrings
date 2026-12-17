# ExcelFastFix

## Excel imports into memoQ show 0 words and empty cells?

Opening and saving the workbook in Excel makes it work? Then the cells use **inline strings** (`inlineStr`),
which the translation tool's Excel filter cannot read. This tool batch-converts inline strings to shared
strings (same result as saving in Excel) — double-click to run, no Excel needed, about 4 ms per file.

Convert cells stored as **inline strings** (`t="inlineStr"`) in an XLSX workbook into
**shared strings** (`t="s"`), so that memoQ's **Multilingual Delimited Text** filter can read them
(without it, such cells import as empty and the word count is 0).

It rewrites the XLSX structure directly — **Microsoft Excel is not required**.

**Chinese:** [README.md](README.md)

## Features

- Finds every `t="inlineStr"` cell, moves the text into `xl/sharedStrings.xml` (deduplicated),
  rewrites the cell as `t="s"` + index; handles non-standard sheet filenames and namespace-prefixed XML tags (e.g. `<x:c>`, `<x:t>`).
- Creates `xl/sharedStrings.xml` when missing and adds the required `[Content_Types].xml` and
  `xl/_rels/workbook.xml.rels` entries.
- Leaves styles, formulas, charts, and merged cells untouched by default; **source files are never modified**.
- **Optional cleanup for irregular Excel files** (opt-in, off by default):
  - **Unmerge cells & fill value**: removes `<mergeCells>` and copies the top-left value into every cell in each merged range.
  - **Remove top empty rows**: deletes leading blank rows so the first non-empty row becomes row 1 (required by memoQ Multilingual Delimited Text header detection).
  - **Skip top N rows**: deletes the first N rows (e.g. title/instruction banners), combinable with trimming leading empty rows.
- **Cross-platform & GUI/CLI**: Windows GUI + CLI (`ExcelFastFix.exe` / `ExcelFastFix_EN.exe`), cross-platform zero-dependency Python 3 CLI (`cli/excel_fast_fix.py`), and a double-click macOS launcher (`mac/ExcelFastFix.command`).

## Requirements

- **Windows**: Windows 10 / 11 with .NET Framework 4.x (built-in); Microsoft Excel is **not** needed
- **macOS / Linux (cross-platform CLI)**: Python 3 (standard library only, no third-party packages or Excel needed)

## Usage

### Windows GUI
1. Run `dist\ExcelFastFix.exe` (Chinese UI) or `dist\ExcelFastFix_EN.exe` (English UI)
2. Drag an xlsx file or folder onto the dashed box (or use "Select Folder" / "Select Files")
3. Choose an output folder (keep it separate from the source) and optionally enable cleanup checkboxes
4. Click Start
5. Import the files from the output folder into memoQ with the Multilingual Delimited Text filter

### macOS (zip package)
**Download:** [`dist/ExcelFastFix-macOS-2.7.zip`](dist/ExcelFastFix-macOS-2.7.zip) (or download the whole repository).

**The macOS edition is not an exe / app installer**; after extracting, keep the `cli/` and `mac/`
folders in their relative positions.

1. Check `python3`: run `python3 --version` in Terminal; if missing, run `xcode-select --install` or install Python 3 from python.org
2. Extract the zip (or download the repository)
3. Double-click `mac/ExcelFastFix.command`; on first run, right-click → Open if Gatekeeper prompts, or run `chmod +x mac/ExcelFastFix.command`
4. Pick files/folder, output location, and optional cleanup options via native dialogs

You can also run the Python CLI directly in Terminal:
```bash
python3 cli/excel_fast_fix.py --in input_dir --out output_dir --memoq-clean
```

### CLI mode (Windows / macOS / Linux)
```bash
# Windows
dist\ExcelFastFix_EN.exe --in input_dir --out output_dir --memoq-clean --overwrite

# macOS / Linux / Windows (Python 3)
python3 cli/excel_fast_fix.py --in input_dir --out output_dir --memoq-clean --overwrite

# Skip 1 title row + trim leading blank rows + unmerge & fill
python3 cli/excel_fast_fix.py --in sample.xlsx --out fixed.xlsx --unmerge --skip-top-rows 1 --trim-top-empty --overwrite
```

## Why

XLSX cells can store text as shared strings (`t="s"`), formula results (`t="str"`) or inline strings
(`t="inlineStr"`). memoQ's Multilingual Delimited Text filter handles the first two but not inline
strings, so those cells come in empty (0 words) and some files also fail on export. Feishu/Lark
exports use inline strings. This tool performs the inlineStr → shared strings conversion outside memoQ.
See [docs/CODE_NOTES.zh-CN.md](docs/CODE_NOTES.zh-CN.md) (Chinese).

## Repository layout

| Path | Description |
|---|---|
| `src/XlsxFixCore.cs` | Shared C# conversion, irregular Excel cleanup, and CLI runner |
| `src/ExcelFastFix.cs` | Chinese UI source (C#, .NET Framework 4.x) |
| `src/ExcelFastFix_EN.cs` | English UI source (UI text/font differ only) |
| `cli/excel_fast_fix.py` | Cross-platform Python 3 CLI (stdlib only; macOS / Windows / Linux) |
| `mac/ExcelFastFix.command` | macOS double-click launcher (native Finder dialogs) |
| `tests/test_excel_fast_fix.py` | Regression test suite (`mc:Ignorable`, unmerge fill, row shifting, etc.) |
| `dist/ExcelFastFix.exe` | Chinese UI build |
| `dist/ExcelFastFix_EN.exe` | English UI build |
| `dist/ExcelFastFix-macOS-2.7.zip` | macOS package (`cli/` + `mac/` + samples + `README-macOS.md`; requires Python 3) |
| `build.ps1`, `build.bat` | Build scripts (.NET Framework 4.x `csc`) |
| `docs/USAGE.en.md` | Usage guide (English) |
| `docs/USAGE.zh-CN.md` | Usage guide (Chinese) |
| `docs/CODE_NOTES.zh-CN.md` | Code notes (Chinese) |
| `examples/` | Synthetic samples (see `examples/README.md`) |
| `CHANGELOG.md` | Change history |

## Build

```
powershell -ExecutionPolicy Bypass -File build.ps1
```

## Verify

Import the converted file into memoQ with the Multilingual Delimited Text filter:
if words are counted, the fix worked; if it is still 0, something else is involved.

## Known limits

- Files over 120 MB are skipped (the whole XML is loaded into memory)
- Legacy binary `.xls` / `.xlsb` files are rejected with an error message
- Encrypted / password-protected xlsx files fail
- Rich-text runs (`<r>`) are flattened to plain text (translation is unaffected)
- Top-row removal (`--trim-top-empty` / `--skip-top-rows`) shifts by Excel row number and updates row numbers, cell refs, `dimension`, `mergeCells`, and `autoFilter`; formulas, defined names, conditional formatting, data validations, hyperlinks, and Excel Tables are not rewritten, so use it on plain source/translation tables
- Unmerge-and-fill (`--unmerge`) copies cached `<v>` values rather than `<f>` formulas from merged top-left cells to avoid broken relative references

## License

[MIT](LICENSE)

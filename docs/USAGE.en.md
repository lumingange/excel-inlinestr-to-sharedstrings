# ExcelFastFix (English UI edition) — Usage Guide

**File:** `dist\ExcelFastFix_EN.exe` (about 47 KB, English UI)
**Chinese UI:** `dist\ExcelFastFix.exe` (about 46 KB, same features)

**Purpose:** Convert cells stored as inline strings (`t="inlineStr"`) in an XLSX workbook into
shared strings (`t="s"`), so that memoQ's **Multilingual Delimited Text** filter can read them.
Optional cleanup for irregular spreadsheets is also available (unmerge + fill, remove top empty rows,
skip top N rows).

**How it works:** It rewrites the XLSX structure directly; Microsoft Excel is not required.

**Requirements:** Windows 10 / 11 + .NET Framework 4.x (included); no Excel needed.
**macOS / Linux:** use the zero-dependency Python 3 CLI (`cli/excel_fast_fix.py`); on macOS there is also
`dist\ExcelFastFix-macOS-2.7.zip` (double-click launcher `mac/ExcelFastFix.command`, CLI, and instructions).
Extract it keeping the `cli/` and `mac/` folders; Python 3 is required. See the repository `README.md`
for full CLI parameters.

---

## Usage

```
1. Double-click ExcelFastFix_EN.exe
2. Select the source folder (or Select Files / drag & drop)
3. Select the output folder (keep it separate from the source folder)
4. Optionally tick the cleanup options / set the number of top rows to skip
5. Click Start
6. Import the files from the output folder into memoQ
```

**Selection options**

| Method | Result |
|---|---|
| Drag files or folders onto the dashed box | Files → only those; Folder → recursive |
| Select Folder | Modern Windows folder dialog with an address bar |
| Select Files | Ctrl / Shift multi-select |

**Processing rules**

- Recurses into subfolders and preserves the folder structure (`Preserve subfolder structure`).
- Supports `.xlsx` / `.xlsm`; legacy `.xls` / `.xlsb` fail with a message (save as `.xlsx` first).
- Files that need no conversion are copied to the output folder unchanged.
- Existing output files are skipped by default; tick `Overwrite existing output files` to redo.
- Source files are never modified.

---

## Optional cleanup (off by default)

For irregular source spreadsheets whose header is not on row 1 or that contain merged cells:

| Option | Effect | CLI flag |
|---|---|---|
| Unmerge cells and fill value | Splits merged cells and copies the top-left value into every cell | `--unmerge` |
| Remove top empty rows | Deletes leading empty rows so the first non-empty row becomes row 1 | `--trim-top-empty` |
| Skip top N rows | Removes the first N rows (by Excel row number) | `--skip-top-rows N` |

With these options off, behaviour is identical to the old version (inlineStr → sharedStrings only).
`--memoq-clean` is shorthand for unmerge + remove top empty rows.

**Use only on plain source/translation tables:**
- Row shifting updates row numbers, cell refs, `dimension`, `mergeCells`, and `autoFilter`;
  formula references, defined names, conditional formatting, data validations, hyperlinks, and
  Excel Tables are not rewritten.
- Unmerge-and-fill copies cached `<v>` values rather than `<f>` formulas from merged top-left cells.

---

## What it does / does not do

**Does**

- Finds every `t="inlineStr"` cell.
- Moves the text into `xl/sharedStrings.xml` (deduplicated).
- Rewrites the cell as `t="s"` + index.
- Adds the declarations in `[Content_Types].xml` and `workbook.xml.rels` if missing.
- Supports non-standard worksheet names and namespace-prefixed XML (`<x:c>` / `<x:t>`).
- Leaves everything else (styles, formulas, charts, merged cells) untouched by default.
- Optional: unmerge + fill / remove top empty rows / skip top N rows.

**Does not**

- Change text content.
- Handle legacy `.xls` / `.xlsb` (binary format; rejected with a message).
- Process files over 120 MB (skipped with a message).

---

## CLI and macOS (optional)

**With arguments, the Windows executables run in CLI mode; without arguments, the GUI opens.**

```powershell
# Batch convert + optional cleanup
dist\ExcelFastFix_EN.exe --in input_dir --out output_dir --memoq-clean --overwrite

# Row 1 title, row 2 empty, row 3 header:
dist\ExcelFastFix_EN.exe --in sample.xlsx --out fixed.xlsx --skip-top-rows 1 --trim-top-empty
```

Flags: `--unmerge`, `--trim-top-empty`, `--skip-top-rows N`, `--memoq-clean`, `--overwrite`, `--flat`.

**macOS / Linux:**

```bash
python3 cli/excel_fast_fix.py --in input_dir --out output_dir --memoq-clean --overwrite
```

On macOS you can also double-click `mac/ExcelFastFix.command` and choose input/output via dialogs
(Python 3 is required; no third-party packages).

---

## Known limits

- Files over 120 MB are skipped (the whole XML is loaded into memory).
- Legacy `.xls` / `.xlsb` files are rejected with a message.
- Encrypted / password-protected xlsx files will fail.
- Rich text with multiple runs (`<r>`) is flattened to plain text; formatting is lost
  (no impact on translation, but note it if partial bold inside a cell matters).
- See the cleanup section above for the limits of unmerge / row shifting.

---

## Verify

Import the processed file into memoQ with the **Multilingual Delimited Text** filter:

| Result | Meaning |
|---|---|
| Words are counted | Fixed |
| Still 0 | Other factors are involved |

---

## Source and build

**Source:** `src\ExcelFastFix_EN.cs` (UI) + `src\XlsxFixCore.cs` (shared XML core)

```
csc /target:winexe /out:ExcelFastFix_EN.exe ^
    /r:System.Windows.Forms.dll /r:System.Drawing.dll ^
    /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll ^
    /r:System.Xml.dll /r:System.Xml.Linq.dll ^
    src\ExcelFastFix_EN.cs src\XlsxFixCore.cs
```

**Note:** The Chinese and English editions differ only in UI text/font; conversion logic is shared
in `src\XlsxFixCore.cs`. Use `build.ps1` to rebuild both.

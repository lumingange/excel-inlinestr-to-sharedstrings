# Changelog

## 2.7 — 2026-12-17

### Added
- CLI mode for Windows executables (`ExcelFastFix.exe` / `ExcelFastFix_EN.exe`) with `--in`, `--out`, `--unmerge`, `--trim-top-empty`, `--skip-top-rows`, `--memoq-clean`, `--overwrite`, `--flat`.
- Optional irregular Excel cleanup (opt-in, off by default in both GUI and CLI):
  - Unmerge cells and fill all cells in each merged range with the top-left value.
  - Remove leading empty rows so the first non-empty row becomes row 1 (for memoQ Multilingual Delimited Text header detection).
  - Skip top N rows before trimming leading empty rows.
- Cross-platform zero-dependency Python 3 CLI (`cli/excel_fast_fix.py`) supporting macOS, Windows, and Linux.
- macOS double-click launcher (`mac/ExcelFastFix.command`) using native Finder dialogs.
- macOS zip package `dist/ExcelFastFix-macOS-2.7.zip` (`cli/` + `mac/` + samples + `README-macOS.md`; requires Python 3).

### Fixed
- Extracted shared XML-based core (`src/XlsxFixCore.cs`) using `System.Xml.Linq` to fix `inlineStr` edge cases: non-standard/case-variant worksheet filenames, namespace-prefixed tags (`<x:c>`, `<x:t>`, `<x:si>`), accurate `<sst count>` calculation, safe `rIdSharedStrings` collision handling, and clear rejection of legacy `.xls`/`.xlsb` binary files.

## 2.6 — 2026-12-17

### Added

- English UI build `ExcelFastFix_EN.exe` (same conversion logic).
- `README_EN.md`, `docs/USAGE.en.md`.
- `LICENSE` (MIT), `.gitignore`, `.gitattributes`.
- Synthetic example files (`examples/sample_inlinestr.xlsx`, `examples/sample_converted.xlsx`).

### Changed

- Source and docs renamed to ASCII file names:
  `ExcelFastFix.cs`, `ExcelFastFix_EN.cs`, `docs/USAGE.zh-CN.md`, `docs/USAGE.en.md`,
  `docs/CODE_NOTES.zh-CN.md`, `docs/images/screenshot.png`.
- Namespace renamed to `ExcelFastFix`; output binary renamed to `ExcelFastFix.exe`.
- Customer sample files replaced with synthetic samples.

## 2.6 — 2026-12-09

### Added

- First release (Chinese UI): rewrites the xlsx structure directly (inlineStr → sharedStrings),
  about 4 ms per file, no Microsoft Excel required.

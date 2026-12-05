# Changelog

All notable changes to FastExcelWriterStream will be documented in this file.

## [2.4.0] - 2026-12-05

### Added
- Added `netstandard2.0` support for .NET Framework 4.7.2+ and .NET Core 2.0+.
- Added a `net6.0` build with `DateOnly`/`TimeOnly` detection on .NET 6 and later.
- Run tests on .NET Framework 4.8, .NET 8, and .NET 10 in the release workflow.

## [2.3.1] - 2026-06-21

### Added
- **Multi-targeting**: the library now builds for `netstandard2.1` **and** `net10.0`.
  This makes it usable on **.NET Core 3.1**, .NET 5/6/7/8/9 and .NET 10
  (anything that implements .NET Standard 2.1).

### Fixed
- **Invalid worksheet element order** — when a sheet had both `ColumnsWidth`
  *and* freeze panes / RTL, `<cols>` was written **before** `<sheetViews>`,
  violating the OOXML element-order schema. Excel then showed a
  "We found a problem with some content… recover?" prompt and dropped the
  freeze/RTL settings. `<sheetViews>` is now emitted before `<cols>`.

### Changed
- `DateOnly`/`TimeOnly` automatic type detection in `WriteRow`/`WriteRecords`
  is compiled only on .NET 6+ targets (these types do not exist on .NET Core 3.1).
  On the `netstandard2.1` build they fall through to the default `ToString()` path.
- Replaced `ArgumentNullException.ThrowIfNull` (a .NET 6+ API) with explicit
  null checks so the same code compiles on every target.
- No public API changes; the `net10.0` build is functionally unchanged.

## [2.2.1] - 2026-06-18

### Changed
- Warning-free build: fixed nullable warnings in `SheetWriter` and silenced
  `CS1591` (missing XML doc comments)
- CI workflow updated to `actions/checkout@v5` and `actions/setup-dotnet@v5`
  (Node 24, resolves the Node 20 deprecation warning)

## [2.2.0] - 2026-06-18

### Added
- `WriteDate(DateTime, ...)` — dates stored as Excel serial numbers with a built-in date format
- `WriteBool(bool, ...)` — native boolean cells, plus `DataType.Boolean`
- Built-in date/time number formats: `NumberFormat.Date`, `NumberFormat.Time`, `NumberFormat.DateTime`
- High-level `WriteRow(...)` / `WriteRowValues(...)` with automatic type detection
  (string, number, `DateTime`/`DateOnly`/`TimeOnly`, bool); `null` leaves a cell empty
- `WriteRecords<T>(...)` to export an `IEnumerable<T>` as a table, with
  `[ExcelColumn]` (name/order/format) and `[ExcelIgnore]` attributes
- `CurrentRow` property exposing the next high-level row

### Changed
- Raised `MaxCols` to 16384 and `MaxSheets` to 1000
- Updated `SharpCompress` 0.47.3 → 0.49.1 (resolves GHSA-6c8g-7p36-r338)

### Fixed
- **Illegal XML control characters** (e.g. `0x01`) in cell text are now stripped
  instead of being written verbatim — previously such characters (common in raw
  log data) produced a corrupt `.xlsx` that Excel refused to open
- Styles builder no longer emits an empty `<numFmts>` block when only
  built-in formats (date/time) are used

## [2.1.0] - 2026-06-18

### Changed
- Upgraded target framework from .NET 8 to **.NET 10** (latest LTS)
- Updated CI publish workflow to use the .NET 10 SDK
- Updated test dependencies: `Microsoft.NET.Test.Sdk` 17.12.0, `xunit` 2.9.2, `xunit.runner.visualstudio` 2.8.2

## [1.0.0] - 2026-04-30

### Added
- Streaming `.xlsx` writer for .NET 8
- Multiple sheets support (up to 10)
- Auto sheet split for datasets exceeding 1,048,576 rows
- Cell styles: bold, italic, underline, font color, background color, borders
- Number formats: thousands separator, decimal places, percent
- Auto column width with configurable sample rows
- Freeze panes (rows and columns)
- Right-to-left (RTL) sheet direction
- AutoFilter support
- Merge cells
- Built-in formulas (SUM, AVERAGE, COUNT, MAX, MIN)
- Custom formula strings
- Two ZIP modes: StreamingZip (low RAM) and SharpCompressZip (faster)
- Write to file path or any Stream (Azure Blob, MemoryStream, etc.)

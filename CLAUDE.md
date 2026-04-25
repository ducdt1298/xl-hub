# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project

**XL Pilot** is a C# Excel Add-in (.NET Framework 4.7.2) built with Excel-DNA. It provides a Custom Task Pane (CTP) inside Excel with three tabs: Navigator (workbook/sheet management), Search (find/replace), and Notes (markdown notes per workbook).

## Build Commands

```powershell
# Full build — produces packed XLL files ready for Excel
dotnet build -c Release

# Compile-only — skips XLL packing (faster, for code validation)
dotnet build -c Release -p:RunExcelDnaBuild=false -p:RunExcelDnaPack=false
```

Output files after full build:
- `bin\Release\net472\publish\XlPilot-AddIn64-packed.xll` (Excel 64-bit)
- `bin\Release\net472\publish\XlPilot-AddIn-packed.xll` (Excel 32-bit)

**Excel must be fully closed before rebuilding** — the XLL file is locked by the running process.

There is no test project or linting configuration in this repo.

## Architecture

### Entry Point and Initialization

`AddIn.cs` implements `IExcelAddIn` (AutoOpen/AutoClose). On open it delegates to `AddInContext.cs`, a static service locator that creates:
- `ExcelInteropService` — wires Excel application events
- `PaneStateService` — reads/writes `%APPDATA%\XL Pilot\pane-state.ini`
- `WorkbookNotesStoreService` — persists workbook notes

`CTPManager.cs` (585 lines) manages one `CustomTaskPane` per Excel window, keyed by HWND. Each pane hosts a `TaskPaneHost` (WinForms `UserControl` with `ElementHost`) that embeds the root WPF control `MainNavigatorControl`.

### Data Flow

```
Excel COM events
  → ExcelInteropService
    → ExcelCatalogSnapshotService  (catalog of open workbooks/sheets)
    → ExcelSearchService           (async find/replace, 4096-cell chunks)
  → ViewModels (NavigatorViewModel, SearchViewModel, NotesViewModel)
    → WPF Controls (MainNavigatorControl + child panels)
```

### Key Patterns

- **MVVM**: `BaseViewModel` provides `INotifyPropertyChanged`; `RelayCommand` provides `ICommand`. ViewModels own all logic; code-behind is minimal.
- **Static service locator**: `AddInContext` holds singleton service references. No DI container.
- **Thread safety**: Excel COM calls from background threads are marshalled via `Dispatcher.Invoke`; shared collections are protected by `lock`.
- **Search**: `ExcelSearchService` scans in 4096-cell blocks with a cancellation token (request ID pattern) to avoid blocking Excel. Diacritical-insensitive search normalizes Unicode before comparing.
- **Workbook identity**: Workbooks are identified by a stable *key* (not file path) to handle workbooks open in multiple windows or across versions. `WorkbookNotesStoreService` migrates notes when the key changes.
- **Snapshot updates**: `ExcelCatalogSnapshotService` takes full snapshots of the workbook/sheet list rather than incremental updates, avoiding stale COM references.

### State Persistence

`PaneStateService` reads and writes a plain INI file at `%APPDATA%\XL Pilot\pane-state.ini`. It stores: pane visibility, dock position, width, active tab, workbook/sheet list order, and hidden-sheet visibility. Delete this file to reset all pane state.

## Project Files

| File | Purpose |
|------|---------|
| `XlPilot-AddIn.dna` | Excel-DNA manifest: embeds DLL, sets `ExplicitExports=true` |
| `NavigatorRibbon.xml` | Ribbon UI XML (embedded resource); defines toggle button and About |
| `NavigatorRibbon.cs` | Ribbon callbacks: `OnNavigatorToggle`, `OnAboutClicked` |
| `UI/Themes/OfficeTheme.xaml` | Shared WPF styles and brushes for Office-like appearance |

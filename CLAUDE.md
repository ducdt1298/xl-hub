# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Communication

- Respond in **Vietnamese** when reporting findings, explanations, or summaries to the user.
- Keep all code, identifiers, comments, and technical terms in **English**.

## Project

**XL Hub** is a C# Excel Add-in (.NET Framework 4.7.2) built with Excel-DNA. It provides a Custom Task Pane (CTP) inside Excel with four tabs: Navigator (workbook/sheet management), Search (find/replace), Notes (markdown notes per workbook), and Workspaces (save/restore workbook sets).

Current version: **1.10.0**

## Build Commands

```powershell
# Distribution build — produces XLL + DNA + DLL, no ExcelDna packing step
dotnet build -c Release -p:RunExcelDnaPack=false

# Compile-only — skips ExcelDna build entirely (fastest, for code validation)
dotnet build -c Release -p:RunExcelDnaBuild=false -p:RunExcelDnaPack=false
```

Output files after distribution build (`bin\Release\net472\`):
- `XlHub-AddIn.xll` + `XlHub-AddIn.dna` — Excel 32-bit loader + manifest
- `XlHub-AddIn64.xll` + `XlHub-AddIn64.dna` — Excel 64-bit loader + manifest
- `XlHub.dll` — main assembly

**Excel must be fully closed before rebuilding** — the XLL file is locked by the running process.

## Release / Zip

Clean, build, then package into `dist\XLHub.zip`:

```powershell
# 1. Clean
Remove-Item -Recurse -Force bin -ErrorAction SilentlyContinue
Get-ChildItem dist | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue

# 2. Build
dotnet build -c Release -p:RunExcelDnaPack=false

# 3. Package — creates XLHub\ subfolder inside the zip (no version in name)
$out = "bin\Release\net472"
$tmp = "$out\XLHub"
New-Item -ItemType Directory -Force $tmp | Out-Null
Copy-Item "$out\XlHub-AddIn.xll","$out\XlHub-AddIn.dna",`
          "$out\XlHub-AddIn64.xll","$out\XlHub-AddIn64.dna",`
          "$out\XlHub.dll" $tmp
Compress-Archive -Path $tmp -DestinationPath dist\XLHub.zip -Force
Remove-Item -Recurse -Force $tmp
```

The resulting `dist\XLHub.zip` extracts to a single `XLHub\` folder containing all five files.

There is no test project or linting configuration in this repo.

## Architecture

### Entry Point and Initialization

`AddIn.cs` implements `IExcelAddIn` (AutoOpen/AutoClose). On open it delegates to `AddInContext.cs`, a static service locator that creates and initializes services in this order:
1. `PaneStateService` — reads/writes `%APPDATA%\XL Hub\pane-state.ini`
2. `WorkbookNotesStoreService` — persists workbook notes
3. `WorkspaceStoreService` — persists workspaces to `%APPDATA%\XL Hub\workspaces.json`
4. `ExcelInteropService` — wires Excel application events (depends on PaneStateService + NotesStoreService); internally instantiates `WorkbookShortcutHookService`
5. `CTPManager.Initialize()` — creates the Custom Task Pane and root WPF control

`CTPManager.cs` manages, per Excel window (keyed by HWND), the main `CustomTaskPane` hosting a `TaskPaneHost` (WinForms `UserControl` with `ElementHost`) that embeds the root WPF control `MainNavigatorControl`, plus a separate right-docked minimap `CustomTaskPane` hosting `MinimapTaskPaneHost` (embeds `MinimapPanel`). The minimap pane's visibility mirrors the main pane and the `ShowMinimap` setting.

### Data Flow

```
Excel COM events
  → ExcelInteropService
    → ExcelCatalogSnapshotService  (catalog of open workbooks/sheets)
    → ExcelSearchService           (async find/replace, 4096-cell chunks)
  → ViewModels (NavigatorViewModel, SearchViewModel, NotesViewModel, WorkspacesViewModel)
    → WPF Controls (MainNavigatorControl + child panels)
```

### Key Patterns

- **MVVM**: `BaseViewModel` provides `INotifyPropertyChanged`; `RelayCommand` provides `ICommand`. ViewModels own all logic; code-behind is minimal.
- **Static service locator**: `AddInContext` holds singleton service references. No DI container.
- **Thread safety**: Excel COM calls from background threads are marshalled via `Dispatcher.Invoke`; shared collections are protected by `lock`.
- **Search**: `ExcelSearchService` scans in 4096-cell blocks with a cancellation token (request ID pattern) to avoid blocking Excel. Diacritical-insensitive search normalizes Unicode before comparing.
- **Workbook identity**: Workbooks are identified by a stable *key* (not file path) to handle workbooks open in multiple windows or across versions. `WorkbookNotesStoreService` migrates notes when the key changes.
- **Snapshot updates**: `ExcelCatalogSnapshotService` takes full snapshots of the workbook/sheet list rather than incremental updates, avoiding stale COM references. Snapshots are triggered by `CatalogInvalidation` flags (`WorkbookCatalog`, `SheetCatalog`, `ActiveContext`) that `ExcelInteropService` passes on each COM event.
- **Keyboard hook**: `WorkbookShortcutHookService` installs a WH_KEYBOARD (thread-local) hook on the Excel main thread to intercept shortcuts when Excel has focus. Shortcuts are suspended while dialogs are open via `SuspendWorkbookShortcuts()`.
- **Version detection**: `WorkbookVersionFamilyResolver` parses filenames for semantic (`v1.2`), year (`2024`), and date (`20240101`) version tokens to group workbooks into families for workspace suggestions.

### State Persistence

| File | Location | Contents |
|------|----------|----------|
| `pane-state.ini` | `%APPDATA%\XL Hub\` | Pane visibility, dock position, width, active tab, workbook/sheet list order, hidden-sheet visibility, monitor mode, shortcut config, workspace tab visibility, minimap visibility (`ShowMinimap`) and width (`MinimapWidth`). Writes are debounced 250 ms (timer reset on each mutation). |
| `workspaces.json` | `%APPDATA%\XL Hub\` | Saved workspace entries with workbook file paths and timestamps |

Delete `pane-state.ini` to reset all pane state.

## Directory Structure

```
xl-hub/
├── Services/               # Business logic and Excel interop
├── ViewModels/             # MVVM ViewModels
├── UI/
│   ├── Controls/           # WPF UserControls
│   ├── Themes/             # OfficeTheme.xaml
│   └── Converters/         # Value converters
├── Models/                 # Data models
└── Assets/Icons/           # Ribbon button icons
```

## Key Files

### Services

| File | Purpose |
|------|---------|
| `Services/ExcelInteropService.cs` | Excel COM event handling, workbook/sheet activation, sync groups |
| `Services/ExcelCatalogSnapshotService.cs` | Full snapshots of open workbooks/sheets |
| `Services/ExcelSearchService.cs` | Async find/replace in 4096-cell blocks with cancellation |
| `Services/PaneStateService.cs` | INI-based UI state persistence |
| `Services/WorkbookNotesStoreService.cs` | Per-workbook markdown notes storage with key migration |
| `Services/WorkbookNotesMarkdownService.cs` | Markdown parse/serialize for notes |
| `Services/WorkspaceStoreService.cs` | JSON persistence for workspaces |
| `Services/WorkbookVersionFamilyResolver.cs` | Filename version token detection (semantic/year/date) |
| `Services/GoToParser.cs` | Parses Go To input: row, row:col, A1, Sheet!A1 formats |
| `Services/WorkbookShortcutHookService.cs` | WH_KEYBOARD (thread-local) hook for shortcuts when Excel has focus |
| `Services/ExcelWorkbookIdentity.cs` | Stable workbook key generation |
| `Services/MonitorHelper.cs` | Multi-monitor detection and geometry |
| `Services/AppStorageService.cs` | AppData directory management |
| `Services/SheetMapBuilder.cs` | Pure-managed downsampler: projects cell/shape rectangles onto the minimap grid (`Models/SheetMap.cs`) |

### ViewModels

| File | Purpose |
|------|---------|
| `ViewModels/NavigatorViewModel.cs` | Workbook/sheet list, drag-drop, renaming, sync groups, monitor grouping |
| `ViewModels/SearchViewModel.cs` | Search/replace state and result management |
| `ViewModels/NotesViewModel.cs` | Per-workbook notes with auto-save debounce |
| `ViewModels/WorkspacesViewModel.cs` | Workspace CRUD, version suggestion logic, open review flow |
| `ViewModels/NavigatorSettingsViewModel.cs` | Snapshot and result models for the settings dialog |
| `ViewModels/BaseViewModel.cs` | `INotifyPropertyChanged` base class |
| `ViewModels/RelayCommand.cs` | `ICommand` implementation |
| `ViewModels/RangeObservableCollection.cs` | Bulk-add observable collection |
| `ViewModels/MinimapViewModel.cs` | Minimap sampling/refresh, viewport poll, request-id, click-to-jump |

### UI Controls

| File | Purpose |
|------|---------|
| `UI/Controls/MainNavigatorControl.xaml` | Root control; hosts Navigator/Search/Notes/Workspaces tabs |
| `UI/Controls/WorkbookListPanel.xaml` | Workbook list with drag-drop and sync group badges |
| `UI/Controls/SheetListPanel.xaml` | Sheet list with drag-drop, inline rename, context menu |
| `UI/Controls/SearchPanel.xaml` | Search/replace UI with result table |
| `UI/Controls/NotesPanel.xaml` | Markdown notes editor with filter |
| `UI/Controls/WorkspacesPanel.xaml` | Workspace list and editor |
| `UI/Controls/WorkspacesTabPanel.xaml` | Tab container for workspace operations |
| `UI/Controls/SearchHighlightTextBlock.cs` | Custom TextBlock for search result highlighting |
| `UI/Controls/MinimapPanel.xaml` | Right-side minimap panel; hosts the custom `MinimapCanvas` |
| `UI/Controls/MinimapCanvas.cs` | Custom `FrameworkElement` (`OnRender`) drawing data/shape blocks + viewport, click→cell |

### Dialogs

| File | Purpose |
|------|---------|
| `UI/NavigatorSettingsWindow.xaml` | Settings: monitor mode, shortcuts, layout, tab visibility |
| `UI/GoToWindow.xaml` | Go To cell dialog (row, A1, Sheet!A1) |
| `UI/SaveWorkspaceDialog.xaml` | Save current workbooks as workspace |
| `UI/WorkspacesManagerDialog.xaml` | Workspace list manager |
| `UI/WorkspaceOpenReviewDialog.xaml` | Review suggested version updates before opening workspace |
| `UI/AboutWindow.xaml` | Version and author information dialog |

### Config / Manifest

| File | Purpose |
|------|---------|
| `XlHub-AddIn.dna` | Excel-DNA manifest: embeds DLL, sets `ExplicitExports=true` |
| `NavigatorRibbon.xml` | Ribbon UI XML; defines Hub Panel toggle, Go To, Fit Shape Text, Workspaces, Settings, About buttons |
| `NavigatorRibbon.cs` | Ribbon callbacks: toggle pane, open Go To dialog, open settings, show About |
| `UI/Themes/OfficeTheme.xaml` | Shared WPF styles and brushes for Office-like appearance |

## Features Overview

### Navigator Tab
- Workbook list: switch, close, drag-drop reorder
- Sheet list: switch, drag-drop reorder, inline rename (double-click), context menu (Rename/Delete/Duplicate)
- Hidden sheet toggle
- Sync groups: pair workbooks for cascading sheet selection
- Monitor grouping: show workbooks per monitor (`All` / `CurrentOnly` / `GroupByMonitor`)

### Search Tab
- Sheet-scoped or workbook-scoped search
- Diacritical-insensitive matching (Vietnamese diacritics)
- Case-sensitive toggle
- Replace single / Replace All
- Result table with sheet, line, value columns; click/Enter/↑/↓ to navigate

### Notes Tab
- Per-workbook markdown notes stored in AppData
- Filter notes by text
- Auto-save with 200 ms debounce
- Workbook key migration on file rename/version change

### Workspaces Tab
- Save current set of open workbooks as a named workspace
- Open workspace: re-opens all saved file paths
- Version suggestion: `WorkbookVersionFamilyResolver` detects newer file versions by filename pattern and offers to substitute them in `WorkspaceOpenReviewDialog`
- Delete workspaces; manage via `WorkspacesManagerDialog`

### Fit Shape Text
- Ribbon button or configurable keyboard shortcut (default `Ctrl+Alt+F`)
- Scans the active sheet for shapes whose text overflows their bounding box
- Expands each shape's height until all text is visible
- Summarises how many shapes were resized (with undo support)

### Mini Map
- VS Code-style minimap hosted in its **own Custom Task Pane** docked on the right edge of the Excel window — completely separate from the main XL Hub pane. Reflects the **active sheet** of that window
- A second CTP (`MinimapTaskPaneHost`, title "XL Hub Map") managed by `CTPManager` alongside the main pane; its visibility follows the main pane's show/hide and the `ShowMinimap` setting
- Renders the **real cell fill/text colours** (and shape fill colours) of the sheet as a tiny picture (VS Code-style), not an abstract heatmap. `SheetMapBuilder` lays out a bounded grid; `ExcelInteropService` reads actual `Interior.Color`/`Font.Color` for data cells (capped at `MinimapMaxColorReads`, cells beyond use a neutral mark) and shape `Fill.ForeColor`; `MinimapCanvas` paints a `WriteableBitmap` (nearest-neighbour, crisp)
- **Text overflow**: left-aligned text that visually spills into empty cells to the right is shown at its full visible width (estimated from text length vs `ColumnWidth`, stopping at the next occupied cell), not just the owning cell
- **Images** (`msoPicture`/`msoLinkedPicture`) are drawn as a distinct violet block marking their location and area, separate from other shapes
- **True vertical proportion**: a short sheet only occupies the top of the pane (does not stretch to fill); each grid row ≈ a fixed band height
- **Y-only navigation**: **click** a row to scroll there (keeps the current column, selects); **press-and-drag** vertically to scrub-scroll continuously (throttled ~55 ms). Horizontal position is never changed. A green viewport band tracks the visible rows in real time (~300 ms poll while shown + active)
- Toggle via Settings (`Show minimap`); the pane width is drag-resizable (Excel CTP edge) and persisted (`MinimapWidth`)
- Sampling runs on the Excel macro thread (`RequestActiveSheetMap`/`RequestActiveViewport`/`ScrollToSheetCell`) with request-id cancellation and COM release; refresh debounced on sheet/window change and on cell edits (`ActiveSheetDataChanged`)

### Go To
- Ribbon button or configurable keyboard shortcut (default `Ctrl+Shift+G`)
- Input formats: row number, `row:col`, `A1`, `Sheet!A1`, `Sheet!row:col`
- Navigates the active Excel window to the target cell

### Keyboard Shortcuts (configurable in Settings)

Captured via `WorkbookShortcutHookService` (WH_KEYBOARD, thread-local) when Excel has focus. Defaults:

| Shortcut | Action |
|----------|--------|
| `Ctrl+Shift+G` | Go To dialog |
| `Alt+F` | Search tab |
| `Alt+H` | Toggle Hub panel |
| `Alt+N` | Navigator tab |
| `Alt+1` | Previous workbook |
| `Alt+2` | Next workbook |
| `` Alt+` `` | Linked (sync partner) workbook |
| `Ctrl+Alt+F` | Fit shape text |

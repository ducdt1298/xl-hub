# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Communication

- Respond in **Vietnamese** when reporting findings, explanations, or summaries to the user.
- Keep all code, identifiers, comments, and technical terms in **English**.

## Project

**XL Hub** is a C# Excel Add-in (.NET Framework 4.7.2) built with Excel-DNA. It provides a Custom Task Pane (CTP) inside Excel with four tabs: Navigator (workbook/sheet management), Search (find/replace), Bookmarks (visual thumbnail bookmarks of cell ranges), and Workspaces (save/restore workbook sets). A separate right-docked CTP shows a VS Code-style minimap of the active sheet.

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
2. `VisualBookmarkStoreService` — persists visual bookmarks + thumbnails to `%APPDATA%\XL Hub\bookmarks.json` and `bookmarks\thumbnails\`
3. `WorkspaceStoreService` — persists workspaces to `%APPDATA%\XL Hub\workspaces.json`
4. `ExcelInteropService` — wires Excel application events (depends on PaneStateService); internally instantiates `WorkbookShortcutHookService`
5. `VisualBookmarkCaptureService` — coordinates bookmark capture/eviction (depends on ExcelInteropService + VisualBookmarkStoreService)
6. `CTPManager.Initialize()` — creates the Custom Task Pane and root WPF control

`CTPManager.cs` manages, per Excel window (keyed by HWND), the main `CustomTaskPane` hosting a `TaskPaneHost` (WinForms `UserControl` with `ElementHost`) that embeds the root WPF control `MainNavigatorControl`, plus a separate right-docked minimap `CustomTaskPane` hosting `MinimapTaskPaneHost` (embeds `MinimapPanel`). The minimap pane's visibility mirrors the main pane and the `ShowMinimap` setting.

### Data Flow

```
Excel COM events
  → ExcelInteropService
    → ExcelCatalogSnapshotService  (catalog of open workbooks/sheets)
    → ExcelSearchService           (async find/replace, 4096-cell chunks)
  → ViewModels (NavigatorViewModel, SearchViewModel, VisualBookmarksViewModel, WorkspacesViewModel, MinimapViewModel)
    → WPF Controls (MainNavigatorControl + child panels; MinimapPanel in the right-docked pane)
```

### Key Patterns

- **MVVM**: `BaseViewModel` provides `INotifyPropertyChanged`; `RelayCommand` provides `ICommand`. ViewModels own all logic; code-behind is minimal.
- **Static service locator**: `AddInContext` holds singleton service references. No DI container.
- **Thread safety**: Excel COM calls from background threads are marshalled via `Dispatcher.Invoke`; shared collections are protected by `lock`.
- **Search**: `ExcelSearchService` scans in 4096-cell blocks with a cancellation token (request ID pattern) to avoid blocking Excel. Diacritical-insensitive search normalizes Unicode before comparing.
- **Workbook identity**: Workbooks are identified by a stable *key* (not file path) to handle workbooks open in multiple windows or across versions (`ExcelWorkbookIdentity`). Bookmarks store the workbook key + name + full path and resolve to the newest open member of a version family when navigating.
- **Snapshot updates**: `ExcelCatalogSnapshotService` takes full snapshots of the workbook/sheet list rather than incremental updates, avoiding stale COM references. Snapshots are triggered by `CatalogInvalidation` flags (`WorkbookCatalog`, `SheetCatalog`, `ActiveContext`) that `ExcelInteropService` passes on each COM event.
- **Keyboard hook**: `WorkbookShortcutHookService` installs a WH_KEYBOARD (thread-local) hook on the Excel main thread to intercept shortcuts when Excel has focus. Shortcuts are suspended while dialogs are open via `SuspendWorkbookShortcuts()`.
- **Version detection**: `WorkbookVersionFamilyResolver` parses filenames for semantic (`v1.2`), year (`2024`), and date (`20240101`) version tokens to group workbooks into families for workspace suggestions.

### State Persistence

| File | Location | Contents |
|------|----------|----------|
| `pane-state.ini` | `%APPDATA%\XL Hub\` | Pane visibility, dock position, width, active tab, workbook/sheet list order, hidden-sheet visibility, monitor mode, panel position/per-monitor visibility, sync groups + close policy, shortcut config (incl. `VisualBookmarkShortcutKey`), tab visibility (`ShowBookmarksTab`/`ShowWorkspacesTab`), bookmark options (`BookmarkThumbnailSize`, `BookmarkTrackCellPosition`, `BookmarksShowCurrentWorkbookOnly`), performance monitor (`ShowPerformanceMonitor`, `PerformanceMonitorIntervalSeconds`), minimap visibility (`ShowMinimap`) and width (`MinimapWidth`), QA reference visibility (`ShowCopyQaReference`). Writes are debounced 250 ms (timer reset on each mutation). |
| `bookmarks.json` | `%APPDATA%\XL Hub\` | Visual bookmark entries (id, title, workbook key/name/path, sheet, cell address, thumbnail filename, optional named-range name). Capped at 50 (oldest evicted). Atomic write via `.tmp`. |
| `bookmarks\thumbnails\` | `%APPDATA%\XL Hub\` | PNG thumbnails (`<id>.png`, ≤ 240×160) for each bookmark; deleted with the bookmark. |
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
| `Services/VisualBookmarkStoreService.cs` | JSON persistence for visual bookmarks + thumbnail files; 50-entry cap with eviction events |
| `Services/VisualBookmarkCaptureService.cs` | Coordinates capture-from-selection requests and named-range cleanup on eviction |
| `Services/WorkspaceStoreService.cs` | JSON persistence for workspaces |
| `Services/WorkbookVersionFamilyResolver.cs` | Filename version token detection (semantic/year/date) |
| `Services/GoToParser.cs` | Parses Go To input: row, row:col, A1, Sheet!A1 formats |
| `Services/WorkbookShortcutHookService.cs` | WH_KEYBOARD (thread-local) hook for shortcuts when Excel has focus |
| `Services/ExcelWorkbookIdentity.cs` | Stable workbook key generation |
| `Services/MonitorHelper.cs` | Multi-monitor detection and geometry |
| `Services/AppStorageService.cs` | AppData directory management |
| `Services/SheetMapBuilder.cs` | Pure-managed downsampler: projects cell/shape rectangles onto the minimap grid (`Models/SheetMap.cs`) |
| `Models/VisualBookmarkEntry.cs` | Persisted bookmark record (DataContract JSON) |
| `Models/VisualBookmarkItem.cs` | UI-bound bookmark item (thumbnail path, display props) |

### ViewModels

| File | Purpose |
|------|---------|
| `ViewModels/NavigatorViewModel.cs` | Workbook/sheet list, drag-drop, renaming, sync groups, monitor grouping |
| `ViewModels/SearchViewModel.cs` | Search/replace state and result management |
| `ViewModels/VisualBookmarksViewModel.cs` | Bookmark list, capture/go-to/rename/delete, drag-drop reorder, current-workbook filter, version-family resolution |
| `ViewModels/WorkspacesViewModel.cs` | Workspace CRUD, version suggestion logic, open review flow |
| `ViewModels/NavigatorSettingsViewModel.cs` | Snapshot and result models for the settings dialog |
| `ViewModels/BaseViewModel.cs` | `INotifyPropertyChanged` base class |
| `ViewModels/RelayCommand.cs` | `ICommand` implementation |
| `ViewModels/RangeObservableCollection.cs` | Bulk-add observable collection |
| `ViewModels/MinimapViewModel.cs` | Minimap sampling/refresh, viewport poll, request-id, click-to-jump |

### UI Controls

| File | Purpose |
|------|---------|
| `UI/Controls/MainNavigatorControl.xaml` | Root control; hosts Navigator/Search/Bookmarks/Workspaces tabs + performance monitor bar |
| `UI/Controls/WorkbookListPanel.xaml` | Workbook list with drag-drop and sync group badges |
| `UI/Controls/SheetListPanel.xaml` | Sheet list with drag-drop, inline rename, context menu |
| `UI/Controls/SearchPanel.xaml` | Search/replace UI with result table |
| `UI/Controls/VisualBookmarksPanel.xaml` | Bookmark gallery with thumbnails, drag-drop reorder, current-workbook filter |
| `UI/Converters/ThumbnailPathToImageConverter.cs` | Loads bookmark thumbnail PNG into a frozen `BitmapImage` |
| `UI/Controls/WorkspacesPanel.xaml` | Workspace list and editor |
| `UI/Controls/WorkspacesTabPanel.xaml` | Tab container for workspace operations |
| `UI/Controls/SearchHighlightTextBlock.cs` | Custom TextBlock for search result highlighting |
| `UI/Controls/MinimapPanel.xaml` | Right-side minimap panel; hosts the custom `MinimapCanvas` |
| `UI/Controls/MinimapCanvas.cs` | Custom `FrameworkElement` (`OnRender`) drawing data/shape blocks + viewport, click→cell |

### Dialogs

| File | Purpose |
|------|---------|
| `UI/NavigatorSettingsWindow.xaml` | Settings sections: Tabs, Navigator (monitor mode + sync policy), Bookmarks (thumbnail size + track cell position), Panel (position + per-monitor visibility), Performance (perf monitor + minimap + interval), Keyboard (shortcuts), Tools (QA reference) |
| `UI/GoToWindow.xaml` | Go To cell dialog (row, A1, Sheet!A1) |
| `UI/SaveWorkspaceDialog.xaml` | Save current workbooks as workspace |
| `UI/WorkspacesManagerDialog.xaml` | Workspace list manager |
| `UI/WorkspaceOpenReviewDialog.xaml` | Review suggested version updates before opening workspace |
| `UI/AboutWindow.xaml` | Version and author information dialog |

### Config / Manifest

| File | Purpose |
|------|---------|
| `XlHub-AddIn.dna` | Excel-DNA manifest: embeds DLL, sets `ExplicitExports=true` |
| `NavigatorRibbon.xml` | Ribbon UI XML; defines Hub Panel toggle, Go To, Fit Shape Text, Pin Bookmark, Workspaces, Settings, About buttons + the "Copy QA reference" cell context-menu item |
| `NavigatorRibbon.cs` | Ribbon callbacks: toggle pane, Go To dialog, Fit Shape Text, pin bookmark, workspaces, settings, About, copy QA reference |
| `UI/Themes/OfficeTheme.xaml` | Shared WPF styles and brushes for Office-like appearance |

## Features Overview

### Navigator Tab
- Workbook list: switch, close (honours sync close policy), drag-drop reorder; context menu Copy file name / Copy file path / Reveal in File Explorer; save current workbooks as a workspace
- Sheet list: switch, drag-drop reorder, inline rename (double-click, validated), context menu (Rename/Delete/Duplicate)
- Hidden sheet toggle
- Sync groups: pair two workbooks (coloured link badges); linked-workbook shortcut; close policy = break pair or close partner too
- Monitor grouping: show workbooks per monitor (`All` / `GroupByMonitor` / `CurrentMonitorOnly`)

### Search Tab
- Sheet-scoped or workbook-scoped search
- Diacritical-insensitive matching (Vietnamese diacritics)
- Case-sensitive toggle
- Replace single / Replace All
- Result table with sheet, line, value columns; click/Enter/↑/↓ to navigate

### Bookmarks Tab (Visual Bookmarks)
- Capture a thumbnail (PNG, ≤ 240×160) of the selected range as a "visual bookmark"; capture a single cell snapshots the window's visible range for context, large ranges are clamped (≤ 60 rows × 30 cols)
- Triggered from the **Pin Bookmark** ribbon button, the panel's capture button, or the shortcut (default `Ctrl+Shift+B`)
- Each bookmark stores workbook key/name/path, sheet, cell address, optional title, and (if *Track cell position* is on) a hidden named range `XLHub_BM_<guid>` so the location follows row/column inserts/deletes
- Thumbnail size configurable (None/Small/Medium/Large); double-click / Enter to jump (resolves via named range, falls back to A1; reopens a closed workbook or its newest version-family file on disk)
- Rename, delete (also removes thumbnail + named range), drag-drop reorder, "current workbook only" filter
- Global store (`bookmarks.json`), capped at 50 (oldest evicted, thumbnail + named range cleaned up)

### Workspaces Tab
- Save current set of open workbooks as a named workspace
- Open workspace: re-opens all saved file paths
- Version suggestion: `WorkbookVersionFamilyResolver` detects newer file versions by filename pattern and offers to substitute them in `WorkspaceOpenReviewDialog`
- Delete workspaces; manage via `WorkspacesManagerDialog`

### Fit Shape Text
- Ribbon button or configurable keyboard shortcut (default `Ctrl+Alt+F`); confirmation prompt before running
- Scans the active sheet (recursing into groups) for shapes whose text overflows their bounding box
- Expands width first (without exceeding the visible window's right edge), falling back to expanding height; supports undo
- Summarises how many shapes were scanned / widened / height-expanded / skipped / failed

### Mini Map
- VS Code-style minimap hosted in its **own Custom Task Pane** docked on the right edge of the Excel window — completely separate from the main XL Hub pane. Reflects the **active sheet** of that window
- A second CTP (`MinimapTaskPaneHost`, title "XL Hub Map") managed by `CTPManager` alongside the main pane; its visibility follows the main pane's show/hide and the `ShowMinimap` setting
- Renders the **real cell fill/text colours** (and shape fill colours) of the sheet as a tiny picture (VS Code-style), not an abstract heatmap. `SheetMapBuilder` lays out a bounded grid; `ExcelInteropService` reads actual `Interior.Color`/`Font.Color` for data cells (capped at `MinimapMaxColorReads`, cells beyond use a neutral mark) and shape `Fill.ForeColor`; `MinimapCanvas` paints a `WriteableBitmap` (nearest-neighbour, crisp)
- **Text overflow**: left-aligned text that visually spills into empty cells to the right is shown at its full visible width (estimated from text length vs `ColumnWidth`, stopping at the next occupied cell), not just the owning cell
- **Images** (`msoPicture`/`msoLinkedPicture`) are drawn as a distinct violet block marking their location and area, separate from other shapes
- **True vertical proportion**: a short sheet only occupies the top of the pane (does not stretch to fill); each grid row ≈ a fixed band height
- **Y-only navigation**: **click** a row to scroll there (keeps the current column, selects); **press-and-drag** vertically to scrub-scroll continuously (throttled ~55 ms). Horizontal position is never changed. A green viewport band tracks the visible rows in real time (~300 ms poll while shown + active)
- Toggle via Settings (`Show minimap`); the pane width is drag-resizable (Excel CTP edge) and persisted (`MinimapWidth`)
- Sampling runs on the Excel macro thread (`RequestActiveSheetMapProgressive`/`RequestActiveViewport`/`ScrollToSheetRow`) with request-id cancellation and COM release; refresh debounced on sheet/window change and on cell edits (`ActiveSheetDataChanged`)
- **Progressive (non-blocking) sampling** (mirrors `ExcelSearchService`): a `MinimapSamplingSession` reads colours in bounded slices (`MinimapMaxColorReadsPerSlice`) re-queued via `QueueAsMacro`, publishing partial cloned `SheetMap` snapshots so the picture fills in top-down without freezing Excel; a newer request cancels the in-flight session. Column widths are cached once per grid column (not per cell) to cut COM calls.

### Go To
- Ribbon button or configurable keyboard shortcut (default `Ctrl+G`)
- Input formats: row number, `row:col`, `A1`, `Sheet!A1`, `Sheet!row:col`
- Navigates the active Excel window to the target cell

### Copy QA Reference
- Static cell context-menu item (`insertBeforeMso="Cut"`, no `getVisible` — dynamic visibility is unreliable for context-menu controls on older Office, e.g. 2016); toggle via Settings (`ShowCopyQaReference`, default on). The toggle is applied in `NavigatorRibbon.GetCustomUI` (the `<contextMenus>` block is stripped when off), so it takes effect on the next Excel start.
- Copies a Vietnamese location reference of the current selection to the clipboard: `Ở sheet [SheetName], line X` (or `line X~Y` for multiple rows)

### Performance Monitor
- Bar at the bottom of the pane showing `Excel RAM <size> | CPU <percent>%` for the Excel process (colour reflects load)
- Toggle and update interval (1/2/5/10/30/60 s, default 5 s) configurable in Settings

### Keyboard Shortcuts (configurable in Settings)

Captured via `WorkbookShortcutHookService` (WH_KEYBOARD, thread-local) when Excel has focus. Defaults:

| Shortcut | Action |
|----------|--------|
| `Ctrl+G` | Go To dialog |
| `Ctrl+Shift+B` | Pin visual bookmark (capture selection) |
| `Alt+F` | Search tab |
| `Alt+H` | Toggle Hub panel |
| `Alt+N` | Navigator tab |
| `Alt+1` | Previous workbook |
| `Alt+2` | Next workbook |
| `` Alt+` `` | Linked (sync partner) workbook |
| `Ctrl+Alt+F` | Fit shape text |

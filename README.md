# XL Hub

[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![Platform: Windows](https://img.shields.io/badge/platform-Windows-0078D6)
![Excel 32/64-bit](https://img.shields.io/badge/Excel-32%2F64--bit-217346)
![.NET Framework 4.7.2](https://img.shields.io/badge/.NET%20Framework-4.7.2-512BD4)

XL Hub is a Microsoft Excel add-in for people who work with many workbooks at once. It adds a side panel, the **Hub Panel**, where you can switch workbooks and sheets, search and replace across a workbook, pin visual bookmarks, and save sets of workbooks as workspaces you can reopen later.

It is written in C# with [Excel-DNA](https://excel-dna.net/) and WPF, runs entirely on your computer, and needs no installer or administrator rights.

![The XL Hub ribbon tab and the Hub Panel docked beside a workbook](docs/images/hero.png)

## Features

### Hub Panel

A task pane docked beside each Excel window, with four tabs. It remembers its dock side, width and active tab, and can be shown or hidden separately on each monitor. A small bar at the bottom shows Excel's RAM and CPU usage (optional).

**Navigator**

- List the open workbooks: click to switch, `×` to close, drag to reorder.
- Copy a workbook's file name or path, or reveal it in File Explorer, from the right-click menu.
- List the sheets of the active workbook: click to switch, drag to reorder, double-click to rename (checked against Excel's sheet-name rules), right-click to delete or duplicate.
- Show or hide hidden sheets.
- **Sync pairs**: link two workbooks (shown with a coloured badge) and jump between them with a shortcut. Closing one can either break the pair or close the other workbook too.
- **Multi-monitor view**: show all workbooks, group them by monitor, or show only those on the current monitor.

**Search**

- Search as you type, in the active sheet or the whole workbook.
- Accent-insensitive matching, tuned for Vietnamese diacritics; optional match case.
- Results table (sheet, row, value) with the matches highlighted. Click a result, or use `Enter`, `↑` and `↓`, to jump to the cell.
- Replace the selected match, or replace all.
- Scans in blocks and can be cancelled, so Excel stays responsive on large sheets.

![Searching a whole workbook and jumping to a result](docs/images/search.png)

**Bookmarks**

- Pin the current selection as a *visual bookmark*: a thumbnail image of the range plus its location.
- Double-click or press `Enter` to jump back. If the workbook is closed, XL Hub offers to reopen it, or the newest version of it found on disk.
- Optional *Track cell position*: stores a hidden named range so the bookmark follows inserted or deleted rows and columns. This marks the workbook as modified.
- Rename, delete, drag to reorder, or show only the current workbook's bookmarks. Up to 50 bookmarks are kept; the oldest is removed when the limit is reached.

**Workspaces**

- Save the open workbooks as a named workspace and reopen them all later in one step.
- Detects newer versions of a file from its name (`v1.2`, `2024`, `20240101`, …) and lets you review the suggested replacements before opening.
- Rename, edit and delete workspaces in the tab or in a separate manager dialog.

<p>
  <img src="docs/images/bookmarks.png" alt="Bookmarks tab with thumbnails of pinned ranges" width="290">
  &nbsp;
  <img src="docs/images/workspaces.png" alt="Workspaces tab with a workspace selected for editing" width="290">
</p>

### Ribbon tools

The add-in adds an **XL Hub** tab to the Excel ribbon.

| Button | What it does |
|--------|--------------|
| **Hub Panel** | Show or hide the Hub Panel. |
| **Go To** | Jump to a row (`120`), a row and column (`120:5`), a cell (`C120`), or a cell on another sheet (`Sheet2!C120`, `'My Sheet'!120:5`). |
| **Fit Shape Text** | Resize shapes on the active sheet whose text does not fit. Widens them first, within the visible window, then makes them taller if needed. Can be undone. |
| **Highlight Version** | Highlight in yellow every row of the active sheet that contains the text you enter, such as a version marker like `v1.2`. Can be undone with `Ctrl+Z`. |
| **Pin Bookmark** | Save the current selection as a visual bookmark. |
| **Workspaces** | Open the workspace manager. |
| **Settings** | Choose which tabs to show and configure the panel, monitors, bookmarks, performance bar, keyboard shortcuts and tools. |
| **About** | Show version information. |

![Highlight Version marking every row that contains v1.2](docs/images/highlight-version.png)

The cell right-click menu also gets **Copy QA reference**, which copies the location of the selection as a Vietnamese phrase for review comments, for example `Ở sheet [Sheet1], line 12` or `line 12~15` ("line" means row). You can turn it off in **Settings → Tools**; the change applies the next time Excel starts.

### Keyboard shortcuts

Shortcuts work while Excel has focus and are paused while an XL Hub dialog is open. You can change all of them in **Settings → Keyboard**.

| Shortcut | Action |
|----------|--------|
| `Ctrl+G` | Go To |
| `Ctrl+Shift+B` | Pin a visual bookmark |
| `Ctrl+Alt+F` | Fit shape text |
| `Alt+H` | Show or hide the Hub Panel |
| `Alt+N` | Open the Navigator tab |
| `Alt+F` | Open the Search tab |
| `Alt+1` | Previous workbook |
| `Alt+2` | Next workbook |
| `` Alt+` `` | Paired (sync) workbook |

Some defaults replace Excel's own shortcuts, such as `Ctrl+G` (Excel's Go To) and `Alt+F` (the File menu). Reassign them in Settings if you prefer Excel's behaviour.

## Requirements

- Windows 10 or 11
- Microsoft Excel 2016 or later, including Microsoft 365 (32-bit or 64-bit)
- .NET Framework 4.7.2 or later (included in current versions of Windows 10 and 11)

## Installation

1. Download `XLHub.zip` from the [Releases](https://github.com/ducdt1298/xl-hub/releases) page, or [build it from source](#building-from-source).
2. Right-click the zip, choose **Properties**, tick **Unblock**, and click **OK**. Windows blocks add-ins downloaded from the internet otherwise.
3. Extract it to a folder on a local drive. Keep all five files together in the `XLHub` folder.
4. Check whether your Excel is 32-bit or 64-bit: **File → Account → About Excel**.
5. In Excel, go to **File → Options → Add-ins**, set **Manage** to **Excel Add-ins**, and click **Go…**.
6. Click **Browse…**, select the file that matches your Excel, and click **OK**:
   - 64-bit Excel: `XlHub-AddIn64.xll`
   - 32-bit Excel: `XlHub-AddIn.xll`
7. Open the **XL Hub** tab on the ribbon and click **Hub Panel**.

Excel now loads XL Hub every time it starts.

### Uninstalling

1. In Excel, go to **File → Options → Add-ins → Manage: Excel Add-ins → Go…**.
2. Untick **XL Hub** and click **OK**.
3. Close Excel and delete the `XLHub` folder.
4. To remove your settings and bookmarks as well, delete `%APPDATA%\XL Hub`.

## Data and privacy

XL Hub does not connect to the internet. Everything it stores is kept on your computer in `%APPDATA%\XL Hub\`:

| File | Contents |
|------|----------|
| `pane-state.ini` | Panel layout, settings and keyboard shortcuts |
| `bookmarks.json` and `bookmarks\thumbnails\` | Visual bookmarks and their thumbnail images |
| `workspaces.json` | Saved workspaces |

Delete `pane-state.ini` to reset all settings to their defaults.

## Building from source

You need Windows and the [.NET SDK](https://dotnet.microsoft.com/download) 6.0 or later. NuGet restores Excel-DNA automatically.

```powershell
git clone https://github.com/ducdt1298/xl-hub.git
cd xl-hub
dotnet build -c Release -p:RunExcelDnaPack=false
```

The add-in files are written to `bin\Release\net472\`:

| File | Purpose |
|------|---------|
| `XlHub-AddIn.xll`, `XlHub-AddIn.dna` | Loader and manifest for 32-bit Excel |
| `XlHub-AddIn64.xll`, `XlHub-AddIn64.dna` | Loader and manifest for 64-bit Excel |
| `XlHub.dll` | The add-in itself |

To make a release package, copy these five files into a folder named `XLHub` and zip it.

To check that the code compiles without producing the `.xll` files (faster):

```powershell
dotnet build -c Release -p:RunExcelDnaBuild=false -p:RunExcelDnaPack=false
```

Close Excel completely before rebuilding: a running Excel locks the `.xll` files.

### Project layout

```
xl-hub/
├── AddIn.cs, AddInContext.cs   # Add-in entry point and service setup
├── CTPManager.cs               # One task pane per Excel window
├── NavigatorRibbon.cs/.xml     # Ribbon tab and cell context menu
├── Services/                   # Excel interop, search, persistence, keyboard hook
├── ViewModels/                 # MVVM view models
├── Models/                     # Data models
├── UI/                         # WPF controls, dialogs, theme, converters
├── Assets/Icons/               # Ribbon icons
└── docs/images/                # Screenshots used in this README
```

[CLAUDE.md](CLAUDE.md) has a more detailed architecture overview.

## Troubleshooting

**The XL Hub tab does not appear on the ribbon**

- Check that XL Hub is ticked in **File → Options → Add-ins → Excel Add-ins**.
- Make sure you selected the `.xll` that matches your Excel (32-bit or 64-bit).
- Make sure the zip was unblocked before extracting (see [Installation](#installation)).
- Make sure .NET Framework 4.7.2 or later is installed, then restart Excel.
- Load the add-in from a local drive rather than a network share.

**The Hub Panel opens in the wrong place or state**

Click **Hub Panel** on the ribbon again. If that does not help, close Excel and delete `%APPDATA%\XL Hub\pane-state.ini`.

**The build fails because an `.xll` file is in use**

Close every Excel window, check Task Manager for a remaining `EXCEL.EXE` process, and build again.

## Contributing

Bug reports and pull requests are welcome. The project has no automated tests, so please describe how you tested a change in Excel, and with which bitness (32-bit or 64-bit).

## License

XL Hub is released under the [MIT License](LICENSE). It uses Excel-DNA and other third-party components under their own licenses; see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

Microsoft and Excel are trademarks of the Microsoft group of companies. XL Hub is not affiliated with or endorsed by Microsoft.

<div align="center">

# XL Hub

**A side panel for Excel that keeps every open workbook, sheet and bookmark one click away.**

[![Latest release](https://img.shields.io/github/v/release/ducdt1298/xl-hub?label=release)](https://github.com/ducdt1298/xl-hub/releases/latest)
![Platform](https://img.shields.io/badge/platform-Windows-0078D6)
![Excel](https://img.shields.io/badge/Excel-2016%2B%20%C2%B7%2032%2F64--bit-217346)
![.NET Framework](https://img.shields.io/badge/.NET%20Framework-4.7.2-512BD4)
![Excel-DNA](https://img.shields.io/badge/Excel--DNA-1.9-8A2BE2)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

[Install](#install) · [Features](#features) · [Keyboard shortcuts](#keyboard-shortcuts) · [Build from source](#build-from-source) · [Documentation](#documentation)

<br>

<img src="docs/images/hero.png" alt="The XL Hub ribbon tab and the Hub Panel docked beside a workbook" width="100%">

</div>

## Why XL Hub

XL Hub is an Excel add-in for people who keep many workbooks open at once. It docks a panel, the
**Hub Panel**, beside each Excel window, with four tabs: Navigator, Search, Bookmarks and
Workspaces. It runs inside Excel, keeps everything on your computer, and installs without an
installer or administrator rights.

| | Excel on its own | XL Hub |
|---|---|---|
| **Switching workbooks** | View → Switch Windows, or the taskbar | One list of open workbooks beside every window, in the order you set; `Alt+1` / `Alt+2` step through it |
| **Sheets** | Tabs along the bottom that scroll out of sight | A vertical list to click, drag, rename, duplicate or delete, with hidden sheets on request |
| **Finding text** | The Find dialog, accents must match exactly | Results as you type, in a table, with accent-insensitive matching tuned for Vietnamese |
| **Getting back to a spot** | Named ranges or hyperlinks you add by hand | Visual bookmarks: a thumbnail of the range, one double-click away, even after the workbook is closed |
| **Reopening a set of files** | One file at a time from Recent | Workspaces reopen the whole set, and suggest newer versions of each file from its name |
| **Two files side by side** | Alt+Tab and look for the right window | Sync pairs: link two workbooks and jump between them with ``Alt+` `` |

| Runs on | |
|---|---|
| **Excel** | 2016 · 2019 · 2021 · 2024 · Microsoft 365, 32-bit or 64-bit |
| **Windows** | 10 · 11, with .NET Framework 4.7.2 or later (already part of current Windows) |

## Features

- **Navigator.** Every open workbook in one list, in the order you drag them into. Click to
  switch, `×` to close, right-click to copy the file name or path or reveal it in File Explorer.
  Below it, the active workbook's sheets: click to switch, drag to reorder, double-click to rename
  (checked against Excel's naming rules), right-click to duplicate or delete.
- **Sync pairs.** Link two workbooks, such as two versions of the same file, and jump between them
  with ``Alt+` ``. A coloured badge marks each pair. Closing one either breaks the pair or closes
  the other as well, whichever you choose.
- **Several monitors.** Show all workbooks, group them by monitor, or show only those on the
  current monitor. The panel can be shown on some monitors and hidden on others.
- **Search and replace.** Search the active sheet or the whole workbook as you type. Results are
  listed by sheet, row and value with the match highlighted; click one or use `Enter`, `↑` and `↓`
  to jump to it. Matching ignores accents and can match case. Replace one match or all of them.
  Large sheets are scanned in blocks, so Excel stays responsive.
- **Visual bookmarks.** `Ctrl+Shift+B` pins the selection: a thumbnail of the range plus its
  location. Double-click to go back. If the workbook is closed, XL Hub offers to reopen it, or the
  newest version of it on disk. With *Track cell position* on, a hidden named range keeps the
  bookmark on the same cells when rows or columns are inserted. Up to 50 are kept.
- **Workspaces.** Save the open workbooks as a named set and reopen them in one step. When a newer
  file exists, recognised from a version in its name (`v1.2`, `2024`, `20240101`), XL Hub suggests
  it and lets you review each swap before anything opens.
- **Ribbon tools.** An **XL Hub** tab on the ribbon adds:
  - **Go To** (`Ctrl+G`): jump to a row (`120`), a row and column (`120:5`), a cell (`C120`) or a
    cell on another sheet (`Sheet2!C120`, `'My Sheet'!120:5`).
  - **Fit Shape Text** (`Ctrl+Alt+F`): resize shapes whose text overflows, wider first within the
    visible window, then taller. Can be undone.
  - **Highlight Version**: fill in yellow every row of the active sheet that contains a marker
    such as `v1.2`. `Ctrl+Z` removes it.
- **Copy QA reference.** A cell right-click item that copies the selection's location as a
  Vietnamese review phrase, for example `Ở sheet [Sheet1], line 12` or `line 12~15` ("line" means
  row).
- **Performance bar.** Excel's RAM and CPU usage at the foot of the panel, refreshed every 1 to 60
  seconds.

Tabs, shortcuts and most of these features can be turned off or changed in **Settings**.

## Keyboard shortcuts

Shortcuts work while Excel has focus and pause while an XL Hub dialog is open. Change any of them
in **Settings → Keyboard**.

| Shortcut | Action |
|---|---|
| `Ctrl+G` | Go To |
| `Ctrl+Shift+B` | Pin a visual bookmark |
| `Ctrl+Alt+F` | Fit shape text |
| `Alt+H` | Show or hide the Hub Panel |
| `Alt+N` | Navigator tab |
| `Alt+F` | Search tab |
| `Alt+1` / `Alt+2` | Previous / next workbook |
| ``Alt+` `` | The paired (sync) workbook |

> [!NOTE]
> `Ctrl+G` and `Alt+F` replace Excel's own Go To and File menu shortcuts. Reassign them in
> Settings if you prefer Excel's.

## Install

Builds are on the [Releases](https://github.com/ducdt1298/xl-hub/releases/latest) page as
`XLHub.zip`.

> [!IMPORTANT]
> **The add-in is not code-signed.** Windows blocks files downloaded from the internet, and Excel
> will not load a blocked add-in. Unblock the zip before you extract it (step 1 below).

<details open>
<summary><b>Add it to Excel</b></summary>

1. Right-click `XLHub.zip`, choose **Properties**, tick **Unblock** and click **OK**.
2. Extract it to a folder on a local drive. Keep the five files together in the `XLHub` folder.
3. In Excel, open **File → Options → Add-ins**, set **Manage** to **Excel Add-ins** and click
   **Go…**, then **Browse…**.
4. Pick the file that matches your Excel. **File → Account → About Excel** shows which one you have.
   - 64-bit Excel: `XlHub-AddIn64.xll`
   - 32-bit Excel: `XlHub-AddIn.xll`
5. Open the **XL Hub** tab on the ribbon and click **Hub Panel**.

Excel now loads XL Hub every time it starts.

</details>

<details>
<summary><b>Remove it</b></summary>

1. In Excel, open **File → Options → Add-ins → Manage: Excel Add-ins → Go…**.
2. Untick **XL Hub** and click **OK**.
3. Close Excel and delete the `XLHub` folder.
4. To remove your settings, bookmarks and workspaces as well, delete `%APPDATA%\XL Hub`.

</details>

<details>
<summary><b>If something does not work</b></summary>

**The XL Hub tab does not appear on the ribbon.** Check that XL Hub is ticked under **Excel
Add-ins**, that you picked the `.xll` for your Excel's bitness, and that the zip was unblocked
before you extracted it. Load the add-in from a local drive, not a network share, and make sure
.NET Framework 4.7.2 or later is installed.

**The Hub Panel opens in the wrong place.** Click **Hub Panel** again. If that does not help,
close Excel and delete `%APPDATA%\XL Hub\pane-state.ini`.

**The build fails because an `.xll` is in use.** Close every Excel window, end any `EXCEL.EXE`
left in Task Manager, and build again.

</details>

> [!TIP]
> **Everything stays on your computer.** XL Hub makes no network connections. Settings live in
> `%APPDATA%\XL Hub\pane-state.ini`, bookmarks in `bookmarks.json` and `bookmarks\thumbnails\`,
> and workspaces in `workspaces.json`. Delete `pane-state.ini` to reset the panel to its defaults.

## Build from source

You need Windows and the [.NET SDK](https://dotnet.microsoft.com/download) 6.0 or later. NuGet
restores Excel-DNA on the first build.

```powershell
git clone https://github.com/ducdt1298/xl-hub.git
cd xl-hub
dotnet build -c Release -p:RunExcelDnaPack=false                             # add-in files
dotnet build -c Release -p:RunExcelDnaBuild=false -p:RunExcelDnaPack=false   # compile check only, faster
```

The first command writes five files to `bin\Release\net472\`: `XlHub-AddIn.xll` and `.dna` for
32-bit Excel, `XlHub-AddIn64.xll` and `.dna` for 64-bit Excel, and `XlHub.dll`. Put them in a
folder named `XLHub` and zip it to make a release. Close Excel completely before rebuilding: a
running Excel locks the `.xll` files.

| Layer | Choice |
|---|---|
| Add-in host | Excel-DNA 1.9 (`.xll` loaders for 32- and 64-bit Excel) |
| Runtime | .NET Framework 4.7.2, C# |
| UI | WPF in an Excel custom task pane, MVVM |
| Excel access | COM interop through ExcelDna.Interop (Office PIAs) |
| Storage | INI and JSON files in `%APPDATA%\XL Hub\` |

## Documentation

| Document | Contents |
|---|---|
| [CLAUDE.md](CLAUDE.md) | Architecture, start-up order, data flow, and the file behind each feature |
| [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md) | Excel-DNA and the other components XL Hub uses, with their licenses |

Bug reports and pull requests are welcome. There are no automated tests, so please say how you
tested a change in Excel and with which bitness.

## License

[MIT](LICENSE). Third-party components are covered by their own licenses, listed in
[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

Microsoft and Excel are trademarks of the Microsoft group of companies. XL Hub is not affiliated
with or endorsed by Microsoft.

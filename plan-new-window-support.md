# Plan: New Window Support

## Context

Khi user mở một workbook rồi dùng **View → New Window**, Excel tạo thêm một cửa sổ thứ hai cho cùng workbook đó. Hai cửa sổ được đặt tên `Book1.xlsx:1` và `Book1.xlsx:2`.

Hiện tại add-in có 3 vấn đề:

1. **`WorkbookNewWindow` event chưa được subscribe** → catalog không biết có window mới, `WorkbookCatalog` không được rebuild, `workbook.Windows` collection không được đọc lại.

2. **`WorkbookItem.WindowHandle` chỉ lưu `windows[1].Hwnd`** (window đầu tiên) và không bao giờ được cập nhật khi user chuyển sang window thứ 2. Khi user kích hoạt `Book1.xlsx:2`, `WindowHandle` vẫn trỏ về HWND của window 1.

3. **Monitor mode `CurrentMonitorOnly` dùng một handle duy nhất** để kiểm tra monitor → nếu workbook có 2 cửa sổ trên 2 màn hình khác nhau, pane ở màn hình 2 sẽ không thấy workbook đó (vì handle đang trỏ về màn hình 1).

Sự kiện `WorkbookNewWindow` + `WindowActivate` được gọi liên tiếp khi tạo window mới — nhưng `InvalidateCatalog` đã có debouncing (`_pendingInvalidation |=`) nên coalesce tự động, không cần lo double-refresh.

---

## Thiết kế

**`WindowHandle` (int?) = primary handle** — window đang active nhất của workbook đó, dùng cho `GroupByMonitor` label.

**`WindowHandles` (IReadOnlyList\<int\>) = tất cả handles** — dùng cho `CurrentMonitorOnly` filter: workbook hiện trên monitor nào thì pane đó thấy workbook đó.

---

## Files cần sửa

### 1. `Services/ExcelInteropService.cs`

Trong `AttachEvents()` / `DetachEvents()` — thêm `WorkbookNewWindow`:

```csharp
_applicationEvents.WorkbookNewWindow += OnWorkbookNewWindow;
// DetachEvents:
_applicationEvents.WorkbookNewWindow -= OnWorkbookNewWindow;
```

Thêm handler (gần `OnWindowActivate` line ~1151):

```csharp
private void OnWorkbookNewWindow(Excel.Workbook workbook, Excel.Window window) =>
    InvalidateCatalog(CatalogInvalidation.WorkbookCatalog | CatalogInvalidation.ActiveContext);
```

---

### 2. `Services/ExcelCatalogSnapshotService.cs`

**`WorkbookSnapshot` class** — thêm `WindowHandles`, cập nhật constructor + factory:

```csharp
public WorkbookSnapshot(string name, string fullPath, string key, bool isActive,
    int? windowHandle = null, IReadOnlyList<int> windowHandles = null)
{
    // ...existing...
    WindowHandles = windowHandles ?? Array.Empty<int>();
}

public IReadOnlyList<int> WindowHandles { get; }

// Thay WithIsActive bằng With(bool, int?):
public WorkbookSnapshot With(bool isActive, int? primaryWindowHandle)
{
    if (IsActive == isActive && WindowHandle == primaryWindowHandle)
        return this;
    return new WorkbookSnapshot(Name, FullPath, Key, isActive, primaryWindowHandle, WindowHandles);
}
```

`EqualsSnapshot` — thêm so sánh `WindowHandles`:

```csharp
(WindowHandles ?? Array.Empty<int>())
    .SequenceEqual(other.WindowHandles ?? Array.Empty<int>()) &&
```

**`ReadWorkbookWindowHandles` (private static)** — mới, trả toàn bộ HWNDs:

```csharp
private static IReadOnlyList<int> ReadWorkbookWindowHandles(Excel.Workbook workbook)
{
    if (workbook == null) return Array.Empty<int>();
    try
    {
        dynamic windows = workbook.Windows;
        var count = (int)windows.Count;
        var result = new List<int>(count);
        for (var i = 1; i <= count; i++)
            result.Add(Convert.ToInt32(windows[i].Hwnd));
        return result;
    }
    catch (Exception exception)
    {
        ExcelInteropTrace.TraceComError(nameof(ReadWorkbookWindowHandles), exception);
        return Array.Empty<int>();
    }
}
```

**`ReadWorkbooks()`** — dùng `ReadWorkbookWindowHandles`, chọn primary handle = handle đầu tiên:

```csharp
var handles = ReadWorkbookWindowHandles(workbook);
var primaryHandle = handles.Count > 0 ? (int?)handles[0] : null;
result.Add(new WorkbookSnapshot(workbook.Name, fullPath, key,
    ExcelWorkbookIdentity.EqualsKey(key, activeWorkbookKey),
    primaryHandle, handles));
```

Xóa method `ReadWorkbookWindowHandle` (singular) cũ.

**`Refresh()`** — truyền `activeWindowHandle` vào `UpdateWorkbookActivity`:

```csharp
var workbooks = shouldRebuildWorkbooks
    ? ReadWorkbooks(activeContext.ActiveWorkbookKey)
    : UpdateWorkbookActivity(previous.Workbooks, activeContext.ActiveWorkbookKey,
                             activeContext.ActiveWindowHandle);
```

**`UpdateWorkbookActivity()`** — signature mới + update primary handle:

```csharp
private static IReadOnlyList<WorkbookSnapshot> UpdateWorkbookActivity(
    IReadOnlyList<WorkbookSnapshot> source,
    string activeWorkbookKey,
    int? activeWindowHandle)
{
    // ...existing loop logic, nhưng thay WithIsActive(isActive) bằng:
    var primaryHandle = isActive ? (activeWindowHandle ?? item.WindowHandle) : item.WindowHandle;
    updated.Add(item.With(isActive, primaryHandle));
}
```

**`GetAllWorkbooks()`** — thêm `WindowHandles`:

```csharp
new WorkbookItem
{
    // ...existing...
    WindowHandles = item.WindowHandles,
}
```

---

### 3. `Models/WorkbookItem.cs`

Thêm property (không cần `SetProperty` vì UI không bind trực tiếp):

```csharp
public IReadOnlyList<int> WindowHandles { get; set; } = Array.Empty<int>();
```

---

### 4. `ViewModels/NavigatorViewModel.cs`

**`ApplyMonitorMode()`** — `CurrentMonitorOnly` dùng `WindowHandles.Any(...)`:

```csharp
if (mode == WorkbookMonitorMode.CurrentMonitorOnly && _windowHandle.HasValue)
{
    var paneMonitor = MonitorHelper.GetMonitorDeviceName(_windowHandle.Value);
    if (!string.IsNullOrWhiteSpace(paneMonitor))
    {
        visibleItems = source
            .Where(workbook =>
                workbook.WindowHandles.Any(h =>
                    string.Equals(
                        MonitorHelper.GetMonitorDeviceName(h),
                        paneMonitor,
                        StringComparison.OrdinalIgnoreCase)))
            .ToList();
    }
}
```

`GroupByMonitor` label vẫn dùng `workbook.WindowHandle` (primary = window đang active) — không đổi.

**`UpdateWorkbooksInPlace()`** — thêm sync `WindowHandles`:

```csharp
existing.WindowHandles = next.WindowHandles;
```

---

## Thứ tự implement

1. `Services/ExcelCatalogSnapshotService.cs` — `WorkbookSnapshot` + `ReadWorkbookWindowHandles` + `ReadWorkbooks` + `UpdateWorkbookActivity` + `GetAllWorkbooks`
2. `Models/WorkbookItem.cs` — thêm `WindowHandles`
3. `ViewModels/NavigatorViewModel.cs` — `ApplyMonitorMode` + `UpdateWorkbooksInPlace`
4. `Services/ExcelInteropService.cs` — subscribe `WorkbookNewWindow`

---

## Verification

1. `dotnet build -c Release -p:RunExcelDnaBuild=false -p:RunExcelDnaPack=false` — 0 errors
2. `dotnet build -c Release` — tạo XLL
3. Mở 1 workbook trong Excel, dùng **View → New Window** → Navigator vẫn hiện workbook 1 lần ✅
4. Chuyển qua lại giữa 2 cửa sổ → cả 2 pane đều hoạt động đúng ✅
5. Kéo cửa sổ 2 sang màn hình khác → ở mode `CurrentMonitorOnly`, pane màn hình 2 thấy workbook đó ✅
6. Ở mode `GroupByMonitor`, workbook xuất hiện dưới nhóm monitor của cửa sổ đang active ✅
7. Đóng cửa sổ thứ 2 (View → Close Window) → Navigator không bị lỗi, workbook vẫn hiện ✅

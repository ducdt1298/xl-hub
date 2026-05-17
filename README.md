# XL Hub

XL Hub là Excel add-in dạng Custom Task Pane, hỗ trợ điều hướng nhanh workbook/sheet, tìm kiếm/thay thế nội dung, ghi chú Markdown theo workbook, và quản lý workspace (bộ workbook) ngay trong Excel.

## Tính năng

### Tab Navigator
- Hiển thị danh sách workbook đang mở, chuyển nhanh hoặc đóng trực tiếp từ Task Pane
- Kéo thả để thay đổi thứ tự workbook trong danh sách
- Hiển thị danh sách sheet của workbook đang active
- Chuyển nhanh sang sheet khác, kéo thả để đổi thứ tự sheet
- Đổi tên sheet inline bằng double-click
- Xóa hoặc duplicate sheet bằng menu chuột phải
- Ẩn/hiện hidden sheets
- **Sync groups**: ghép đôi workbook để chuyển sheet đồng thời trên cả hai
- **Monitor grouping**: hiển thị workbook theo màn hình (`All` / `CurrentOnly` / `GroupByMonitor`)
- Ghi nhớ trạng thái pane, vị trí dock, độ rộng, tỷ lệ vùng Workbook/Sheet, tab đang chọn

### Tab Search
- Tìm kiếm theo phạm vi `Sheet` hoặc `Workbook`
- Hỗ trợ tìm kiếm không dấu cho tiếng Việt có dấu
- Bật/tắt Match Case
- Replace một kết quả hoặc Replace All
- Hiển thị kết quả dạng bảng gồm `Sheet`, `Line`, `Value`
- Click kết quả để nhảy tới đúng ô; dùng `Enter`, `↑`, `↓` để duyệt kết quả
- Double-click cột `Value` để chọn/copy text

### Tab Notes
- Ghi chú Markdown riêng cho từng workbook
- Lọc ghi chú theo text
- Tự động lưu sau 200 ms khi dừng gõ
- Tự migrate ghi chú khi workbook đổi tên hoặc đổi phiên bản

### Tab Workspaces
- Lưu bộ workbook đang mở thành một workspace có tên
- Mở lại workspace: tự động mở lại tất cả file đã lưu
- Gợi ý phiên bản mới hơn: nhận diện file mới theo pattern tên (`v1.2`, `2024`, `20240101`...) và đề xuất thay thế trước khi mở
- Xóa và quản lý workspace qua dialog riêng

### Go To
- Nút trên Ribbon hoặc phím tắt có thể tùy chỉnh (mặc định `Ctrl+Shift+G`)
- Hỗ trợ nhập: số dòng, `dòng:cột`, ô `A1`, `Sheet!A1`, `Sheet!dòng:cột`
- Chuyển vùng chọn trong Excel tới ô cần tới

### Fit Shape Text
- Nút trên Ribbon hoặc phím tắt có thể tùy chỉnh (mặc định `Ctrl+Alt+F`)
- Quét sheet đang active, tìm các shape có text bị tràn ra ngoài
- Tự động mở rộng chiều cao shape cho đến khi toàn bộ text hiển thị đầy đủ
- Hỗ trợ Undo sau khi thực hiện

### Phím tắt toàn cục (cấu hình trong Settings)

Các phím tắt được bắt bằng hook `WH_KEYBOARD_LL`, hoạt động bất kể focus đang ở đâu. Mặc định:

| Phím tắt | Hành động |
|----------|-----------|
| `Ctrl+Shift+G` | Mở dialog Go To |
| `Alt+F` | Chuyển sang tab Search |
| `Alt+H` | Ẩn/hiện Hub Panel |
| `Alt+N` | Chuyển sang tab Navigator |
| `Alt+1` | Workbook trước đó |
| `Alt+2` | Workbook tiếp theo |
| `` Alt+` `` | Chuyển sang workbook được ghép đôi (sync partner) |
| `Ctrl+Alt+F` | Fit Shape Text |

## Yêu cầu

- Windows 10/11
- Microsoft Excel 2016 trở lên (32-bit hoặc 64-bit)
- .NET Framework 4.7.2 trở lên

Nếu build từ source:
- .NET SDK có thể build target `net472`
- NuGet restore được `ExcelDna.AddIn` v1.9.0 và `ExcelDna.Interop` v15.0.1

## Build từ source

Mở PowerShell tại thư mục repo và chạy:

```powershell
dotnet build -c Release
```

File add-in sau khi build:
- Excel 64-bit: `bin\Release\net472\publish\XlHub-AddIn64-packed.xll`
- Excel 32-bit: `bin\Release\net472\publish\XlHub-AddIn-packed.xll`

Nếu chỉ muốn kiểm tra compile mà chưa pack `.xll`:

```powershell
dotnet build -c Release -p:RunExcelDnaBuild=false -p:RunExcelDnaPack=false
```

> **Lưu ý:** Excel phải được đóng hoàn toàn trước khi build — file `.xll` bị Excel khóa khi đang chạy.

## Kiểm tra Excel 32-bit hay 64-bit

Trong Excel, mở:

```
File → Account → About Excel
```

Trong cửa sổ About Excel sẽ có thông tin `32-bit` hoặc `64-bit`.

## Cài add-in vào Excel

### Cách 1: Load qua Excel Add-ins (khuyến nghị)

1. Mở Excel
2. Vào `File → Options → Add-ins`
3. Ở `Manage`, chọn `Excel Add-ins`, rồi bấm `Go...`
4. Bấm `Browse...`
5. Chọn đúng file `.xll` theo kiến trúc Excel:
   - Excel 64-bit: `XlHub-AddIn64-packed.xll`
   - Excel 32-bit: `XlHub-AddIn-packed.xll`
6. Bấm `OK`
7. Vào tab `XL Hub` trên Ribbon → bấm `Hub Panel` để mở Task Pane

### Cách 2: Mở trực tiếp file `.xll`

1. Đóng Excel nếu đang chạy add-in cũ
2. Double-click file `.xll` tương ứng 32-bit/64-bit
3. Nếu Excel hỏi xác nhận, chọn `Enable` hoặc `OK`

Cách 1 giúp Excel tự load add-in mỗi khi khởi động.

## Hướng dẫn sử dụng

### Navigator

- Click một workbook để chuyển sang workbook đó; bấm `×` để đóng
- Kéo icon drag ở bên trái để đổi thứ tự workbook
- Click một sheet để chuyển sang sheet đó
- Kéo icon `≡` để đổi thứ tự sheet trong Excel
- Double-click tên sheet để đổi tên trực tiếp
- Chuột phải vào sheet để `Rename`, `Delete`, `Duplicate`
- Dùng checkbox `Show hidden sheets` để hiện/ẩn sheet đang bị ẩn

### Search

- Nhập nội dung vào ô `Search`; chọn phạm vi `Sheet` hoặc `Workbook`
- Bật `Aa` nếu muốn Match Case
- Bấm nút mũi tên để mở ô `Replace`
- Bấm icon Replace để thay thế kết quả đang chọn; Replace All để thay toàn bộ
- `Enter` để chọn kết quả đầu/tiếp theo; `↑` / `↓` khi focus ở bảng kết quả

### Notes

- Chọn workbook cần ghi chú từ danh sách bên trái
- Gõ trực tiếp vào vùng editor; nội dung tự lưu sau 200 ms
- Dùng ô tìm kiếm phía trên để lọc danh sách ghi chú

### Workspaces

- Bấm `Save` để lưu bộ workbook đang mở thành workspace mới
- Click workspace trong danh sách → bấm `Open` để mở lại
- Nếu có phiên bản file mới hơn, dialog review sẽ xuất hiện để chọn thay thế trước khi mở
- Bấm `Manage` để đổi tên hoặc xóa workspace

### Go To

- Bấm nút `Go To` trên Ribbon hoặc dùng phím tắt (mặc định `Ctrl+Shift+G`)
- Nhập đích đến theo định dạng:
  - `100` — dòng 100, cột hiện tại
  - `100:5` — dòng 100, cột 5
  - `C10` — ô C10
  - `Sheet2!C10` — ô C10 trên Sheet2

## Dữ liệu cấu hình

| File | Vị trí | Nội dung |
|------|--------|----------|
| `pane-state.ini` | `%APPDATA%\XL Hub\` | Trạng thái UI: pane, dock, độ rộng, tab, thứ tự workbook, chế độ monitor, cấu hình phím tắt |
| `workspaces.json` | `%APPDATA%\XL Hub\` | Danh sách workspace đã lưu |

Xóa `pane-state.ini` để reset toàn bộ trạng thái pane về mặc định.

## Gỡ add-in khỏi Excel

1. Mở Excel → `File → Options → Add-ins`
2. Ở `Manage`, chọn `Excel Add-ins` → `Go...`
3. Bỏ tick add-in XL Hub → `OK`
4. Nếu muốn xóa hẳn, đóng Excel rồi xóa file `.xll`

## Lỗi thường gặp

### Không thấy tab XL Hub trên Ribbon
- Kiểm tra add-in đã được tick trong `Excel Add-ins`
- Kiểm tra đã chọn đúng file `.xll` theo bản Excel 32-bit/64-bit
- Đóng Excel rồi mở lại

### Excel không load được `.xll`
- Kiểm tra máy có .NET Framework 4.7.2 trở lên
- Kiểm tra đúng bản `.xll` 32-bit/64-bit
- Nếu file tải từ internet: chuột phải → `Properties` → tick `Unblock`
- Nên copy `.xll` về ổ local, tránh load từ network share

### Build bị báo file `.xll` đang bị dùng
- Đóng toàn bộ Excel (kể cả process `EXCEL.EXE` chạy nền)
- Chạy lại `dotnet build -c Release`

### Task Pane không khôi phục đúng trạng thái
- Bấm lại nút `Hub Panel` trên Ribbon
- Nếu vẫn lỗi, đóng Excel và xóa `%APPDATA%\XL Hub\pane-state.ini` để add-in tự tạo lại

## Ghi chú kỹ thuật

- Add-in đóng gói bằng Excel-DNA thành file `.xll` — không cần cài đặt riêng
- UI dùng WPF, được host trong WinForms `ElementHost` để chạy trong Excel Custom Task Pane
- Phím tắt toàn cục dùng Windows hook `WH_KEYBOARD_LL`
- Không cần server, cài theo từng máy bằng file `.xll`

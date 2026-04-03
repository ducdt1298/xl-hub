# XL SpeedUp

XL SpeedUp là Excel add-in dạng Custom Task Pane, hỗ trợ điều hướng nhanh workbook/sheet và tìm kiếm/thay thế nội dung ngay trong Excel.

## Tính năng

### Tab Navigator
- Hiển thị danh sách workbook đang mở
- Chuyển nhanh sang workbook khác
- Đóng workbook trực tiếp từ Task Pane
- Kéo thả để thay đổi thứ tự workbook trong danh sách add-in
- Hiển thị danh sách sheet của workbook đang active
- Chuyển nhanh sang sheet khác
- Kéo thả để thay đổi thứ tự sheet
- Đổi tên sheet inline bằng double-click
- Xóa hoặc duplicate sheet bằng menu chuột phải
- Ẩn/hiện hidden sheets
- Ghi nhớ trạng thái pane, vị trí dock, độ rộng pane, tỷ lệ vùng Workbook/Sheet, tab đang chọn, và thứ tự workbook

### Tab Search
- Tìm kiếm theo phạm vi `Sheet` hoặc `Workbook`
- Hỗ trợ tìm kiếm không dấu cho tiếng Việt có dấu
- Bật/tắt Match Case
- Replace một kết quả hoặc Replace All
- Hiển thị kết quả dạng bảng gồm `Sheet`, `Line`, `Value`
- Click kết quả để nhảy tới đúng ô trong Excel
- Dùng `Enter`, `↑`, `↓` để duyệt kết quả
- Double-click cột `Value` để chọn/copy text
- Hiển thị thống kê số kết quả tìm được

## Yêu cầu

- Windows 10/11
- Microsoft Excel 2016 trở lên
- .NET Framework 4.7.2 trở lên

Nếu build từ source:
- Visual Studio 2019/2022 hoặc .NET SDK có thể build `net472`
- NuGet restore được `ExcelDna.AddIn` và `ExcelDna.Interop`

## Build từ source

Mở PowerShell tại thư mục repo và chạy:

```powershell
dotnet build -c Release
```

File add-in sau khi build:
- Excel 64-bit: `bin\Release\net472\publish\XlSpeedUp-AddIn64-packed.xll`
- Excel 32-bit: `bin\Release\net472\publish\XlSpeedUp-AddIn-packed.xll`

Nếu chỉ muốn kiểm tra compile mà chưa pack `.xll`:

```powershell
dotnet build -c Release -p:RunExcelDnaBuild=false -p:RunExcelDnaPack=false
```

## Kiểm tra Excel 32-bit hay 64-bit

Trong Excel, mở:

```text
File -> Account -> About Excel
```

Trong cửa sổ About Excel sẽ có thông tin `32-bit` hoặc `64-bit`.

## Cài add-in vào Excel

### Cách 1: Load qua Excel Add-ins
1. Mở Excel
2. Vào `File -> Options -> Add-ins`
3. Ở `Manage`, chọn `Excel Add-ins`, rồi bấm `Go...`
4. Bấm `Browse...`
5. Chọn đúng file `.xll` theo kiến trúc Excel:
   - Excel 64-bit: `XlSpeedUp-AddIn64-packed.xll`
   - Excel 32-bit: `XlSpeedUp-AddIn-packed.xll`
6. Bấm `OK`
7. Vào tab `XL SpeedUp` trên Ribbon
8. Bấm `Navigator` để mở/ẩn Task Pane

### Cách 2: Mở trực tiếp file `.xll`
1. Đóng Excel nếu đang chạy add-in cũ
2. Double-click file `.xll` tương ứng 32-bit/64-bit
3. Nếu Excel hỏi xác nhận, chọn `Enable` hoặc `OK`
4. Kiểm tra tab `XL SpeedUp` trên Ribbon

Khuyến nghị dùng Cách 1 nếu muốn Excel ghi nhớ add-in lâu dài.

## Hướng dẫn sử dụng

### Navigator
- Click một workbook để chuyển sang workbook đó
- Kéo icon drag ở bên trái workbook để đổi thứ tự hiển thị
- Bấm nút `x` để đóng workbook
- Click một sheet để chuyển sang sheet đó
- Kéo icon `≡` để đổi thứ tự sheet
- Double-click tên sheet để đổi tên trực tiếp
- Chuột phải vào sheet để `Rename`, `Delete`, `Duplicate`
- Dùng checkbox `Show hidden sheets` để hiện/ẩn sheet đang bị ẩn
- Bấm icon reload ở vùng Workbooks để refresh lại trạng thái workbook/sheet

### Search
- Nhập nội dung vào ô `Search`
- Chọn phạm vi `Sheet` hoặc `Workbook` bằng dropdown trong ô Search
- Bật `Aa` nếu muốn Match Case
- Bấm nút mũi tên để hiện ô `Replace`
- Bấm icon Replace để thay thế kết quả đang chọn
- Bấm icon Replace All để thay thế toàn bộ kết quả trong phạm vi hiện tại
- Bấm `Enter` để chọn kết quả đầu tiên, bấm tiếp `Enter` để nhảy sang kết quả tiếp theo
- Khi focus ở bảng kết quả, dùng `↑` / `↓` để di chuyển giữa các dòng
- Double-click cột `Value` để chọn và copy text

## Dữ liệu cấu hình

Trạng thái UI được lưu tại:

```text
%APPDATA%\XL SpeedUp\pane-state.ini
```

File này lưu:
- Pane đang hiện/ẩn
- Vị trí dock trái/phải
- Độ rộng pane
- Tỷ lệ chiều cao vùng Workbooks/Sheets
- Có hiển thị hidden sheets hay không
- Thứ tự workbook trong add-in
- Tab đang chọn

## Gỡ add-in khỏi Excel

1. Mở Excel
2. Vào `File -> Options -> Add-ins`
3. Ở `Manage`, chọn `Excel Add-ins`, rồi bấm `Go...`
4. Bỏ tick add-in XL SpeedUp
5. Bấm `OK`
6. Nếu muốn xóa hẳn, đóng Excel rồi xóa file `.xll`

## Lỗi thường gặp

### Không thấy tab XL SpeedUp trên Ribbon
- Kiểm tra add-in đã được tick trong `Excel Add-ins`
- Kiểm tra đã chọn đúng file `.xll` theo bản Excel 32-bit/64-bit
- Đóng Excel rồi mở lại

### Excel không load được `.xll`
- Kiểm tra máy có .NET Framework 4.7.2 trở lên
- Kiểm tra đúng bản `.xll` 32-bit/64-bit
- Nếu file được tải từ internet, chuột phải vào file `.xll` -> `Properties` -> tick `Unblock` nếu có
- Nên copy `.xll` về ổ local, tránh load trực tiếp từ network share

### Build bị báo file `.xll` đang bị dùng bởi process khác
- Đóng toàn bộ Excel
- Kiểm tra không còn process `EXCEL.EXE` chạy nền
- Chạy lại `dotnet build -c Release`

### Task Pane không khôi phục đúng trạng thái
- Kiểm tra file `%APPDATA%\XL SpeedUp\pane-state.ini`
- Bấm lại nút `Navigator` trên Ribbon
- Nếu file state bị lỗi, có thể đóng Excel và xóa `pane-state.ini` để add-in tự tạo lại

## Ghi chú kỹ thuật

- Add-in được đóng gói bằng Excel-DNA thành file `.xll`
- UI dùng WPF, được host trong WinForms `ElementHost` để chạy trong Excel Custom Task Pane
- Không cần server riêng, cài theo từng máy bằng file `.xll`

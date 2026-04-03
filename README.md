# XL SpeedUp

Excel add-in dạng Custom Task Pane giúp chuyển nhanh giữa các workbook đang mở và các sheet trong workbook hiện tại.

## Tính năng

- Hiển thị danh sách workbook đang mở
- Chuyển nhanh sang workbook khác
- Đóng workbook trực tiếp từ Task Pane
- Hiển thị danh sách sheet của workbook đang active
- Chuyển nhanh sang sheet khác
- Kéo thả để đổi thứ tự sheet
- Ẩn/hiện sheet ẩn bằng toggle
- Bật/tắt Task Pane từ Ribbon
- Ghi nhớ trạng thái hiển thị, vị trí dock, độ rộng pane, và tùy chọn hiện sheet ẩn

## Yêu cầu

- Windows 10/11
- Excel 2016 trở lên
- .NET Framework 4.7.2 trở lên

Nếu muốn build từ source:

- Visual Studio 2019/2022 hoặc .NET SDK có thể build project `net472`
- NuGet restore được package `ExcelDna.AddIn` và `ExcelDna.Interop`

## Build từ source

Mở PowerShell tại thư mục repo và chạy:

```powershell
dotnet build -c Release
```

Sau khi build thành công, file add-in sẽ nằm tại:

- Excel 32-bit: `bin\Release\net472\publish\XlSpeedUp-AddIn-packed.xll`
- Excel 64-bit: `bin\Release\net472\publish\XlSpeedUp-AddIn64-packed.xll`

## Kiểm tra Excel đang là 32-bit hay 64-bit

Trong Excel, mở:

```text
File -> Account -> About Excel
```

Trong cửa sổ About Excel sẽ có dòng ghi rõ `32-bit` hoặc `64-bit`.

## Cách cài add-in vào Excel

### Cách 1: Nạp thủ công qua Excel Add-ins

1. Mở Excel.
2. Vào `File -> Options -> Add-ins`.
3. Ở dòng `Manage`, chọn `Excel Add-ins`, rồi bấm `Go...`.
4. Bấm `Browse...`.
5. Chọn đúng file `.xll` theo kiến trúc Excel:
   - Excel 64-bit: `XlSpeedUp-AddIn64-packed.xll`
   - Excel 32-bit: `XlSpeedUp-AddIn-packed.xll`
6. Bấm `OK` để load add-in.
7. Trên Ribbon sẽ xuất hiện tab `XL SpeedUp`.
8. Bấm nút `Bộ điều hướng` để mở/ẩn Task Pane.

### Cách 2: Mở trực tiếp file `.xll`

1. Đóng Excel nếu đang mở nhiều phiên làm việc.
2. Double-click file `.xll` tương ứng với bản Excel 32-bit/64-bit.
3. Nếu Excel hỏi xác nhận load add-in, chọn `Enable` hoặc `OK`.
4. Kiểm tra tab `XL SpeedUp` trên Ribbon.

Lưu ý: cách mở trực tiếp thường tiện để test nhanh, còn nếu muốn Excel tự nhớ add-in lâu dài thì nên dùng Cách 1.

## Cách sử dụng

1. Mở Excel và load XL SpeedUp.
2. Vào tab `XL SpeedUp`.
3. Bấm `Bộ điều hướng` để mở Task Pane.
4. Trong vùng `SỔ LÀM VIỆC`, click một workbook để chuyển sang workbook đó.
5. Bấm nút `✕` để đóng workbook.
6. Trong vùng `TRANG TÍNH`, click một sheet để chuyển sang sheet đó.
7. Kéo icon `≡` để đổi thứ tự sheet.
8. Tick `Hiện sheet ẩn` nếu muốn xem cả sheet đang bị ẩn.

## Dữ liệu cấu hình được lưu ở đâu

Trạng thái Task Pane được lưu tại:

```text
%APPDATA%\XL SpeedUp\pane-state.ini
```

File này lưu các tùy chọn:

- Task Pane đang hiện hay ẩn
- Dock trái/phải
- Độ rộng pane
- Có hiện sheet ẩn hay không

## Gỡ add-in khỏi Excel

1. Mở Excel.
2. Vào `File -> Options -> Add-ins`.
3. Ở `Manage`, chọn `Excel Add-ins`, rồi bấm `Go...`.
4. Bỏ tick `XL SpeedUp` hoặc add-in tương ứng.
5. Bấm `OK`.
6. Nếu muốn xóa hẳn, xóa file `.xll` khỏi máy sau khi đã unload khỏi Excel.

## Khắc phục lỗi thường gặp

### Không thấy tab XL SpeedUp trên Ribbon

- Kiểm tra add-in đã được tick trong `File -> Options -> Add-ins -> Excel Add-ins -> Go...`
- Kiểm tra bạn đã chọn đúng file `.xll` theo bản Excel 32-bit/64-bit
- Đóng Excel và mở lại

### Excel báo không load được `.xll`

- Đảm bảo máy có .NET Framework 4.7.2 trở lên
- Kiểm tra lại kiến trúc Excel 32-bit/64-bit và chọn đúng file `.xll`
- Nếu file `.xll` được copy từ máy khác hoặc tải từ internet, thử chuột phải vào file `.xll` -> `Properties` -> tick `Unblock` nếu có -> `OK`
- Nên copy file `.xll` về ổ local, tránh load trực tiếp từ network share

### Task Pane không hiện lại như lần trước

- Kiểm tra file `%APPDATA%\XL SpeedUp\pane-state.ini` có bị xóa hoặc bị chặn quyền ghi không
- Bấm lại nút `Bộ điều hướng` trên Ribbon để bật pane

## Ghi chú

- Add-in hiện được đóng gói thành file `.xll` bằng Excel-DNA, không cần server riêng.
- Giao diện hiện dùng tiếng Việt.
- Task Pane mặc định dock bên trái, nhưng người dùng có thể kéo đổi vị trí trong Excel.

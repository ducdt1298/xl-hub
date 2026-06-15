# XL Hub — Bản trích xuất toàn bộ tính năng hiện tại

> Tài liệu này mô tả **đầy đủ và chi tiết** các tính năng đang có của add-in **XL Hub**, trích xuất trực tiếp từ source code (không chỉ từ tài liệu). Mục đích: cung cấp ngữ cảnh cho một agent khác tư vấn tính năng mới.
>
> Phiên bản: **1.10.0** · Nền tảng: **C# / .NET Framework 4.7.2 / Excel-DNA** · Loại: Excel Add-in (XLL 32-bit + 64-bit).

---

## 1. Tổng quan sản phẩm

XL Hub là một add-in cho Microsoft Excel, hiển thị một **Custom Task Pane (CTP)** — gọi là **Hub Panel** — gắn bên cạnh cửa sổ Excel. Pane này gồm tối đa 4 tab: **Navigator**, **Search**, **Bookmarks** (Visual Bookmarks), **Workspaces**. Ngoài ra có một **CTP thứ hai** docked bên phải hiển thị **Minimap** kiểu VS Code của sheet đang xem. Add-in bổ sung một tab Ribbon riêng (**XL Hub**) với các công cụ độc lập và một mục trong menu chuột phải của ô (**Copy QA reference**).

Triết lý chính: hỗ trợ **điều hướng và rà soát (review) nhiều workbook** cùng lúc — đặc biệt khi làm việc nhiều cửa sổ / nhiều màn hình.

### Ràng buộc kỹ thuật cần biết (định hình không gian tính năng mới)
- **Toàn bộ là interop COM với Excel**: mọi thao tác đọc/ghi đều qua Excel Application object, marshalling qua `Dispatcher.Invoke` / `ExcelAsyncUtil.QueueAsMacro` (chạy trên Excel STA thread). Không có truy cập trực tiếp file `.xlsx`.
- **Không có DI container**: dùng static service locator (`AddInContext`). Thứ tự khởi tạo: PaneStateService → VisualBookmarkStoreService → WorkspaceStoreService → ExcelInteropService → VisualBookmarkCaptureService → CTPManager.
- **Không có project test / linting**.
- **Excel phải đóng hoàn toàn trước khi build lại** (XLL bị khóa bởi tiến trình đang chạy).
- **Lưu trạng thái** dưới các file trong `%APPDATA%\XL Hub\`:
  - `pane-state.ini` — toàn bộ cấu hình UI/pane (ghi debounce 250 ms).
  - `bookmarks.json` + `bookmarks\thumbnails\<id>.png` — visual bookmarks và ảnh thu nhỏ.
  - `workspaces.json` — danh sách workspace.
  - Có migration một lần từ thư mục cũ `%APPDATA%\XL Pilot`.
- **Giới hạn Excel**: row tối đa 1.048.576, cột tối đa 16.384, tên sheet tối đa 31 ký tự.
- **Đa cửa sổ / đa màn hình** là khái niệm xuyên suốt: một pane riêng cho **mỗi cửa sổ Excel** (keyed theo HWND), trạng thái có thể chia sẻ chung hoặc tách riêng theo từng màn hình.

---

## 2. Khung nền tảng — Hub Panel & vòng đời pane

### 2.1. Hub Panel (Custom Task Pane chính)
- **Là gì**: pane bên chứa 4 tab nghiệp vụ; là điểm truy cập chính của add-in.
- **Bật/tắt**: nút Ribbon "Hub Panel" (toggle), hoặc phím tắt (mặc định **Alt+H**).
- **Mỗi cửa sổ Excel một pane riêng** (lưu theo HWND). Khi mở cửa sổ mới hoặc chuyển cửa sổ active, pane tương ứng được tạo/tái sử dụng.
- **Vị trí dock**: trái / phải (mặc định trái). Người dùng kéo pane để đổi.
- **Độ rộng**: mặc định 320 px, tối thiểu 220 px; thay đổi được nhớ lại (debounce 250 ms khi resize).
- **Khôi phục khi mở lại Excel**: nếu lần trước pane đang hiển thị thì tự bật lại, áp dụng đúng dock + width + tab đang chọn.

### 2.2. Đồng bộ trạng thái đa cửa sổ
- Các trạng thái **chia sẻ** giữa mọi cửa sổ: dock position (khi ở chế độ Shared), width, tab đang chọn, và (tùy cấu hình) trạng thái hiển thị.
- Khi đổi ở một pane, các pane khác được đồng bộ ngay. Pane của cửa sổ đã đóng được "retire" tự động.

### 2.3. Đa màn hình (multi-monitor)
- **Panel position mode**: *Shared* (mọi màn hình chung một vị trí dock) hoặc *Per-monitor* (mỗi màn hình nhớ dock riêng; cửa sổ di chuyển sang màn hình khác sẽ tự áp dụng dock đúng).
- **Independent visibility per monitor** (`PerMonitorVisibility`, mặc định bật): bật/tắt pane trên một màn hình **không** ảnh hưởng màn hình khác.
- Phát hiện màn hình qua `Screen.FromHandle` (device name `\\.\DISPLAY1`..., nhãn "Monitor 1 (Primary)"...). Có logic kiểm tra cửa sổ có thực sự *hiển thị với người dùng* không (loại minimize, cloaked, bị che).

### 2.4. Performance Monitor (thanh hiệu năng)
- **Là gì**: thanh nhỏ ở **đáy pane** hiển thị mức dùng tài nguyên của tiến trình Excel: `Excel RAM <dung lượng> | CPU <phần trăm>%`.
- RAM lấy từ `WorkingSet64`; CPU tính từ `TotalProcessorTime` chia theo số core. **Màu chữ đổi theo mức tải**; có tooltip chi tiết.
- **Cấu hình** trong Settings: bật/tắt (`ShowPerformanceMonitor`, mặc định bật) và **chu kỳ cập nhật** 1/2/5/10/30/60 s (mặc định 5 s).

---

## 3. Mini Map (CTP thứ hai, docked phải)

### 3.1. Khái niệm & vị trí
- Một **minimap kiểu VS Code** thu nhỏ toàn bộ **sheet đang active**, vẽ **màu fill/màu chữ thật** của ô (không phải heatmap trừu tượng).
- Nằm trong **một Custom Task Pane riêng** (tiêu đề "XL Hub Map") docked **bên phải** — tách hẳn pane chính. Mỗi cửa sổ Excel có một minimap pane riêng.
- **Visibility mirror**: minimap chỉ hiện khi `ShowMinimap` bật **và** pane chính đang hiển thị.

### 3.2. Bật/tắt & kích thước
- Bật/tắt trong Settings (`ShowMinimap`, **mặc định bật**).
- Độ rộng: mặc định **90 px**, khoảng **56–200 px**, **kéo resize** được (cạnh CTP), lưu lại (`MinimapWidth`, debounce 250 ms), đồng bộ giữa các cửa sổ.

### 3.3. Nội dung render
- Ưu tiên vẽ: **Shape > Text > Fill**.
- **Màu ô**: đọc `Interior.Color` (fill) và `Font.Color` (chữ). Ô trắng → trong suốt (hiện nền pane).
- **Text overflow**: text căn trái tràn sang ô trống bên phải được vẽ theo bề rộng nhìn thấy thật (ước lượng từ độ dài text so với `ColumnWidth`, dừng ở ô có dữ liệu kế tiếp).
- **Shape**: đọc `Fill.ForeColor`; xử lý đệ quy group. **Ảnh** (`msoPicture`/`msoLinkedPicture`) vẽ bằng **khối màu tím** đánh dấu vị trí + diện tích.
- **Giới hạn đọc màu** `MinimapMaxColorReads = 3000`/lần lấy mẫu: ô vượt giới hạn vẫn được đánh dấu có dữ liệu nhưng vẽ **xám trung tính** (tránh chặn UI quá lâu).
- Các trần khác: tối đa 200.000 dòng, 16.384 cột, 2.000 shape, 20.000 vùng (vượt → cờ truncated). Grid tối đa 48 × 300.

### 3.4. Tỷ lệ dọc & tương tác
- **Tỷ lệ dọc thật**: mỗi grid-row ≈ chiều cao band cố định (~6 px). Sheet ngắn chỉ chiếm **phần trên** của pane (không kéo giãn full).
- **Điều hướng chỉ theo trục Y** (không đổi cột):
  - **Click** một dòng → scroll tới đó + **select** ô (giữ cột hiện tại).
  - **Press-and-drag** dọc → scrub-scroll liên tục (không select, throttle ~55 ms).
  - Có **đường hover** xám theo con trỏ; có **viewport band** xanh lá bán trong suốt theo dõi vùng đang nhìn (poll ~300 ms khi minimap hiển thị).

### 3.5. Cập nhật
- Lấy mẫu chạy trên **Excel macro thread** (`RequestActiveSheetMap` / `RequestActiveViewport` / `ScrollToSheetRow`) với **request-id cancellation** và giải phóng COM.
- Resample **debounce 350 ms**, kích hoạt khi: đổi sheet, đổi cửa sổ/workbook, sửa ô (`ActiveSheetDataChanged`), hoặc bật minimap.

---

## 4. Tab Navigator — Quản lý workbook & sheet

Tab gồm 2 danh sách (workbook trên, sheet dưới), ngăn bởi splitter kéo được; tỷ lệ lưu lại (`WorkbookPaneRatio`, kẹp [0.15, 0.85]).

### 4.1. Danh sách Workbook
- **Chuyển workbook**: click tên → activate; ưu tiên cửa sổ trên cùng màn hình với pane.
- **Đóng workbook**: nút **X**; nếu thuộc sync group thì theo **Sync close policy** (xem 4.4).
- **Kéo-thả sắp xếp lại** (handle ⠿); thứ tự lưu `WorkbookOrder`. Chế độ Group-by-monitor chỉ sắp xếp trong cùng nhóm.
- **Copy file name** / **Copy file path** (chỉ bật khi đã lưu file) / **Reveal in File Explorer** (`explorer /select`) — qua menu chuột phải.
- **Save workspace**: nút (icon bookmark) trên header → mở dialog lưu workspace.

### 4.2. Danh sách Sheet
- **Chuyển sheet**: click → activate.
- **Đổi tên inline**: double-click / chuột phải → Rename. Enter lưu, Esc hủy. Validate luật Excel (≤ 31 ký tự, không chứa `\ / ? * [ ] :`, không bắt đầu/kết thúc bằng `'`, không trùng tên). Lỗi hiển thị inline.
- **Kéo-thả sắp xếp sheet** (handle ≡) → Excel COM `Move`.
- **Context menu**: Rename / Delete / Duplicate (bản sao ngay sau sheet gốc).
- **Hiện/ẩn sheet ẩn**: checkbox "Show hidden sheets" (`ShowHiddenSheets`).

### 4.3. Monitor grouping
- `WorkbookMonitorMode` (mặc định **GroupByMonitor**): *All* / *Group by monitor* (gom theo màn hình, có header) / *This monitor only*.

### 4.4. Sync groups (ghép cặp workbook)
- **Mục đích**: ghép 2 workbook thành cặp; phím tắt "linked workbook" nhảy sang workbook bạn cặp.
- **Tạo**: bật chế độ ghép cặp (icon link) → click workbook 1 → click workbook 2. Cặp lưu `WorkbookSyncGroups`.
- **Hiển thị**: icon link **màu** (8 màu xoay vòng theo group); workbook đang chờ ghép có nhãn "Selected for pairing".
- **Ràng buộc**: không ghép chính nó; chế độ Group-by-monitor chỉ ghép trên cùng màn hình.
- **Sync close policy**: *Break the sync pair* (chỉ đóng nó) hoặc *Close the other workbook too*.

---

## 5. Tab Search — Tìm kiếm & thay thế

- **Real-time**: gõ → tìm sau **debounce 200 ms**; gõ tiếp hủy lượt đang chạy.
- **Scope**: *Sheet* (sheet hiện tại) hoặc *Workbook* (toàn bộ sheet). Ở scope Sheet, cột "Sheet" bị ẩn.
- **Không phân biệt dấu (accent-insensitive)** — luôn bật, tối ưu **tiếng Việt** (chuẩn hóa Unicode, xử lý `đ/Đ`).
- **Match case** (toggle "Aa"): mặc định tắt.
- **Bảng kết quả**: Sheet / Line / Value, **bôi đậm** phần khớp (`SearchHighlightTextBlock`), nhiều đoạn khớp trong một ô.
- **Điều hướng**: click / Enter / ↑ / ↓ → activate workbook+sheet+ô; gõ phím liên tục có coalescing.
- **Thay thế**: *Replace Selected* (1 ô rồi tìm lại) / *Replace All* (toàn phạm vi, báo tiến độ, khóa input).
- **Quét theo block 4096 ô** với cancellation (request-ID): không treo Excel; có nút **Cancel** giữ kết quả đã tìm. Thanh trạng thái mô tả tiến độ/kết quả.

---

## 6. Tab Bookmarks — Visual Bookmarks (THAY THẾ tab Notes cũ)

> Đây là tính năng **mới** ở v1.10.0, thay hoàn toàn cho tab "Notes" markdown trước đây (toàn bộ code Notes đã bị xóa).

### 6.1. Khái niệm
- **Visual Bookmark** = một **ảnh thu nhỏ (thumbnail)** của vùng dữ liệu, kèm tiêu đề và vị trí, để **quay lại nhanh** các điểm quan trọng — nhận diện bằng hình ảnh thay vì chữ.
- Mỗi bookmark gồm: thumbnail PNG, tiêu đề (tùy chọn), workbook key + name + full path, sheet, cell address, thời điểm tạo, và (tùy chọn) tên named range bám theo ô.

### 6.2. Tạo bookmark (capture)
- **3 cách**: nút Ribbon **Pin Bookmark**, nút capture trong panel, hoặc phím tắt (mặc định **Ctrl+Shift+B**).
- **Phạm vi capture**: nếu chọn **1 ô** → chụp toàn bộ **vùng nhìn thấy** của cửa sổ (để có ngữ cảnh); nếu vùng **> 60 dòng hoặc > 30 cột** → kẹp lại; còn lại chụp đúng vùng chọn. Selection nhiều vùng → chỉ lấy vùng đầu.
- **Thumbnail**: tạo bằng `Range.CopyPicture` (bitmap, screen appearance) → đọc clipboard (retry 5×15 ms) → resize ≤ **240×160 px**, PNG 32-bit, nền trắng, bicubic.
- Không cho capture từ Personal Workbook. Lỗi capture thumbnail/named range thì bookmark vẫn tạo (chỉ thiếu phần lỗi).

### 6.3. Bám vị trí ô bằng Named Range (tùy chọn)
- Bật `BookmarkTrackCellPosition` (mặc định **tắt**): khi tạo bookmark, tạo một **named range ẩn** `XLHub_BM_<guid>` trỏ tới vùng.
- Khi chèn/xóa dòng-cột, named range **tự dịch theo** → đi tới bookmark vẫn đúng ô. Lưu ý: bật tính năng này làm workbook bị đánh dấu "đã sửa" (cần lưu).

### 6.4. Thao tác
- **Go to** (double-click / Enter): resolve qua named range; nếu không có thì fallback về cell address tĩnh. Nếu địa chỉ đã dịch chuyển, bookmark được cập nhật lại.
  - Nếu workbook **đã đóng**: thử mở lại file (hoặc bản **mới nhất cùng version-family** trên đĩa), hỏi người dùng.
- **Đổi tên** (sửa Title, lưu khi rời ô).
- **Xóa** (xóa kèm thumbnail + named range).
- **Kéo-thả sắp xếp lại** (vô hiệu khi đang lọc "current workbook only").
- **Lọc**: checkbox "Current workbook only" (chỉ bookmark của workbook đang active).
- **Thumbnail size**: None / Small (48×32) / Medium (72×48, mặc định) / Large (120×80).

### 6.5. Lưu trữ & giới hạn
- Một file chung `bookmarks.json` (DataContract JSON, ghi atomic qua `.tmp`); thumbnail tại `bookmarks\thumbnails\<id>.png`.
- **Tối đa 50 bookmark** — vượt thì **evict cái cũ nhất** (xóa kèm thumbnail + named range).
- Không có full-text search (chỉ lọc theo workbook).

---

## 7. Tab Workspaces — Lưu & khôi phục bộ workbook

- **Workspace** = tập hợp có tên các workbook (Name + FullPath), lưu `workspaces.json`.
- **Tạo** (dialog Save): nhập tên (≤ 100 ký tự) + tích workbook đang mở (chỉ workbook đã lưu file).
- **Mở**: re-open mọi file path đã lưu (bỏ qua file đã mở; cảnh báo file không tìm thấy).
- **Phát hiện & gợi ý phiên bản mới** (`WorkbookVersionFamilyResolver`):
  - Tách *version token*: **semantic** (`v1.2.3`), **year** (`2024`), **date** (`20240101`); gom workbook cùng "family" (thư mục + tên gốc + đuôi), quét tìm bản mới hơn.
  - Khi mở workspace có thay đổi → **WorkspaceOpenReviewDialog**: *Apply all suggested changes & open* / *Keep current & open* / *Cancel*.
  - Trạng thái: Update available / Replacement available / Missing / Ambiguous / Pinned version (cố ý nhiều version — không gợi ý) / Scan error...
- **Chỉnh sửa** (pane chi tiết): đổi tên, tích/bỏ workbook, badge trạng thái từng file, *Use newer version*, *Add newer version*, *Open*, *Reveal in File Explorer*, *Close workspace workbooks*.
- **Xóa** (có xác nhận). Truy cập từ tab Workspaces hoặc dialog độc lập **WorkspacesManagerDialog**. Tab ẩn/hiện được (`ShowWorkspacesTab`).

---

## 8. Công cụ trên Ribbon (tab "XL Hub")

| Nhóm | Nút | Hành động |
|------|-----|-----------|
| Panel | **Hub Panel** (toggle) | Bật/tắt pane chính |
| Tools | **Go To** | Mở dialog Go To |
| Tools | **Fit Shape Text** | Mở rộng shape để hiện hết chữ |
| Tools | **Pin Bookmark** | Capture visual bookmark từ vùng đang chọn |
| Tools | **Workspaces** | Mở WorkspacesManagerDialog |
| Config | **Settings** | Mở cửa sổ cấu hình |
| Config | **About** | Hiển thị version & tác giả |
| *Menu chuột phải ô* | **Copy QA reference** | Chép tham chiếu vị trí đang chọn (ẩn/hiện theo `ShowCopyQaReference`) |

### 8.1. Go To
- Phím tắt mặc định **Ctrl+G**. Định dạng: số dòng (`120`), `dòng:cột` (`120:5`), A1 (`C120`, `$C$120`), kèm sheet (`Sheet2!C120`, `'Sheet 2'!120:5`). Validate giới hạn Excel, báo lỗi inline.

### 8.2. Fit Shape Text
- Phím tắt mặc định **Ctrl+Alt+F**, có hộp xác nhận. Quét mọi shape (đệ quy group) có text tràn:
  1. **Ưu tiên nới rộng chiều rộng** (tạm tắt WordWrap), không vượt mép phải vùng nhìn của cửa sổ.
  2. **Fallback nới chiều cao** nếu vẫn tràn.
- Có **Undo** (custom command `XLHUB_UNDO_FIT_SHAPE_TEXT`). Báo cáo: số shape quét / nới rộng / fallback height / bỏ qua / lỗi (tối đa 8 chi tiết lỗi).

### 8.3. Copy QA reference
- Trong menu chuột phải ô (chèn trước "Cut"). Chép câu **tiếng Việt** mô tả vị trí: `Ở sheet [TênSheet], line X` (1 dòng) hoặc `line X~Y` (nhiều dòng). Dùng cho báo cáo/comment QA.
- Là mục **tĩnh** trong menu (không dùng `getVisible`), nên hiển thị ổn định trên mọi phiên bản Office (kể cả Office 2016). Bật/tắt qua `ShowCopyQaReference` được áp dụng khi **mở lại Excel** (mục được thêm/bỏ lúc dựng Ribbon trong `GetCustomUI`).

### 8.4. About
- Hiển thị tên, mô tả, **Version** (đọc từ assembly), **Author** (`ducdt1298`).

---

## 9. Settings — Cấu hình

Cửa sổ Settings (sidebar):
1. **Tabs** — bật/tắt tab: Navigator & Search luôn bật (khóa); Bookmarks, Workspaces tùy chọn.
2. **Navigator** — *Monitor view* (All / Group by monitor / This monitor only) và *Sync behavior* (Break sync pair / Close the other too).
3. **Bookmarks** — *Thumbnail size* (None/Small/Medium/Large) và *Track cell position* (named range bám ô).
4. **Panel** — *Panel position* (Same for all monitors / Per-monitor) và *Independent panel visibility per monitor*.
5. **Performance** — *Show performance monitor*, *Show minimap*, *Monitor interval* (1/2/5/10/30/60 s).
6. **Keyboard** — gán lại 9 phím tắt; mỗi phím có Reset; tự kiểm tra **trùng phím** và chặn lưu nếu trùng.
7. **Tools** — *Show "Copy QA reference" in cell menu*.

---

## 10. Phím tắt (cấu hình được)

Bắt qua hook `WH_KEYBOARD` (thread-local) trên luồng chính Excel — chỉ hoạt động khi Excel có focus; **tự tạm dừng** khi mở dialog. Lưu trong `pane-state.ini`. Mặc định (đọc trực tiếp từ code):

| Phím mặc định | Hành động |
|---------------|-----------|
| **Alt+H** | Bật/tắt Hub Panel |
| **Alt+N** | Mở tab Navigator |
| **Alt+F** | Mở tab Search |
| **Ctrl+G** | Mở dialog Go To |
| **Ctrl+Shift+B** | Pin visual bookmark (capture vùng chọn) |
| **Ctrl+Alt+F** | Fit Shape Text |
| **Alt+2** | Workbook kế tiếp |
| **Alt+1** | Workbook trước |
| **Alt+`** | Workbook đã ghép cặp (linked) |

---

## 11. Bảng tổng hợp nhanh tính năng

| Nhóm | Tính năng |
|------|-----------|
| **Hub Panel** | CTP mỗi cửa sổ; dock trái/phải; width nhớ được; khôi phục khi mở lại |
| **Đa cửa sổ** | Pane riêng theo HWND; đồng bộ dock/width/tab/visibility |
| **Đa màn hình** | Dock & visibility theo từng màn hình; workbook grouping theo monitor |
| **Minimap** | CTP phải kiểu VS Code; vẽ màu thật + shape + ảnh; click/drag scroll Y; viewport band; resize + nhớ width |
| **Performance** | Thanh RAM/CPU Excel ở đáy pane, chu kỳ cấu hình, đổi màu theo tải |
| **Navigator – Workbook** | Switch, close (theo sync policy), kéo-thả, copy name/path, reveal in Explorer, save workspace |
| **Navigator – Sheet** | Switch, rename inline (validate), kéo-thả, delete, duplicate, hiện sheet ẩn |
| **Sync groups** | Ghép cặp 2 workbook, badge màu, linked-workbook shortcut, close policy |
| **Search** | Real-time (200ms), scope sheet/workbook, accent-insensitive (VN), match case, highlight, replace selected/all, block 4096 ô + cancel |
| **Bookmarks** | Capture thumbnail vùng chọn, track ô qua named range, go-to (resolve version-family), rename/delete/reorder, lọc theo workbook, cap 50 |
| **Workspaces** | Lưu/mở bộ workbook, gợi ý version mới (semantic/year/date), review dialog, pinned versions, mở/đóng từng file |
| **Go To** | row / row:col / A1 / Sheet!A1 / Sheet!row:col |
| **Fit Shape Text** | Nới shape (width ưu tiên, height fallback) + undo + báo cáo |
| **Copy QA reference** | Chép "Ở sheet [..], line X(~Y)" vào clipboard (menu chuột phải) |
| **Settings** | Tabs / Navigator / Bookmarks / Panel / Performance / Keyboard / Tools |
| **Phím tắt** | 9 phím cấu hình được (hook WH_KEYBOARD, suspend khi mở dialog) |
| **About** | Version + author |

---

*Tài liệu trích xuất từ source code phiên bản 1.10.0 (working tree sạch, đã commit tới `feat: Add right-docked sheet minimap`). Tab "Notes" markdown cũ đã bị thay thế hoàn toàn bằng Visual Bookmarks.*

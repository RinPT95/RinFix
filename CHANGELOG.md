# Lịch sử phiên bản — RinFix Office Suite

## v3.1.1 (21/12/2026)
- **Khắc phục triệt để lỗi lưu tệp `.dotm`/`.xlam` tại bước `[2.5]` (`out of memory or disk space` / `Document not saved`):**
  - Tách toàn bộ bảng ánh xạ chuỗi Unicode/TCVN3/VNI dài vượt `1,023` ký tự/dòng thành các dòng ghép ngắn gọn (`<= 210` ký tự/dòng) trên cả Word và Excel.
  - Xóa bỏ 100% cú pháp nén 1 dòng dùng dấu `:` (`Public Sub ...: ...: End Sub`, `For/Do ...: Next/Loop`, `Else If` 1 dòng), chuẩn hóa toàn bộ sang cú pháp VBA đa dòng chuẩn mực.
  - Chuyển các callback Ribbon mới vào đúng module chuyên biệt, giữ nguyên `modRinWordFix.bas` & `modRinExcelFix.bas` ở kích thước gọn chuẩn `v2.0.2`.
  - Ưu tiên thư mục biên dịch `%LOCALAPPDATA%\RinFix_*_BuildTmp` (toàn quyền người dùng, ngoài OneDrive) kèm kiểm tra dung lượng trống ổ đĩa trước khi biên dịch.
- **Hệ thống Khóa Tự Động (`LOCK_MANIFEST.json` + `tools/verify_and_lock.py`):**
  - Tự động niêm phong `SHA-256` toàn bộ các module đã hoàn thiện; tích hợp vào `PUSH_TO_GITHUB_1CLICK.bat` và GitHub Actions CI để chặn tuyệt đối mọi lỗi hồi quy, dòng > 450 ký tự hoặc cú pháp VBA lỗi.

## v3.1.0 (21/12/2026)
- **Tích hợp 100% Native VBA bên trong Add-in (0 tệp `.ps1` rời, 0 cửa sổ đen):**
  - Chuyển toàn bộ **Tự động thiết lập chuẩn Office** (A4, Times New Roman 14, giãn dòng 1.15, lề 3-2-2-2 cm, tắt gạch chân đỏ, Excel Font 14, tắt Protected View & Start Screen) và **Dọn Macro hàng loạt (`.DOCM → .DOCX` & `.XLSM → .XLSX`)** vào chạy trực tiếp trong `RinWordFix.dotm` & `RinExcelFix.xlam`.
  - Hỗ trợ chép riêng tệp `.dotm` / `.xlam` sang bất kỳ máy tính nào khác là dùng đủ 100% tính năng, không cần cài kèm tệp ngoài.
- **Tối giản Menu bộ cài đặt:** Gỡ bỏ mục `[5]` và `[6]` khỏi `CAI_DAT_TRON_BO_WORD_EXCEL.bat` (chỉ giữ gọn `[1]–[4]` cài đặt & gỡ sạch).

## v3.0.0 (21/12/2026)
- **Word Add-in (`RinWord Fix v3.0.0` — Kiến trúc đa module):**
  - Tiện ích văn bản Tiếng Việt: **Uni Change Case** (4 kiểu HOA/thường 134 ký tự VN), **Chuyển Mã Font** (TCVN3 ↔ Unicode ↔ VNI-Windows single-pass chống mất dấu), **Đọc Số VND** chuẩn kế toán tới hàng nghìn tỷ, **Chèn Ngày Tháng** chuẩn NĐ30 (`Đồng Nai, ngày...`).
  - **Thiết Lập Hệ Thống Office:** Chuẩn hóa A4, Times New Roman 14, giãn dòng 1.15, lề 3-2-2-2 cm, tắt kiểm tra chính tả/gạch chân đỏ (Word & PowerPoint), Excel font mặc định Times 14, tắt Protected View & Start Screen.
  - **Deep Scan Word (`.DOCM → .DOCX`):** Quét thư mục con, sao lưu `BACKUP\*.docm.BAK`, xóa sạch VBA, ActiveX, CustomUI chuyển sang `.DOCX`.
- **Excel Add-in (`RinExcel Fix v3.0.0` — Kiến trúc đa module):**
  - **Chuẩn Hóa Trang In** kèm dropdown **Hướng giấy**, **Lề giấy**, nút **Hoàn tác** snapshot & checkbox **Hiện ở tab Home** (bật/tắt động nhóm `RinFix Nhanh` trên tab Home).
  - **Tiện ích văn bản:** Tách–Ghép họ tên (2/3 cột), Xóa hàng trắng, Tô màu xen kẽ, Chuyển Font bảo vệ công thức, Đổi Hoa–thường VN, **Sắp xếp Tiếng Việt chuẩn** (A→Z, Z→A, theo Tên người).
  - **Tiện ích số & ô tính:** Chỉ số trên/dưới, **Đọc số VND** (`=DocSoVND(A1)`), Ẩn giá trị (`;;;`), Ẩn số 0, Ô trùng nhau, Lọc dữ liệu, Lọc theo màu (`DisplayFormat`), Cộng theo màu (`=CongTheoMau`, `=DemTheoMau`), Cộng theo định dạng (`=CongTheoDinhDang`), Đánh dấu dòng/cột, Định dạng nhanh.
  - **Tiện ích WorkBooks & In ấn:** Lưu và đóng, Tự động lưu (`OnTime` 5p/10p), Xóa Style cứng đầu, Ẩn/Hiện Sheet (`VeryHidden`), Tiện ích Names, In vùng chọn, In trang chẵn/lẻ, Xuất PDF & **Deep Scan Excel (`.XLSM → .XLSX`)**.
- **Bảo toàn `[LOCKED & SIGNED]`:** Giữ nguyên 100% lõi xử lý bảng biểu Word & tách dòng tràn trang Excel từ `v2.0.2`.

## v2.0.2 (21/12/2026)
- **Cập nhật Trang chủ chính thức:** Đồng bộ toàn bộ liên kết trang chủ sang **`https://rinpt95.github.io/app/`** trong hộp thoại Bản quyền, Kiểm tra Cập nhật, Hướng dẫn, Ribbon tooltips, trình cài đặt và README trên cả **RinWord Fix** và **RinExcel Fix**.
- **Đồng bộ phiên bản Single Source of Truth (`v2.0.2`):** Cập nhật `APP_VERSION = "2.0.2"`, tiêu đề hộp thoại Đánh Số Trang tự lấy động từ `APP_VERSION`, đồng thời bổ sung dự phòng kiểm tra cập nhật tự động qua GitHub Releases (`RinPT95/RinFix`) nếu tệp `apps.json` chưa phản hồi.

## v2.0.1 (21/12/2026)
- **Sửa lỗi trình điều phối cài đặt (`tools/suite_manager.ps1`):** Khắc phục triệt để bẫy PowerShell 5.1 pipeline capture (`if (@(0)) = $false`) khiến log bị ẩn và bảng tổng kết báo sai `THAT BAI` trên cả Word & Excel; chuyển sang chạy trực tiếp trong cùng phiên PowerShell (hiển thị 100% log màu và câu hỏi `Y/N` trực tiếp, hoạt động mượt cả trong đường dẫn có dấu Tiếng Việt & OneDrive) kèm xác minh 2 lớp (ExitCode + kiểm tra trực tiếp tệp `.dotm`/`.xlam`).
- **Gia cố trình cài đặt & gỡ sạch:** Bổ sung `On Error Resume Next` cục bộ trong `Sub AddCtrl` (Word & Excel), đọc trực tiếp `%APPDATA%` trong `register_excel_addin.vbs` (hỗ trợ tên User Windows có dấu Tiếng Việt), và tự động dọn khóa Registry `OPEN*` khi người dùng chọn sao lưu Add-in Excel cũ sang `Backup_OldAddIns\`.
- **Giữ nguyên `[LOCKED & SIGNED]`:** Toàn bộ 6 tệp lõi VBA/Form/Ribbon XML của Word & Excel giữ nguyên 100% SHA-256.

## v2.0.0 (21/12/2026)
- **Hợp nhất trọn bộ Word + Excel:** Đóng gói 1 bộ cài đặt duy nhất **`RinFix_Office_Suite_v2.0.0`** kèm Menu điều khiển 1-Click (`CAI_DAT_TRON_BO_WORD_EXCEL.bat`) và nút **Gỡ Bỏ Sạch Bản Cũ** (`GO_BO_SACH_BAN_CU.bat`).
- **Khắc phục triệt để COM Error 438 (`[LOI 2.4b]`):** Chuyển 100% thiết lập thuộc tính UserForm (`.Default`, `.Cancel`, `.GroupName`, `.Style`, `.Font`, `.Caption`, `.Value`, `.Text`, `SetBounds`) vào VBA `UserForm_Initialize()`, VBScript COM chỉ tạo control + tọa độ `L/T/W/H`.
- **Khắc phục triệt để `Run-time error '13': Type mismatch`:** Gia cố `Unesc` bằng `IsValidHex4`, so sánh phiên bản bằng `CompareVersions` (0% `CDbl`), dùng `Dim ctrl As Object` (0% `MSForms.Control`).
- **Đồng bộ tính năng trên cả Word & Excel:** Bổ sung hộp thoại **Đánh Số Trang chuẩn NĐ30** (Unicode + High-DPI), **Cập Nhật trực tuyến** và **Bản Quyền** cho cả hai ứng dụng.
- **Gỡ sạch bản cũ thông minh:** Tự dọn Registry `OPEN*` + đánh số lại liên tục, xóa `Resiliency\StartupItems`/`DisabledItems`, hỏi xác nhận sao lưu Add-in lạ vào `Backup_OldAddIns\`.
- **Giữ nguyên `[LOCKED & SIGNED]`:** Toàn bộ lõi xử lý bảng biểu Word `v1.1.0` & căn ô/ô gộp/tách dòng tràn trang Excel `v1.1.0`.

## v1.1.0 (21/12/2026)
- Word: Hỗ trợ 100% ô gộp dọc, tự tính tỷ lệ `%` cột cho bảng copy từ Excel, tạm tắt `Track Changes`, bảo vệ bảng chữ ký không viền.
- Excel: Chống lỗi công thức `1004` khi tách dòng có dấu `-`/`+`, xử lý `Null Font` trên ô Rich Text, chống lỗi `Error 9` trên `HPageBreaks`, cập nhật động `PrintArea`.

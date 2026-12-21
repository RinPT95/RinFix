# Lịch sử phiên bản — RinFix Office Suite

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

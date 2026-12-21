# RinFix Office Suite v2.0.2 — Bộ Add-in Trọn Bộ Microsoft Word & Excel

[![Version](https://img.shields.io/badge/version-v2.0.2-blue.svg)](https://github.com/RinPT95/RinFix/releases/latest)
[![Platform](https://img.shields.io/badge/Microsoft%20Office-2010%20--%20365%20(32%2F64--bit)-2B579A.svg)](#cài-đặt-nhanh-1-click)
[![License](https://img.shields.io/badge/copyright-Ti%E1%BA%BFn%20Ph%E1%BA%A1m-green.svg)](https://rinpt95.github.io/app/)

**RinFix Office Suite** là bộ cài đặt hợp nhất **2 Add-in chuyên dụng cho Microsoft Word (`RinWord Fix`) và Microsoft Excel (`RinExcel Fix`)**, kèm sẵn công cụ **Gỡ Bỏ Sạch Bản Cũ** (dọn sạch tệp `.dotm`/`.xlam`, Registry `OPEN*`, cờ `Safe Mode` và sao lưu an toàn Add-in xung đột).

---

## Tính năng nổi bật (v2.0.2)

### 1. Microsoft Word — Tab `RinWord Fix` (14 nút)
- **Fix Toàn Bộ Bảng (1-Click):** Tắt bảng trôi (`WrapAroundText`), mở khóa chảy đều dòng dài qua trang (hỗ trợ cả **ô gộp dọc**), ép bảng vừa khít **100% bề rộng khổ giấy** (kể cả bảng copy từ Excel), tự động lặp dòng tiêu đề, căn chữ thông minh bảo toàn in đậm/nghiêng, dọn dòng trống đầu/cuối ô, sửa lỗi gạch đầu dòng kép (`-   -`), kẻ đủ viền và tự giữ nguyên bảng chữ ký không viền.
- **Bảng Đánh Số Trang chuẩn NĐ30:** Hộp thoại chuẩn Unicode & High-DPI (`Segoe UI`, 20 control, không lỗi `Error 438`, không lỗi `Type mismatch`, không cắt khung). Chọn Đầu/Cuối trang, Trái/Giữa/Phải, 4 định dạng (`1, 2, 3...`, `Trang 1...`, `Trang 1 / N`, `- 1 -`), Times New Roman `12/13/14pt`, ẩn Trang 1 chuẩn Nghị định 30/2020/NĐ-CP và nút Xóa Số Trang.
- **Kiểm tra Cập Nhật & Bản Quyền:** Kiểm tra bản mới từ [rinpt95.github.io/app/](https://rinpt95.github.io/app/), hoàn tác trọn gói bằng **`Ctrl + Z`**.

### 2. Microsoft Excel — Tab `RinExcel Fix` (13 nút)
- **Fix Toàn Bộ (1-Click — `Ctrl + Shift + F`):** Tự tạo bản sao `_InAn` bảo toàn công thức gốc; căn giữa / dàn chữ đều (`Justify`); tự khớp chiều cao cho cả **ô gộp (`MergeCells`)** & chữ trộn đậm/thường; ép vừa **1 trang ngang** (hết nhảy cột); tự tách dòng quá dài tràn trang nối tiếp sang trang kế; dàn đều khoảng trống mọi trang in.
- **Bảng Đánh Số Trang In chuẩn NĐ30:** Thiết lập số trang đầu/cuối trang in (Times New Roman `12/13/14pt`, ẩn trang 1, áp dụng 1 sheet hoặc toàn bộ Workbook).
- **Kiểm tra Cập Nhật & Bản Quyền:** Đồng bộ hoàn toàn cùng bộ công cụ Word.

### 3. Công cụ Gỡ Bỏ Sạch Bản Cũ (`GO_BO_SACH_BAN_CU.bat`)
- Đóng êm dịu Word & Excel (không kích hoạt hộp thoại Safe Mode).
- Xóa sạch mọi bản `RinWordFix*.dotm` & `RinExcelFix*.xlam`, dọn khóa tạm `~$*`, dọn Registry `OPEN*` & `Add-in Manager` (tự đánh số lại `OPEN/OPEN1...` liên tục để không làm hỏng các Add-in khác), dọn `Resiliency\StartupItems` & `DisabledItems`.
- Tự phát hiện Add-in lạ khác tên trong thư mục nạp và hỏi xác nhận `Y/N` để di chuyển an toàn vào `Backup_OldAddIns\` (có thể hoàn tác 100%).

---

## Cài đặt nhanh 1-Click

1. Tải gói **`RinFix_Office_Suite_v2.0.2.zip`** tại mục [Releases](https://github.com/RinPT95/RinFix/releases/latest) hoặc trên [rinpt95.github.io/app/](https://rinpt95.github.io/app/).
2. Giải nén toàn bộ tệp ZIP vào một thư mục trên máy tính (chạy tốt kể cả trong thư mục có dấu Tiếng Việt hoặc OneDrive).
3. Lưu và đóng tất cả cửa sổ Microsoft Word & Excel đang mở.
4. Nháy đúp chuột trái vào **`CAI_DAT_TRON_BO_WORD_EXCEL.bat`** (chạy bằng quyền người dùng thường, không cần Run as administrator) → nhấn **Enter** chọn `[1]` để tự động gỡ sạch bản cũ và cài đặt trọn bộ cả Word & Excel.
5. Mở lại Microsoft Word và Excel — Tab **`RinWord Fix`** và **`RinExcel Fix`** sẽ tự động xuất hiện trên thanh Ribbon.

---

**Bản quyền:** Copyright © Tiến Phạm — Ban Quản lý dự án đầu tư xây dựng công trình Nông nghiệp TP. Đồng Nai  
**Trang chủ:** [https://rinpt95.github.io/app/](https://rinpt95.github.io/app/) · **Facebook:** [https://www.facebook.com/rinnpham.81/](https://www.facebook.com/rinnpham.81/)

# RinFix Suite v2.0.0 — Bộ Add-in Chuẩn Hóa Bảng Biểu, Phông Chữ & Dàn Trang (Word & Excel)

**Bản quyền:** `© Tiến Phạm - BQLDA ĐTXD Công trình Nông nghiệp TP Đồng Nai`  
**Phiên bản:** `2.0.0` (Hỗ trợ Microsoft Office 2010 – 2021 & Microsoft 365, 32-bit & 64-bit)

---

## 1. Tính năng nổi bật trong v2.0.0

- **Đồng bộ mặc định Font `Times New Roman`:** Tự động đặt phông mặc định cho tài liệu mới và kiểm tra mọi tệp Word/Excel mở lên (kể cả tệp tải từ Internet sau khi thoát *Protected View*), hiển thị bảng hỏi xác nhận đồng bộ sang `Times New Roman` mà giữ nguyên 100% cỡ chữ, in đậm/nghiêng, màu sắc, công thức Excel và công thức Toán `OMath`.
- **RinWord Fix v2.0 (`RinWordFix.dotm`):**
  - **Đã gỡ bỏ tự canh chỉnh lề:** Bảo toàn 100% lề trang và căn lề văn bản gốc của người soạn thảo.
  - **Fix chuẩn tràn đều nội dung trong trang, ô, khung & cột:** Xử lý mượt vùng đang bôi đen hoặc toàn tài liệu (kể cả bảng lồng nhau, `Frame`/`TextBox`, trang nhiều cột), tăng tốc xử lý gấp 10–100 lần.
- **RinExcel Fix v2.0 (`RinExcelFix.xlam`):**
  - **Tự động thêm dòng khi cấu hình thiết bị quá dài:** Tự tách các ô vượt trần chiều cao `409pt` của Excel hoặc tràn qua ngắt trang sang các dòng phụ nối tiếp liền viền, giữ trống cột số liệu ở dòng phụ để **không làm sai hàm `SUM`**.
  - **Tự dàn đều kín trong 1 trang:** Tính chính xác tỷ lệ thu phóng thực tế của `FitToPagesWide = 1` và phân bổ chiều cao dòng cân đối không dư khoảng trống.
- **Kiểm tra Chính tả & Ngữ pháp Tiếng Việt (Word & Excel):** Hiển thị bảng nhỏ nổi (`Modeless`) có nút mũi tên **`◀ Từ trước` / `Từ tiếp ▶`** nhảy tới từng từ/ô nghi lỗi để sửa thủ công.
- **Chuẩn hóa Hình ảnh trong ô/cột (Word & Excel):** Quét toàn bộ hình ảnh trong bảng, khóa cứng tỷ lệ gốc (`LockAspectRatio`) không móp méo và căn gọn đẹp chính giữa khung ô.
- **Đánh dấu số trang chuyên sâu (Word & Excel):** Tuỳ chọn riêng **Trên/Dưới trang**, **Trái/Giữa/Phải**, chọn **bắt đầu đánh dấu từ trang thứ `K` trở đi**, và tuỳ chọn cá nhân **Cho hiện / Không hiện ở các trang cụ thể** (`VD: 1, 2, 5, 8-10`).
- **Tự động liên kết & cập nhật trực tiếp từ GitHub:** Nút **`Cập Nhật Tool`** ngay trên thanh Ribbon tự kiểm tra và nâng cấp từ GitHub Releases mà không tạo bản trùng lặp.

---

## 2. Hướng dẫn cài đặt 1-Click trên Windows

1. Tải và giải nén toàn bộ gói `RinFix_Suite_Setup.zip` ra một thư mục.
2. Lưu tài liệu và đóng các cửa sổ **Microsoft Word** và **Microsoft Excel** đang mở.
3. Nháy đúp chuột vào **`CAI_DAT_RINFIX_1CLICK.bat`** (chạy trực tiếp bằng quyền người dùng thường, không cần Run as Administrator).
4. Mở lại Word & Excel để sử dụng trên Tab **`RinWord Fix`** và Tab **`RinExcel Fix`**.

---

## 3. Chạy Cổng Web HTTP & Tự kiểm thử (`--selftest`)

```bash
# Chạy bộ kiểm thử tự động toàn diện (12 hạng mục kiểm toán)
python3 tests/selftest_rinfix.py --selftest

# Khởi chạy Cổng phân phối & Kiểm tra chính tả trực tuyến qua HTTP
python3 server/app.py
```

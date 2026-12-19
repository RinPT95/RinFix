# LỊCH SỬ CẬP NHẬT (CHANGELOG) — RINFIX SUITE

## [2.0.0] - 2026-12-19
- **Phông chữ mặc định:** Mặc định `Times New Roman` cho toàn bộ Word & Excel mỗi khi mở tệp (kể cả tệp tải về), kèm hộp thoại hỏi xác nhận đồng bộ.
- **RinWord Fix:** Gỡ bỏ tính năng tự canh chỉnh lề; viết lại lõi Fix tràn đều nội dung trong trang, ô, khung và cột với tốc độ tăng gấp 10–100 lần.
- **RinExcel Fix:** Tự động thêm dòng phụ liền viền khi nội dung/cấu hình thiết bị quá dài (vượt giới hạn 409pt hoặc tràn trang) mà không làm sai công thức `SUM`; tự dàn đều kín trong 1 trang không dư khoảng trống.
- **Chính tả Tiếng Việt:** Thêm bảng nhỏ nổi kiểm tra lỗi chính tả & ngữ pháp Tiếng Việt cho cả Word và Excel, tích hợp mũi tên `◀` / `▶` nhảy tới từng từ lỗi để sửa thủ công.
- **Chuẩn hóa Hình ảnh:** Quét và căn gọn toàn bộ ảnh nằm vừa khít chính giữa khung ô/cột trong Word & Excel, khóa tỷ lệ gốc chống móp méo.
- **Đánh dấu số trang chuyên sâu:** Tuỳ chọn riêng Trên/Dưới, Trái/Giữa/Phải, bắt đầu đánh dấu từ trang bất kỳ và cá nhân hóa Hiện/Ẩn ở từng trang cụ thể cho cả Word và Excel.
- **Hệ thống & Đóng gói:** Đóng gói Cổng phân phối Web HTTP, tích hợp Auto-Update trực tiếp từ GitHub Releases và cập nhật bản quyền `© Tiến Phạm - BQLDA ĐTXD Công trình Nông nghiệp TP Đồng Nai`.

## [1.1.0] - Phiên bản nền tảng
- Phát hành bộ Add-in tách riêng `RinExcel Fix` (`.xlam`) và `RinWord Fix` (`.dotm`) xử lý bảng biểu cơ bản và biên dịch qua VBScript COM.

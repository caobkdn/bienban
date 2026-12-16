# Kỹ thuật SUG

Ứng dụng quản lý bảo hành, bảo trì và kho vật tư của bộ phận Kỹ thuật SUG. Chụp ảnh hiện trường có đóng dấu ngày giờ, vị trí, thiết bị; xuất 9 loại phiếu theo quy trình bảo trì
(kiểm tra, khối lượng, đề xuất, kế hoạch dự toán, nhật ký, nghiệm thu, bảo hành, danh mục hồ sơ) và gửi lên
sổ đăng ký trên Google Drive.

- `index.html`: toàn bộ trang
- `manifest.webmanifest`, `bieu-tuong-*.png`: tên và biểu tượng khi thêm vào màn hình chính
- `config.js`: địa chỉ nơi nhận phiếu và mã đăng nhập Google
- `apps-script/Code.gs`: mã dán vào Apps Script của Google Sheet
- `HUONG-DAN.md`: hướng dẫn cài đặt từng bước

Dữ liệu (ảnh, PDF, sổ đăng ký) không lưu trong kho này.

# Hướng dẫn cài đặt: Ảnh hiện trường ra biên bản + Sổ đăng ký trên Google

Làm một lần, khoảng 30 phút. Đăng nhập Google bằng **sugbqltn@gmail.com** cho Bước A và Bước B.

Kết quả sau khi xong:

- Nhân viên mở một đường dẫn trên điện thoại, đăng nhập Google, chụp ảnh, chọn phiếu, bấm **Lưu và gửi lên sổ đăng ký**.
- Sổ tự cấp số phiếu (ví dụ `015/BB-KT/2026`), lưu PDF vào Drive theo **năm / loại phiếu**, ghi một dòng vào sổ.

---

## Bước A. Tạo sổ đăng ký và nơi nhận phiếu (Google Sheets + Apps Script)

1. Mở https://sheets.new, đặt tên tệp: **SỔ ĐĂNG KÝ BIÊN BẢN SUG**.
2. Vào **Tiện ích mở rộng → Apps Script**.
3. Xóa đoạn mã mẫu có sẵn, dán toàn bộ nội dung tệp `apps-script/Code.gs` trong kho GitHub này. Bấm biểu tượng **Lưu**.
4. Ở thanh trên, chọn hàm **setup**, bấm **Chạy**.
   - Google hỏi cấp quyền: chọn tài khoản sugbqltn@gmail.com.
   - Nếu hiện "Google chưa xác minh ứng dụng này": đây là mã do chính anh dán vào, bấm **Nâng cao → Đi tới … → Cho phép**.
   - Chạy xong, Sheet có 4 trang: **Phiếu, Nhân viên, Danh mục, Cấu hình**. Drive có thư mục **HỒ SƠ BIÊN BẢN SUG**.
5. Bấm **Triển khai → Tùy chọn triển khai mới**:
   - Loại: **Ứng dụng web**
   - Thực thi với tư cách: **Tôi (sugbqltn@gmail.com)**
   - Ai có quyền truy cập: **Bất kỳ ai**
   - Bấm **Triển khai**, chép **địa chỉ ứng dụng web** (kết thúc bằng `/exec`).

> "Bất kỳ ai" chỉ có nghĩa là trang gọi tới được. Mỗi lần gửi, mã sẽ kiểm tra đăng nhập Google và email phải có trong trang **Nhân viên**, nếu không sẽ từ chối.

## Bước B. Tạo mã đăng nhập Google (Google Cloud, miễn phí)

1. Mở https://console.cloud.google.com, tạo dự án mới tên **SUG Bien Ban**.
2. Vào **API và dịch vụ → Màn hình đồng ý OAuth** (có nơi ghi là *Google Auth Platform*):
   - Tên ứng dụng: *Biên bản SUG*, email hỗ trợ: sugbqltn@gmail.com.
   - Đối tượng: **Bên ngoài (External)**.
   - Bấm **Xuất bản ứng dụng (Publish app)**. Trang chỉ xin tên và email nên không cần Google duyệt. Nếu để chế độ *Thử nghiệm*, phải thêm từng email nhân viên vào danh sách người thử.
3. Vào **Thông tin xác thực → Tạo thông tin xác thực → Mã ứng dụng khách OAuth**:
   - Loại ứng dụng: **Ứng dụng web**
   - Nguồn JavaScript được ủy quyền: `https://caobkdn.github.io`
   - Bấm **Tạo**, chép **Mã ứng dụng khách (Client ID)**, dạng `....apps.googleusercontent.com`.
4. Quay lại Sheet, trang **Cấu hình**, dán Client ID vào ô giá trị của dòng **CLIENT_ID**.

## Bước C. Điền cấu hình và bật trang trên GitHub

1. Trong kho GitHub này, mở tệp `config.js`, bấm biểu tượng bút chì để sửa, điền:
   - `API`: địa chỉ `/exec` ở Bước A
   - `CLIENT_ID`: mã ở Bước B
   Bấm **Commit changes**.
2. Vào **Settings → Pages**: Source chọn **Deploy from a branch**, nhánh **main**, thư mục **/ (root)**, bấm **Save**.
3. Sau 1–2 phút, trang chạy tại: `https://caobkdn.github.io/<tên kho>/`

## Bước D. Cấp quyền và giao cho nhân viên

1. Trong Sheet, trang **Nhân viên**, mỗi người một dòng: Email Gmail, Họ tên, Chức vụ, Quyền (*Nhân viên* hoặc *Quản lý*), Hoạt động (*Có*).
   - Nhân viên nghỉ việc: đổi **Hoạt động** thành *Không*. Không xóa dòng, để sổ còn tra được ai đã lập phiếu nào.
2. Trang **Danh mục**: điền tòa, hạng mục, nhà thầu. Trên điện thoại sẽ hiện thành danh sách chọn sẵn.
3. Gửi đường dẫn cho nhân viên. Trên điện thoại: mở bằng Chrome hoặc Safari → **Thêm vào màn hình chính**.

---

## Dùng hằng ngày

| Việc | Ai làm | Ở đâu |
|---|---|---|
| Chụp ảnh, lập phiếu, bấm gửi | Nhân viên | Điện thoại |
| Đổi trạng thái phiếu (Đã gửi, Đã ký duyệt, Hoàn thành) | Trưởng BQL | Sheet, cột Trạng thái |
| Lọc phiếu theo loại, tòa, tháng, người lập | Trưởng BQL | Sheet, Dữ liệu → Tạo chế độ xem bộ lọc |
| Gom phiếu theo công việc (khi cần) | Trưởng BQL | Điền cột **Mã hồ sơ**, rồi trong Apps Script chạy hàm **gomTheoMaHoSo** |

## Khi sửa mã Apps Script

Sửa xong phải **Triển khai → Quản lý các bản triển khai → sửa (bút chì) → Phiên bản: Mới → Triển khai**. Địa chỉ `/exec` giữ nguyên, không phải sửa `config.js`.

## Lưu ý

- Dữ liệu (PDF, sổ) nằm trên Google của **sugbqltn@gmail.com**, không nằm trên GitHub. GitHub chỉ chứa mã của trang.
- Dung lượng miễn phí của Gmail dùng chung cho Gmail, Drive và Ảnh. Mỗi phiếu PDF khoảng 0,3–3 MB.
- Chữ ký mẫu vẫn chỉ lưu trên từng điện thoại, không gửi lên Google.
- Thư mục HỒ SƠ BIÊN BẢN SUG không chia sẻ bằng đường dẫn công khai, vì ảnh có thể chụp trong căn hộ cư dân.

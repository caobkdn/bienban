# Hướng dẫn cài đặt: ứng dụng Kỹ thuật SUG + Sổ đăng ký trên Google

Làm một lần, khoảng 30 phút. Đăng nhập Google bằng **sugbqltn@gmail.com** cho Bước A và Bước B.

Kết quả sau khi xong:

- Nhân viên mở một đường dẫn trên điện thoại, đăng nhập Google, chọn phiếu, chụp ảnh và ghi, bấm **Gửi phiếu**.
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

1. Trong Sheet, trang **Nhân viên**, mỗi người một dòng: Email Gmail, Họ tên, Chức vụ, Quyền (*Nhân viên*, *Giữ kho* hoặc *Quản lý*), Hoạt động (*Có*).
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

## Theo dõi biên bản và báo Telegram (từ 26/12/2026)

Cài một lần sau khi dán mã mới: chọn hàm **caiTheoDoi**, bấm **Chạy**, rồi triển khai phiên bản mới. Chạy lại nhiều lần không sao.

- Mọi phiếu gửi lên đều báo vào nhóm Telegram đã nối (TELEGRAM_CHAT_ID), kèm tệp PDF.
- Đổi cột **Trạng thái** ở trang Phiếu hoặc Theo dõi bảo hành thì nhóm nhận tin, trang **Nhật ký biên bản** ghi lại.
- Màu trên sổ và biểu tượng Telegram: Đã lập 🔴, Đã gửi 🔵, Đã ký duyệt 🟣, Hoàn thành 🟢, Hủy ⚪. Lỗi bảo hành: Chờ gửi nhà thầu 🔴, Đã gửi nhà thầu 🔵, Đang xử lý 🟠, Mở lại 🟡, Đã đóng 🟢, Hủy ⚪.
- Lỗi bảo hành mới ở trạng thái **Chờ gửi nhà thầu**. Hạn xử lý tính từ lúc bấm **Đã gửi nhà thầu** trên ứng dụng hoặc chọn trên sổ.
- Tin 7:30 nhắc thêm biên bản "Đã gửi" chờ ký quá 3 ngày. Đổi số ngày ở dòng `HAN_CHO_KY` trang Cấu hình.
- Không chèn, xóa hay đổi thứ tự cột trang Phiếu và Theo dõi bảo hành.

## Ba sổ riêng (từ 02/01/2027)

Google chia sẻ theo cả tệp, nên dữ liệu được tách thành ba sổ:

| Sổ | Ai xem | Trang |
|---|---|---|
| Sổ đăng ký (cấu hình) | Chỉ Trưởng BQL | Nhân viên, Cấu hình |
| SỔ PHIẾU KỸ THUẬT SUG | Quyền *Nhân viên*, *Quản lý* | Phiếu, Theo dõi bảo hành, Nhà thầu, Danh mục, Nhật ký biên bản |
| SỔ KHO VẬT TƯ SUG | Quyền *Giữ kho*, *Quản lý* | Kho vật tư, Đề nghị vật tư, Nhật ký kho, Hóa đơn kho, BC kho |

- Tách: chạy hàm **tach3So** một lần. Mã chép, so từng ô rồi mới chuyển; trang cũ được đổi tên "(cũ) …" và ẩn.
- Thêm người: điền đủ dòng ở trang **Nhân viên**. Khi Quyền và Hoạt động = *Có* đã điền, người đó tự được xem đúng sổ (chỉ xem). Đổi Hoạt động thành *Không* thì tự rút quyền xem.
- Nhân viên không tự xuất kho: gửi **Đề nghị vật tư**, người giữ kho xác nhận thì kho mới trừ. Nhập kho chỉ dành cho người giữ kho và Quản lý.
- Kẻ lại cho đẹp: chạy **dinhDang3So** bất cứ lúc nào, không đổi dữ liệu.

## Khi sửa mã Apps Script

Trước khi dán, xem dòng `const SHEET_ID` của mã đang chạy: nếu có mã bảng tính thì giữ lại đúng giá trị đó.

Sửa xong phải **Triển khai → Quản lý các bản triển khai → sửa (bút chì) → Phiên bản: Mới → Triển khai**. Địa chỉ `/exec` giữ nguyên, không phải sửa `config.js`.

## Lưu ý

- Dữ liệu (PDF, sổ) nằm trên Google của **sugbqltn@gmail.com**, không nằm trên GitHub. GitHub chỉ chứa mã của trang.
- Dung lượng miễn phí của Gmail dùng chung cho Gmail, Drive và Ảnh. Mỗi phiếu PDF khoảng 0,3–3 MB.
- Chữ ký mẫu vẫn chỉ lưu trên từng điện thoại, không gửi lên Google.
- Thư mục HỒ SƠ BIÊN BẢN SUG không chia sẻ bằng đường dẫn công khai, vì ảnh có thể chụp trong căn hộ cư dân.

---

## Bước E. Bật mục Kho vật tư

Làm một lần, khoảng 30 phút, bằng tài khoản **sugbqltn@gmail.com**.

### E1. Cập nhật máy chủ

1. Mở sổ đăng ký → **Tiện ích mở rộng → Apps Script**. Chép mã cũ ra một tệp để dành, rồi dán đè toàn bộ `apps-script/Code.gs` mới. Bấm **Lưu**.
2. **Triển khai → Quản lý các bản triển khai → bút chì → Phiên bản: Mới → Triển khai**. Địa chỉ `/exec` giữ nguyên.
3. Mở ứng dụng bằng tài khoản Quản lý → **Kho vật tư → Bật kho**. Sổ có thêm 3 trang: **Kho vật tư, Nhật ký kho, Hóa đơn kho**. Trang **Cấu hình** có thêm các dòng KHO_… và GEMINI_…

### E2. Chuyển danh mục từ sổ cũ

1. Dán đường dẫn sổ kho cũ vào dòng **KHO_SO_CU** của trang Cấu hình.
2. Trong ứng dụng: **Kho vật tư → Quản lý → Chuyển**. Sổ cũ chỉ được đọc, không bị sửa.
3. Kiểm kê một lượt trước khi giao cho nhân viên: **Tồn kho → Chi tiết → Đếm thực tế trên kệ → Lưu**.

### E3. Máy đọc hóa đơn

1. Mở https://aistudio.google.com, tạo mã kết nối (API key).
2. Dán vào dòng **GEMINI_KEY** của trang Cấu hình. Không gửi mã này cho ai, không dán vào chat.

Gói miễn phí có giới hạn số ảnh và Google được dùng nội dung gửi lên để cải thiện sản phẩm, nên chỉ chụp phần bảng hàng và ngày.

### E4. Bot Telegram của kho (bot riêng, không dùng chung với bot bảo hành)

1. Trên Telegram, nhắn **@BotFather** → `/newbot` → đặt tên. Dán mã bot vào dòng **KHO_BOT_TOKEN** của trang Cấu hình.
2. Trong ứng dụng: **Kho vật tư → Quản lý → Nối bot**.
3. **Kho vật tư → Nhập → Nối Telegram** để bot biết anh là Quản lý. Mỗi nhân viên mua hàng cũng làm bước này một lần.
4. Tạo nhóm kho, thêm bot, cho bot làm **quản trị viên**, rồi gõ `/noinhom` trong nhóm.

### E5. Phân quyền

Trang **Nhân viên**, cột Quyền: bạn giữ kho chọn **Giữ kho**. Quyền này được đối chiếu hàng nhập, kiểm kê, in tem QR, lập báo cáo tháng.

| Việc | Ai làm |
|---|---|
| Xuất kho, mượn và trả dụng cụ | Nhân viên |
| Gửi hóa đơn, bấm Đúng | Người mua |
| Đối chiếu hàng thực nhận, kiểm kê | Người giữ kho |

Không sửa tay trang **Nhật ký kho**. Nếu đã lỡ sửa, chạy hàm **tinhLaiTonKho** để tính lại cột tồn.

### E6. Gõ lệnh trên Telegram, không cần ảnh

Người dùng phải bấm **Nối Telegram** một lần trước đó. Mỗi dòng một món, theo dạng *tên, số lượng, đơn vị*.

```
/nhap Diệu Hương
Đèn rọi chuột, 2, cây
Dây rút 40F, 4, bì
```

```
/xuat W3 hành lang tầng 8
Đèn búp 30W, 2
Dây rút 40F, 1
```

- Dòng đầu của `/nhap` là tên cửa hàng (không bắt buộc), của `/xuat` là nơi dùng.
- Ghi kèm số phiếu, ví dụ `001/NK/2026`, thì lượt xuất tự gắn với phiếu đó.
- Bot hỏi lại chỗ chưa rõ. Kho chỉ thay đổi khi bấm **Đúng**.
- Dụng cụ (thang, máy khoan…) ghi mượn và trả trong ứng dụng, không dùng `/xuat`.
- Phiếu nhập tay được ghi "Nhập tay, không có hóa đơn" trong nhật ký để người giữ kho đối chiếu.

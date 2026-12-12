# Tạo Mã QR Thanh Toán (chuẩn VietQR) - Offline (Không api), thuần VBA.

![Giao diện chính](docs/main-screen.png)

## ✨ Tính năng nổi bật
* Tạo mã QR cho hóa đơn bán hàng với số tiền, nội dung để khách quét bằng app ngân hàng chuyển khoản cho nhanh. Mã chuẩn VietQR.
* Dùng thuần code VBA, không dùng thư viện của bên thứ 3. Không cần kết nối internet để gọi API VietQR.

## 🛠️ Yêu cầu hệ thống
* **Hệ điều hành:** Windows 10 / Windows 11.
* **Phần mềm:** Microsoft Access 2016, 2019, 2021 hoặc Microsoft 365 (Hỗ trợ cả bản 32-bit và 64-bit).

## 🚀 Hướng dẫn cài đặt & Sử dụng
1. Tải file cài đặt tại thư mục [`database/TaoQRThanhToan_VietQR_OFFLINE.accdb`](database/TaoQRThanhToan_VietQR_OFFLINE.accdb) (hoặc tải toàn bộ repo qua nút **Code > Download ZIP**).
2. Mở file `.accdb`. Nếu thấy thanh cảnh báo màu vàng ở trên cùng, hãy bấm **Enable Content** để cho phép chạy mã VBA.

## 📂 Cấu trúc mã nguồn
* `/database`: File ứng dụng Microsoft Access hoàn chỉnh (đã làm sạch dữ liệu thực tế).
* `/src`: Toàn bộ mã nguồn VBA (`.bas`, `.cls`) và cấu trúc thiết kế Form/Report được trích xuất để tiện theo dõi và kiểm soát phiên bản trên Git.

## 🤝 Đóng góp & Giấy phép
Mọi ý kiến đóng góp hoặc báo lỗi vui lòng tạo **Issue** hoặc gửi **Pull Request**.
Dự án được phát hành dưới giấy phép [MIT License](LICENSE).

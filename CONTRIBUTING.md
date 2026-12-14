# Đóng góp cho ISC4 Chat Exporter 3.2.0

Chủ sản phẩm minh8356, GitHub ngayhomay. Đọc [contract](docs/ISC4-CONTRACT.md) và [kiến trúc hiện tại](docs/ARCHITECTURE.md) trước khi thay đổi. `docs/MIGRATION-4.5.1.md` là khảo sát lịch sử, không phải danh sách capability đã triển khai.

## Môi trường và kiểm tra

- Bun >=1.3 build module ES trong `src/` và `extension/`.
- Node >=22.12 chạy `node:test`.
- `uv` quản lý Python cho runner trình duyệt và packager. Runner khai báo dependency riêng.

```sh
bun run build
node --test tests/*.test.cjs
python -m unittest discover -s tests -p test_release.py
uv run tests/extension_checks.py
uv run scripts/package-release.py
```

Nếu runner yêu cầu cài Chromium, làm theo dependency/version khai báo trong runner; có thể dùng `CHROMIUM_EXECUTABLE` khi runner hỗ trợ. Kiểm tra extension bằng Load unpacked `dist/isc4-extension` trong Chromium tương thích Chrome 116+. Dùng `uv run tests/extension_checks.py --channel msedge` để kiểm tra thêm trên Edge.

Tách bằng chứng logic, fixture/browser, extension thật và tài khoản thật. Fixture provider chỉ chứng minh parser contract, không xác nhận DOM/API live. Không dùng lịch sử hoặc token thật trong fixture. Async test dùng sự kiện/trạng thái chính xác với timeout, không sleep cố định. Không khóa câu chữ tài liệu bằng test.

Kết quả theo phiên bản nằm trong [TEST-REPORT.md](TEST-REPORT.md). Không mang số đếm 2.3 sang bản mới. Ghi đúng lệnh, phạm vi và lỗi khi báo kết quả; packager không thay kiểm thử và không xác minh tenant thật.

## Ranh giới thay đổi

Build từ source graph hiện tại, không vá JS/TXT đã sinh. `source/` giữ bản 2.3 và lịch sử, không phải đầu vào build. `4.5.1_0/` là khảo sát bị ignore; không sao chép bundle, code, services, ảnh/font hay assets SaveAI vào sản phẩm.

16 adapter chỉ lưu tin nhắn hiển thị theo thao tác của người dùng. Giữ đúng lựa chọn tin nhắn, nguồn gốc dữ liệu và schema thư viện khi nâng cấp. Remove local copy chỉ xóa trong thư viện.

M365 dùng OAuth PKCE và quyền delegated User.Read để xác minh hồ sơ. Không đưa thông tin xác thực vào log, file export hay phản hồi UI. Giữ tìm kiếm tài liệu đã lưu độc lập với đăng nhập Microsoft. Tạo trang Notion cần người dùng xác nhận sau khi xem trước, không tự động thử lại khi kết quả ghi chưa rõ.

## Đóng gói

Sau build và kiểm thử, `uv run scripts/package-release.py` kiểm tra SHA-256 đầu vào, đầu ra và từng entry. Lệnh tạo `dist/ISC4-Chat-Exporter-3.2.0-extension.zip` và `dist/SHA256SUMS.txt`. Khi thay đổi source, chạy lại build. File userscript của các phiên bản cũ không thuộc gói cài đặt.

Giữ [LICENSE](LICENSE) và [THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt), kể cả attribution của mã M365 tái sử dụng. Branding UI ISC4 không thay nghĩa vụ giấy phép.

## Báo lỗi

Gửi phiên bản, trình duyệt, gói đã cài, tên dịch vụ, bước tái hiện và mã lỗi. Với M365, ghi bước và trạng thái hiển thị. Với export assets/Notion, ghi cảnh báo và trạng thái không rõ. Loại bỏ token, cookie, archive thật, nội dung chat và ID riêng trước khi chia sẻ.

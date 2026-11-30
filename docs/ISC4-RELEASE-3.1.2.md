# ISC4 Chat Exporter 3.1.2

Migration audit ngày 2026-11-30. Bản này giữ thư viện/schema v1 và workflow
M365, đồng thời sửa phạm vi capture, snapshot, collection và độ tin cậy release.

- Visible snapshot only luôn lấy DOM; không dùng API snapshot ngoài phạm vi.
- Tab đổi hội thoại trong lúc capture bị chặn trước khi lưu.
- Đổi tiêu đề/URL/provenance tạo snapshot riêng; recapture giữ ID snapshot cũ,
  collision không làm mất dữ liệu và storage lỗi không bị tự reset.
- Collection lồng khử trùng theo nguồn gốc message; ChatGPT từ chối ID mâu thuẫn.
- Build kiểm tra package/runtime/manifest; package kiểm tra SHA-256 nguồn/output,
  file thêm/thiếu và byte trong ZIP. Artifact stale phải build lại.
- CI cài Chromium trước test cần trình duyệt, kiểm tra generated artifact và
  regression integrity; runner M365 lấy version từ package.json.

Backup library, build và Reload cùng bản unpacked rồi refresh tab hội thoại.
Notion destination đã chọn vẫn giữ; bản này không tự tạo page hoặc thay quyền.
Không thay schema, không tự lấy storage SaveAI và không cam kết full-history
parity. Xem [trạng thái migration](MIGRATION-STATUS.md) và
[kết quả kiểm thử](../TEST-REPORT.md). Không suy ra tương thích tài khoản thật
từ các fixture, hoặc việc đã publish release/store chỉ từ build thành công.

Kiểm chứng cục bộ: 262/262 module tests, 5/5 release-integrity tests,
27 unpacked-MV3/export checks và 35/35 M365 compatibility scenarios qua.

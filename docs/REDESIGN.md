# Quyết định kiến trúc 2.3.0: module nhỏ, ranh giới rõ

Trạng thái: đã chấp nhận qua lựa chọn **Tái cấu trúc 2.3.0** và đã triển khai.
Kết quả kiểm chứng và giới hạn nằm trong `TEST-REPORT.md`.

## Vấn đề và quyết định

Bản trước có các trách nhiệm logic hữu ích nhưng tập trung trong một userscript.
Builder vá bản cũ bằng chuỗi; test cắt mã sinh theo vị trí. Sửa định dạng hoặc đổi
thứ tự dễ làm hỏng build/test không liên quan. Nhánh reviewed-prune cũ cũng làm
luồng selected-delete khó theo dõi dù prune đã có state machine riêng.

Giữ các trách nhiệm đó thành module ES trực tiếp. Không đổi hợp đồng archive,
không đổi hành vi xóa và không thêm framework.

```text
src/
  metadata.js             Phiên bản và metadata userscript
  main.js                 Nối thành phần, khởi tạo hook và UI
  data.js                 Tiện ích ID và snapshot dùng chung
  selection.js            Lựa chọn thuần
  copilot-core.js         Giao thức Microsoft, auth, discovery, request và log
  archive-core.js         Chuẩn hóa, raw archive, schema, integrity và import
  readable-markdown.js    Renderer phái sinh, giữ ghi nhận upstream
  report-core.js          HTML tĩnh và log đã lọc
  delete-core.js          Chỉ selected direct/backup có review
  quick-prune-core.js     Mọi prune, snapshot ID và một Accept
  export-ui.js            Giao diện, đóng ZIP và điều phối
scripts/
  build.js                Bun.build trên source graph hiện tại
  package-release.py      Đóng gói phát hành
tests/                    Kiểm tra module và userscript đã build
source/                   Lịch sử và nguồn gốc, không tham gia build
dist/                     ZIP và checksum phát hành được sinh
```

`main` nối core với UI. UI gọi protocol, archive, renderer và hai phiên xóa.
Protocol không import UI. State machine nhận capability cần thiết, không tự đọc
DOM, storage hay đoán network. Archive và renderer xử lý dữ liệu thuần.
Archive import không bao giờ trở thành mục tiêu xóa trực tiếp.

## Nguyên tắc tại ranh giới

Chấp nhận biến thể đã hiểu của response envelope, tên field giao thức và GUID
bằng chuẩn hóa tại ranh giới. Giữ field thông điệp chưa biết trong raw archive.
Đầu ra phải rõ schema, phiên bản, phạm vi, nguồn gốc và giới hạn log.

Đây không phải lý do nới điều kiện xóa. Không suy ra toàn bộ lịch sử từ list rỗng,
không gộp scope xung đột, không đoán endpoint xóa, không gửi lại request ghi có
kết quả không rõ. Account/auth guard vẫn áp dụng cho cả hai luồng.

Chỉ dùng chung helper có cùng ngữ nghĩa và người dùng thực tế. Không thêm event
bus, dependency container, plugin framework hay lớp transport cho nhu cầu chưa có.
Lợi ích cần đạt là sửa đúng module, test trực tiếp, bỏ phụ thuộc vá chuỗi và
tách rõ hai hợp đồng xóa, không phải tăng số lớp.

## Hợp đồng phải giữ

- Prune chốt ID, hiện count/scope và bắt đầu sau một Accept. Không đọc nội dung,
  đếm records, fingerprint hoặc backup.
- Selected-delete giữ đọc mới, duyệt riêng trên 10 records, phát hiện nội dung
  thay đổi, hai xác nhận và backup tùy chọn kèm xác nhận đã lưu file.
- Cả hai giữ ràng buộc tài khoản, hủy trước dispatch, ghi tuần tự, stop after
  current và không tự gửi lại lần xóa đã thử.
- API accepted không đồng nghĩa đã kiểm chứng độc lập việc xóa ở mọi nơi.
- Archive giữ raw payload, lỗi, coverage và lineage. Restore cục bộ chỉ đọc/xuất,
  không hoàn tác xóa server. Không có standalone viewer trong gói.
- Giữ host hỗ trợ, schema archive và thông báo bản quyền MIT upstream.

## Build và tiêu chí hoàn tất

Bun >=1.3 chạy `bun run build`, tạo `M365-Copilot-Exporter-2.3.0.user.js`
và `Copilot-2.3.0.txt` giống hệt nhau. Node >=22.12 chạy
`node --test tests/*.test.cjs`; `uv run tests/browser_225.py` kiểm tra trình duyệt
giả lập. `uv run scripts/package-release.py` tạo ZIP trong `dist/`, không chạy
test hoặc tự publish. Builder Python cũ không còn là đường build hiện tại.

Hoàn tất khi module có thể kiểm tra trực tiếp, build không phụ thuộc bản lịch sử,
nhánh prune cũ được bỏ khỏi `DeleteCore`, các asset thống nhất phiên bản và hành vi
giữ lại có bằng chứng hồi quy. Kết quả thực tế thuộc `TEST-REPORT.md`. Baseline
lịch sử không thay cho lần chạy 2.3.0; kiểm tra giả lập không chứng minh tenant thật.

# Changelog

## 2.3.0 - 2026-10-26

- Chuyển sang module ES trong `src/`, build trực tiếp bằng Bun qua `scripts/build.js` thay vì vá bản lịch sử.
- Tách tiện ích ID/snapshot vào `data.js`, lựa chọn thuần vào `selection.js`; giữ module nhỏ theo trách nhiệm thực tế.
- `DeleteCore` chỉ quản lý selected direct/backup. `QuickPruneCore` quản lý mọi prune, không còn nhánh reviewed-prune trong `DeleteCore`.
- Giữ prune một Accept, không đọc nội dung hay backup; giữ review, hai xác nhận và tùy chọn backup của selected-delete.
- Chuyển đóng gói sang `scripts/package-release.py`; giữ bản JS/TXT giống hệt nhau và ZIP trong `dist/`.
- Chuẩn hóa biến thể giao thức đã hỗ trợ tại ranh giới, không nới quyền xóa hoặc tự gửi lại request không rõ kết quả.
- Sửa cột review bị ảnh hưởng bởi selector mobile của bảng lịch sử; các control review xếp dọc trên màn hình nhỏ.
- Sửa Stop trong khoảng xác thực cuối của selected-delete để không gửi POST mới sau khi đã hủy; thêm regression direct/backup ở module và trình duyệt.

Đạt 170 kiểm thử logic và 35 ca Chromium giả lập. Xem [quyết định kiến trúc](docs/REDESIGN.md),
[ghi chú phát hành](docs/RELEASE-2.3.0.md) và `TEST-REPORT.md` cho kết quả thực tế.

## 2.2.6 - local release preparation

- Add Vietnamese and English project overviews, architecture, usage and contributor documentation.
- Restore standalone MIT license and third-party notices referenced by the userscript.
- Correct the README generated inside review ZIPs to distinguish one-Accept prune from reviewed selected deletion.
- Correct readable Markdown exporter-version metadata and remove the claim that a standalone viewer is included.
- Make build input/output explicitly UTF-8 with LF line endings.
- Make the Chromium runner portable with pinned Python dependency metadata, optional executable path and a failing empty-case selection.
- Replace fixed test sleeps with completion/state signals; retain all 167 logic cases and the 33 browser scenarios.
- Preserve single-Accept prune, selected-delete review and archive schema behavior.

This local preparation was not published. The confirmed redesign is tracked as
2.3.0 in `docs/REDESIGN.md`.

## 2.2.5 - supplied baseline

- Introduce QuickPruneCore and one-Accept prune with no content reads, fingerprints or backup.
- Show a frozen API/known-ID scope before confirmation.
- Preserve account guards, stop-after-current behavior and no automatic delete replay.
- Keep the selected-delete state machine unchanged from 2.2.4.
- Supplied evidence records 167 passing Node tests and 33 synthetic Chromium cases.

## 2.2.4 - retained source

Retained as historical input and provenance for the supplied custom build;
see `CHANGES-2.2.4-to-2.2.5.diff` for its transition to 2.2.5.

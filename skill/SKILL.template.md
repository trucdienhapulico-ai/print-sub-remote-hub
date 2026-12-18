---
name: remote-print-hub
description: >-
  Gửi lệnh in từ xa và in tài liệu qua Google Sheets SUBHUB Print_sub
  (1CJTfJ2qgMt5-oNJ2bNSbqLmax3mu8MNtnVFJbUWvvXA) và Hub Chính CMMSCORE
  (1waQ_1IHs_gfORiQY1_aGRWfJqTiz3JHusVwBJ9t_uMM). Dùng khi người dùng yêu cầu in từ xa,
  gửi lệnh in lên Print_sub/CMMSCORE, kiểm tra hàng đợi in, kiểm tra máy in cục bộ,
  đăng ký máy in mới, hoặc gửi link Drive/Docs/Sheets/file để in.
---

# Remote Print Hub (`Print_sub` & `CMMSCORE`)

Quy trình chuẩn cho Antigravity gửi lệnh in từ xa từ bất kỳ máy tính nào (sau khi đăng nhập Google) và/hoặc vận hành máy trạm có cắm máy in thực tế (chỉ in khi người dùng giao lệnh, không chạy nền tự động).

## Thông tin cấu hình

- **Thư mục cài đặt trên máy này:** `{{REPO_DIR}}`
- **Script điều khiển:** `{{REPO_DIR}}\print_hub.py`
- **Cấu hình public:** `{{REPO_DIR}}\config.json`
- **Cấu hình riêng máy này:** `{{REPO_DIR}}\config.local.json`
- **SubHub `Print_sub`:** `1CJTfJ2qgMt5-oNJ2bNSbqLmax3mu8MNtnVFJbUWvvXA` (tab `Print_sub`, `gid=1006`)
- **Hub Chính `CMMSCORE`:** `1waQ_1IHs_gfORiQY1_aGRWfJqTiz3JHusVwBJ9t_uMM` (tabs `Printers`, `Print_Hub`, `Print_Jobs`)

## Các lệnh thao tác chuẩn

1. **Xem danh sách máy in trên SubHub, Hub Chính và máy Windows hiện tại:**
   ```powershell
   python "{{REPO_DIR}}\print_hub.py" printers
   ```

2. **Gửi lệnh in từ xa từ máy tính bất kỳ lên `Print_sub` (mặc định gửi tới `PRN-BROTHER-USB`):**
   ```powershell
   python "{{REPO_DIR}}\print_hub.py" submit "<link_drive_doc_sheet_url>" --title "<Tiêu đề>" --printer PRN-BROTHER-USB --paper A4 --mode "1 mặt - Đen trắng" --copies 1 --pages All
   ```
   - Ghi đồng thời lên cả **Hub Chính `CMMSCORE!Print_Hub`**: thêm `--also-master` (hoặc `--hub both`).
   - Lưu nháp chưa in ngay (`SKIP`): thêm `--draft`.
   - In 2 mặt: `--mode "2 mặt - Đen trắng"` (lật cạnh ngắn: `"2 mặt cạnh ngắn"`).

3. **Xem hàng đợi lệnh in trên Hub:**
   ```powershell
   python "{{REPO_DIR}}\print_hub.py" list
   # Xem mọi máy in và mọi trạng thái:
   python "{{REPO_DIR}}\print_hub.py" list --all --all-printers
   # Xem trên Hub Chính CMMSCORE!Print_Hub:
   python "{{REPO_DIR}}\print_hub.py" list --hub master --all --all-printers
   ```

4. **Kiểm tra trạng thái máy in cục bộ (chỉ dùng trên máy trạm có máy in):**
   ```powershell
   python "{{REPO_DIR}}\print_hub.py" status
   ```

5. **In toàn bộ lệnh `PENDING` trên `Print_sub` dành cho máy trạm này (tự ghi ngược trạng thái `M:P`):**
   ```powershell
   python "{{REPO_DIR}}\print_hub.py" run
   ```
   - Chỉ in 1 mã lệnh: `--job-id <JOB_ID>`
   - Đọc từ Hub Chính `CMMSCORE!Print_Hub`: `--hub master`
   - Chạy thử không tốn giấy (tải file + chuyển PDF + đếm trang): `--dry-run`
   - In lại hoặc vượt ngưỡng an toàn (chỉ sau khi người dùng xác nhận): `--force`

6. **In trực tiếp 1 file / link / văn bản trên máy trạm này (kèm ghi lịch sử lên `Print_sub`):**
   ```powershell
   python "{{REPO_DIR}}\print_hub.py" print-file "<path_hoặc_url>" --paper A4 --mode "1 mặt - Đen trắng" --copies 1 --pages All --title "<Tiêu đề>" --log-to-hub
   ```

7. **Đăng ký máy in mới của PC này lên cả `Print_sub` và `CMMSCORE!Printers`:**
   ```powershell
   python "{{REPO_DIR}}\print_hub.py" register-printer --printer-id PRN-TEN-MAY --system-name "<Tên máy in Windows>" --location "<Vị trí>" --port USB001 --papers "A4, A5" --duplex
   ```

8. **In 1 trang thử nghiệm chuẩn A4 (chỉ chạy khi người dùng yêu cầu in thử):**
   ```powershell
   python "{{REPO_DIR}}\print_hub.py" test-page
   ```

## Quy tắc an toàn & xử lý sự cố

- **Không tự động in ra giấy** nếu người dùng chỉ yêu cầu kiểm tra — luôn dùng `--dry-run` để kiểm thử.
- **Ngưỡng an toàn:** script tự chặn khi số bản `> 30` hoặc tổng trang (`trang × bản`) `> 100`. Cần báo số lượng và xin xác nhận người dùng trước khi thêm `--force`.
- **Tài khoản Google:** Trên máy mới, chỉ cần đăng nhập Google trong plugin `gsheets` (và `gdrive` nếu tải file Drive riêng) với tài khoản đã được chia sẻ quyền vào `Print_sub` / `CMMSCORE`. Nếu máy có nhiều tài khoản Google trong Antigravity, ghi tên tài khoản vào `config.local.json`.
- **Phản hồi sau khi thao tác:** Báo rõ `job_id`, tên tài liệu, máy in đích, số trang × số bản (nếu in trực tiếp), chế độ in, và trạng thái đã cập nhật trên `Print_sub` / `CMMSCORE`.

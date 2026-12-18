# Print_sub Remote Hub — Hướng Dẫn In Từ Xa Qua Antigravity

Bộ công cụ và hướng dẫn cài đặt chuẩn (public) giúp **bất kỳ máy tính Windows nào** sau khi đăng nhập tài khoản Google trong **Antigravity** đều có thể:

1. **Gửi lệnh in từ xa (Sender)** vào hàng đợi **SubHub `Print_sub`** và/hoặc **Hub Chính `CMMSCORE`** để in về máy trạm đang cắm máy in (VD: `PRN-BROTHER-USB`).
2. **Thiết lập máy trạm in mới (Print Station)** trên máy tính có cắm máy in USB/LAN để tự nhận lệnh `PENDING` từ Hub, in PDF im lặng chuẩn khổ A4 (1 mặt / 2 mặt, chọn trang, số bản) và ghi ngược trạng thái `SYNCED` / `PRINTED` (hoặc `ERROR`) lên Google Sheets.

> **Nguyên tắc hoạt động:** Chỉ thực thi lệnh in **khi người dùng nhắn giao lệnh trực tiếp cho Antigravity** (không chạy nền tự động ngầm), đi kèm ngưỡng an toàn chống in nhầm số lượng lớn.

---

## 1. Liên kết 2 Google Sheets Hub

| Hệ thống | Spreadsheet ID | Tab liên quan | Liên kết |
| --- | --- | --- | --- |
| **SubHub `Print_sub`** | `1CJTfJ2qgMt5-oNJ2bNSbqLmax3mu8MNtnVFJbUWvvXA` | `Print_sub` (`gid=1006`) | [Mở SubHub Print_sub](https://docs.google.com/spreadsheets/d/1CJTfJ2qgMt5-oNJ2bNSbqLmax3mu8MNtnVFJbUWvvXA/edit?gid=1006#gid=1006) |
| **Hub Chính `CMMSCORE`** | `1waQ_1IHs_gfORiQY1_aGRWfJqTiz3JHusVwBJ9t_uMM` | `Printers`, `Print_Hub`, `Print_Jobs` | [Mở Hub Chính CMMSCORE](https://docs.google.com/spreadsheets/d/1waQ_1IHs_gfORiQY1_aGRWfJqTiz3JHusVwBJ9t_uMM/edit) |

```mermaid
flowchart LR
    A["Máy tính bất kỳ / Telegram<br/>(Đăng nhập Google trên Antigravity)"] -->|submit| B["SubHub Print_sub<br/>(1CJTfJ2qg...vvXA)"]
    A -->|--also-master| C["Hub Chính CMMSCORE<br/>Print_Hub (1waQ_1IHs...uMM)"]
    B <-->|Đồng bộ 2 chiều| C
    B -->|run theo lệnh| D["Máy trạm in (Print Station)<br/>VD: PRN-BROTHER-USB (USB001)"]
    C -->|run --hub master| D
    D -->|Cập nhật SYNCED / PRINTED| B
```

---

## 2. Cài đặt siêu nhanh bằng Antigravity trên máy tính khác

Trên máy tính mới (sau khi đã mở **Antigravity** và đăng nhập tài khoản Google trong plugin **`gsheets`** và **`gdrive`**), chỉ cần copy gửi câu lệnh sau cho Antigravity:

- **Nếu máy mới CHỈ dùng để gửi lệnh in từ xa (không cần cắm máy in):**
  > *"Clone repo `https://github.com/trucdienhapulico-ai/print-sub-remote-hub` về máy, chạy `.\setup.ps1 -Mode Sender -NonInteractive` rồi kiểm tra kết nối danh mục máy in trên `Print_sub` và `CMMSCORE` giúp tôi."*

- **Nếu máy mới CÓ CẮM MÁY IN và muốn làm máy trạm nhận lệnh in:**
  > *"Clone repo `https://github.com/trucdienhapulico-ai/print-sub-remote-hub` về máy, kiểm tra máy in đang kết nối trên máy này, chạy `.\setup.ps1 -Mode Station` để cấu hình A4 + SumatraPDF + skill Antigravity, rồi đăng ký máy in này lên `Print_sub` và `CMMSCORE` giúp tôi."*

---

## 3. Hướng dẫn cài đặt thủ công trên máy tính mới (Windows)

### Yêu cầu trước khi cài
- **Windows 10/11** có cài **Python 3.10+** (tích `Add Python to PATH`) và **Git**.
- Đã cài **Antigravity** và đăng nhập tài khoản Google (được cấp quyền **Editor** trên file `Print_sub` / `CMMSCORE`) trong:
  - Plugin **`gsheets`** *(bắt buộc để đọc/ghi `Print_sub` và `CMMSCORE`)*
  - Plugin **`gdrive`** *(cần thiết nếu tải file riêng tư trên Google Drive để in)*

### Bước 1: Clone repo về máy
```powershell
git clone https://github.com/trucdienhapulico-ai/print-sub-remote-hub.git C:\Tools\print-sub-remote-hub
cd C:\Tools\print-sub-remote-hub
```
*(Bạn có thể đặt ở bất kỳ thư mục cố định nào — toàn bộ đường dẫn trong repo đều dùng đường dẫn tương đối.)*

### Bước 2: Chạy script cài đặt `setup.ps1`
```powershell
# Chạy tương tác (chọn chế độ Sender hoặc Station):
powershell -ExecutionPolicy Bypass -File .\setup.ps1
```

Hoặc chạy nhanh không cần tương tác:
```powershell
# Chế độ 1: Chỉ gửi lệnh in từ xa lên Print_sub / CMMSCORE (không cần máy in)
powershell -ExecutionPolicy Bypass -File .\setup.ps1 -Mode Sender -NonInteractive

# Chế độ 2: Máy trạm có máy in (tự tải SumatraPDF portable, đặt mặc định A4, cài skill Antigravity)
powershell -ExecutionPolicy Bypass -File .\setup.ps1 -Mode Station -PrinterId PRN-VP-02 -PrinterName "Tên máy in trong Windows" -Location "VP Tầng 2" -RegisterOnHub -NonInteractive
```

Script `setup.ps1` sẽ tự động:
1. Cài các thư viện Python cần thiết trong `requirements.txt` (`pywin32`, `pypdf`, `Pillow`).
2. *(Chế độ Station)* Tải **SumatraPDF 3.6.1 portable** chính hãng vào `bin\SumatraPDF.exe`, kiểm tra năng lực phần cứng máy in và đặt Win32 DevMode mặc định khổ **A4**.
3. Tạo file cấu hình cục bộ `config.local.json` *(file này nằm trong `.gitignore`, không bị đẩy lên GitHub)*.
4. Cài đặt skill toàn cục vào `%USERPROFILE%\.gemini\config\skills\remote-print-hub\SKILL.md` để Antigravity ở mọi workspace trên máy đều nhận diện đúng lệnh in.

### Bước 3: Kiểm tra kết nối với Google Sheets Hub
```powershell
# Xem danh mục máy in trên SubHub Print_sub, Hub Chính CMMSCORE và máy Windows hiện tại
python .\print_hub.py printers

# (Nếu là máy trạm có máy in) Kiểm tra trạng thái sẵn sàng của máy in cục bộ
python .\print_hub.py status
```

---

## 4. Cách sử dụng hằng ngày

### A. Gửi lệnh in từ xa từ máy tính bất kỳ (`submit`)
```powershell
# Gửi lệnh in vào SubHub Print_sub (mặc định gửi tới PRN-BROTHER-USB)
python .\print_hub.py submit "https://drive.google.com/file/d/FILE_ID/view" `
  --title "Biên bản kiểm tra thiết bị" `
  --printer PRN-BROTHER-USB `
  --paper A4 `
  --mode "1 mặt - Đen trắng" `
  --copies 1 `
  --pages All

# Gửi đồng thời vào CẢ SubHub Print_sub VÀ Hub Chính CMMSCORE!Print_Hub
python .\print_hub.py submit "https://docs.google.com/spreadsheets/d/SHEET_ID/edit" `
  --title "Báo cáo ca trực" `
  --printer PRN-BROTHER-USB `
  --mode "2 mặt - Đen trắng" `
  --copies 2 `
  --also-master

# Chạy thử kiểm tra tham số mà KHÔNG ghi lên Google Sheet
python .\print_hub.py submit "https://drive.google.com/file/d/FILE_ID/view" --dry-run
```

### B. Xem hàng đợi & thực thi in trên máy trạm (`list`, `run`, `print-file`)
```powershell
# Xem các lệnh đang chờ PENDING trên Print_sub
python .\print_hub.py list

# Xem tất cả các dòng (mọi máy in, mọi trạng thái)
python .\print_hub.py list --all --all-printers

# Xem hàng đợi trên Hub Chính CMMSCORE!Print_Hub
python .\print_hub.py list --hub master --all --all-printers

# Chạy thử tải + chuyển PDF + đếm trang (KHÔNG in ra giấy, KHÔNG sửa Sheet)
python .\print_hub.py run --dry-run

# Thực thi in tất cả lệnh PENDING của máy trạm này trên Print_sub (tự cập nhật cột M:P)
python .\print_hub.py run

# Chỉ in 1 mã lệnh cụ thể
python .\print_hub.py run --job-id PRT-SUB-20261218-001

# In từ Hub Chính CMMSCORE!Print_Hub
python .\print_hub.py run --hub master

# In trực tiếp 1 file cục bộ / link Drive / Docs / Sheets và ghi thêm 1 dòng lịch sử lên Print_sub
python .\print_hub.py print-file "C:\Docs\BaoCao.docx" --mode "2 mặt - Đen trắng" --copies 1 --log-to-hub

# In 1 trang thử nghiệm chuẩn A4 (thêm --dry-run để chỉ xuất PDF kiểm tra)
python .\print_hub.py test-page
```

### C. Đăng ký máy in mới từ máy tính khác lên Hub (`register-printer`)
```powershell
python .\print_hub.py register-printer `
  --printer-id PRN-VP-02 `
  --system-name "HP LaserJet Pro M404dn" `
  --location "Văn phòng Kỹ thuật" `
  --port "192.168.1.100" `
  --papers "A4, A5" `
  --duplex
```
Lệnh này tự động thêm/cập nhật mã máy in vào bảng `Print_sub!R2:V20` *(hiển thị ngay trong dropdown cột `E`)* và tab `Printers` của Hub Chính `CMMSCORE`.

---

## 5. Định dạng hỗ trợ & quy ước cột `Print_sub`

### Định dạng nguồn hỗ trợ
- **Google Workspace:** Link **Google Drive File**, **Google Docs**, **Google Sheets**, **Google Slides** *(hỗ trợ cả link văn bản lẫn Smart Chip / Hyperlink nhúng trong ô)*.
- **Tài liệu văn phòng:** `.pdf`, `.doc`, `.docx`, `.rtf` *(Microsoft Word)*, `.xls`, `.xlsx`, `.csv` *(Microsoft Excel — tự căn vừa ngang 1 trang A4)*, `.ppt`, `.pptx` *(PowerPoint)*.
- **Hình ảnh & Văn bản:** `.png`, `.jpg`, `.jpeg`, `.webp`, `.bmp`, `.tif` *(tự căn giữa khung A4 300 DPI)*, `.txt`, `.md`, `.html`, URL trang web *(render qua Edge/Chrome headless không dính header/footer)*.

### Quy ước trạng thái trên `Print_sub` (`A:P`)
| Cột | Trường | Ý nghĩa |
| --- | --- | --- |
| `A:L` | Thông tin lệnh in | `job_id`, loại nguồn, link nguồn (`source_ref`), tiêu đề, `target_printer`, khổ giấy, kiểu in (`1 mặt`/`2 mặt`), số bản, dải trang (`All`, `1-3`, `1,3,5`, `odd`, `even`), ưu tiên, người gửi, thời gian |
| `M` | `hub_sync_status` | `PENDING` (chờ in) · `SYNCED` (đã in xong) · `ERROR` (lỗi, xem cột `O` để sửa rồi đổi lại `PENDING`) · `SKIP` (nháp) |
| `N` | `print_status` | `PRINTED` · `ERROR` |
| `O:P` | `print_note`, `synced_at` | Chi tiết số trang × số bản / nguyên nhân lỗi và thời điểm hoàn tất |
| `R:V` | Danh mục máy in | Bảng tham chiếu máy in (`R2:R20` cấp nguồn cho dropdown cột `E`) |

### Ngưỡng an toàn mặc định (`config.json`)
- Chặn in khi **số bản > 30** hoặc **tổng số trang (`trang × bản`) > 100** trừ khi người dùng xác nhận và thêm cờ `--force`.
- Không in lại dòng đã có `print_status = PRINTED` trừ khi có `--force`.

---

## 6. Xử lý sự cố thường gặp khi dùng ở máy tính khác

1. **Lỗi `403 forbidden` khi đọc/ghi `Print_sub` hoặc `CMMSCORE`:**
   - Kiểm tra tài khoản Google đang đăng nhập trong plugin **`gsheets`** của Antigravity đã được chia sẻ quyền **Editor** cho file `1CJTfJ2qgMt5-oNJ2bNSbqLmax3mu8MNtnVFJbUWvvXA` (và `1waQ_1IHs_gfORiQY1_aGRWfJqTiz3JHusVwBJ9t_uMM`) chưa.
   - Nếu máy tính đăng nhập **nhiều tài khoản Google** trong Antigravity, chỉ định rõ email tài khoản cần dùng trong file cục bộ `config.local.json` (xem mẫu `config.local.example.json`):
     ```json
     {
       "subhub": { "gsheets_account": "ten-tai-khoan-subhub@gmail.com" },
       "master_hub": { "gsheets_account": "ten-tai-khoan-master@gmail.com" }
     }
     ```
2. **Lỗi không tải được file Google Drive:**
   - Đảm bảo tài khoản Google trên máy trạm in đã đăng nhập plugin **`gdrive`** và có quyền **Xem** file đó (hoặc bật chia sẻ liên kết cho file cần in).
3. **Bảo mật khi đóng góp / fork repo:**
   - **KHÔNG** bao giờ xóa `config.local.json`, `jobs/`, `print_history.jsonl`, `bin/` khỏi `.gitignore` — tránh lọt thông tin tài khoản, lịch sử in hoặc tài liệu nội bộ ra repo public.

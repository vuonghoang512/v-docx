# VnDocAssist — Word VSTO Add-in Trợ lý Văn bản Hành chính & Văn bản Đảng (Offline)

**VnDocAssist** là Word VSTO Add-in (C# / .NET Framework 4.8) chạy **hoàn toàn offline** trên Microsoft Word Windows Desktop (Word 2016 / 2019 / 2021 / Microsoft 365), hỗ trợ trọn vẹn công tác soạn thảo theo cả hai hệ quy chuẩn hiện hành:

- **Nghị định số 30/2020/NĐ-CP** ngày 05/3/2020 của Chính phủ về công tác văn thư.
- **Hướng dẫn số 05-HD/VPTW** ngày 27/5/2026 của Văn phòng Trung ương Đảng về thể thức và kỹ thuật trình bày văn bản của Đảng (thực hiện Quy định số 399-QĐ/TW).

---

## 1. Tính năng chính

### A. Soát lỗi chính tả, trình bày & bảng mã (100% Offline)
- **Phân tích cấu tạo âm tiết tiếng Việt chuẩn**: Bắt lỗi gõ sai phím Telex/VNI, sai luật phụ âm đầu (`c/k/q`, `g/gh`, `ng/ngh`), lỗi âm tiết khép (`p, t, c, ch`) thiếu dấu sắc/nặng (ví dụ: `hoac`, `quyet`, `lâp`, `kêt`, `thưc`).
- **Kho từ điển lỗi chính tả hay gặp trong văn bản hành chính & Đảng**: Phát hiện và gợi ý sửa trực tiếp các cụm dễ sai (`bổ xung → bổ sung`, `sát nhập → sáp nhập`, `sử lý → xử lý`, `xác xuất → xác suất`, `chuẩn đoán → chẩn đoán`, `qui định → quy định`, `chủ chương → chủ trương`, `kính gởi → kính gửi`, `nghành → ngành`...).
- **Kiểm tra thống nhất vị trí đặt dấu thanh** (`hoà/hòa`, `uỷ/ủy`, `thuỷ/thủy`) và hỗ trợ **Từ điển cá nhân** (bỏ qua tên riêng địa phương, mã đơn vị).
- **Soát lỗi trình bày & thể thức**:
  - Nhiều khoảng trắng liên tiếp, khoảng trắng trước dấu câu, thiếu khoảng trắng sau dấu câu, thụt đầu dòng bằng dấu cách, dấu ngoặc không cân bằng, lặp từ liên tiếp.
  - Chuẩn hóa ngày tháng thêm số `0` (`ngày 05 tháng 02 năm 2026`).
  - Phân biệt chính xác số ký hiệu & thẩm quyền ký giữa **NĐ 30** (`Số: .../QĐ-...`, `TM.`) và **05-HD/VPTW** (`Số 05-HD/VPTW` không dấu hai chấm, số < 10 thêm số `0`, `T/M`).
  - Phát hiện văn bản dùng **bảng mã cũ TCVN3 (`.VnTime`) / VNI (`VNI-Times`)** và hỗ trợ **chuyển sang Unicode (`Times New Roman`)** chỉ với 1 nút bấm.
- **Custom Task Pane trực quan**: Click vào bất kỳ lỗi nào sẽ tự động cuộn và bôi đen đúng vị trí trong Word; mọi thao tác sửa hàng loạt đều được gói trong 1 `UndoRecord` để nhấn **Ctrl+Z** hoàn tác tức thì.

### B. Chỉnh thể thức văn bản chuẩn (1 nút bấm)

| Thành phần thể thức | Nghị định 30/2020/NĐ-CP | Hướng dẫn 05-HD/VPTW (27/5/2026) |
| :--- | :--- | :--- |
| **Phông chữ & Khổ giấy** | Times New Roman (Unicode), A4 | Times New Roman (Unicode), A4 |
| **Định lề trang (dọc)** | Trên/Dưới 20–25mm; Trái 30–35mm; Phải 15–20mm | Trên 20mm, Dưới 20mm, Trái 30mm, Phải 15mm (hỗ trợ **Mirror Margins** đảo lề mặt sau 15/30mm khi in 2 mặt) |
| **Cỡ chữ nội dung** | 13–14pt | 14–15pt |
| **Giãn dòng & Giãn đoạn** | Multiple 1.15 (Single – 1.5 lines), đoạn ≥ 6pt | **Exactly 18pt – 22pt**, đoạn ≥ 6pt |
| **Thụt lề đầu dòng** | 12,7mm (1–1,27cm) | 10mm |
| **Tiêu đề góc phải** | `CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM` / `Độc lập - Tự do - Hạnh phúc` | `ĐẢNG CỘNG SẢN VIỆT NAM` (15pt, hoa, đậm, có gạch ngang dưới) |
| **Dưới tên cơ quan** | Đường kẻ ngang nét liền | Dấu sao `*` đặt cân đối ở giữa |
| **Số & ký hiệu** | Có dấu `:` (`Số: 12/QĐ-UBND`) | Không dấu `:` (`Số 05-HD/VPTW`), số < 10 thêm `0` |
| **Từ "Nơi nhận:"** | 12pt, in nghiêng, đậm | 14pt, đứng, **có gạch chân** |
| **Chữ ký** | `TM.` đậm; Chức vụ đậm 13–14pt | `T/M` đậm 14pt; Chức vụ **đứng không đậm** 14pt |
| **Đánh số trang** | Giữa lề trên (10mm), cỡ 13–14pt, ẩn trang 1 | Giữa lề trên (10mm), cỡ 14pt, ẩn trang 1 |

### C. Kho 15 mẫu văn bản có sẵn
- **7 mẫu theo Nghị định 30/2020/NĐ-CP**: Công văn, Quyết định, Tờ trình, Báo cáo, Thông báo, Kế hoạch, Biên bản cuộc họp.
- **8 mẫu theo Hướng dẫn 05-HD/VPTW**: Công văn của Đảng, Quyết định cấp ủy, Nghị quyết, Báo cáo, Tờ trình (`Kính trình:` nghiêng 14pt), Thông báo, Kế hoạch, Biên bản hội nghị / sinh hoạt chi bộ.
- Lưu sẵn **Thông tin cơ quan mặc định** tại `%AppData%\VnDocAssist\settings.json` để mỗi lần mở mẫu tự điền sẵn tên cơ quan, địa danh, người ký.

### D. Nút Tùy chỉnh Đơn vị & Người ký (lưu lâu dài)
- Nút **Tùy chỉnh Đơn vị & Người ký** ngay trên nhóm **4. Tùy chỉnh** của thanh Ribbon cho phép chỉnh sửa:
  - **Nhiều hồ sơ cơ quan / đơn vị** (ví dụ: *Cơ quan Hành chính* và *Đảng ủy / Chi bộ*), chọn nhanh trực tiếp từ dropdown **Đơn vị** trên Ribbon.
  - **Danh sách nhiều người ký** (Quyền hạn ký, Chức vụ, Họ tên), chọn nhanh từ dropdown **Người ký** trên Ribbon hoặc trong Kho mẫu.
  - **Xem trước trực tiếp** tiêu đề đầu trang & khung chữ ký theo đúng chuẩn NĐ 30 / 05-HD/VPTW.
  - Tự động lưu vĩnh viễn vào `%AppData%\VnDocAssist\settings.json` cho các lần mở Word tiếp theo, kèm nút **Xuất / Nhập file `.json`** để chia sẻ nhanh cho cả phòng/ban.

---

## 2. Cấu trúc mã nguồn

```text
VnDocAssist/
├── VnDocAssist.sln
├── installer/                      # Bộ công cụ đóng gói bộ cài đặt 1 chạm
│   ├── Build-Installer.bat         # Bấm đúp trên Windows để build & đóng gói bộ cài
│   ├── Build-Installer.ps1         # Tự tạo chứng chỉ, build Release, tạo ZIP & Setup.exe
│   ├── VnDocAssist.iss             # Script Inno Setup 6 tạo 1 file VnDocAssist_Setup.exe
│   ├── Install-AddIn.ps1           # Script cài đặt/gỡ cài đặt không cần quyền Admin
│   ├── CaiDat_VnDocAssist.bat      # Nút cài đặt 1 chạm cho bản Portable (.zip)
│   └── GoCaiDat_VnDocAssist.bat    # Nút gỡ cài đặt sạch sẽ
├── src/
│   ├── VnDocAssist.Core/           # Thư viện lõi (.NET Standard 2.0, 0 NuGet phụ thuộc)
│   └── VnDocAssist.WordAddIn/      # Project VSTO Word Add-in (.NET Framework 4.8)
└── tests/
    └── VnDocAssist.Tests/          # Bộ Unit Test xUnit kiểm thử toàn bộ lõi Core (.NET 8)
```

---

## 3. Tạo bộ cài đặt đơn giản 1 chạm (trên máy Windows)

> **Lưu ý**: Do Microsoft Word VSTO Add-in phụ thuộc bộ công cụ Office Developer Tools của Windows, bước biên dịch ra file `.exe` cần thực hiện 1 lần trên máy Windows có **Visual Studio 2022** (chọn workload **Office/SharePoint development** và **.NET desktop development**). Sau khi đóng gói xong, các máy người dùng cuối **không cần cài Visual Studio** — chỉ cần chạy bộ cài và sử dụng.

### Bước 1: Đóng gói tự động (chỉ 1 lần trên máy build)
1. Copy thư mục `VnDocAssist` sang máy Windows.
2. *(Tùy chọn để tạo 1 file `.exe` duy nhất)*: Cài miễn phí **Inno Setup 6** (https://jrsoftware.org/isinfo.php).
3. Mở thư mục `VnDocAssist\installer\` và bấm đúp **`Build-Installer.bat`**.
4. Script sẽ tự động tạo chứng chỉ ký số nội bộ, biên dịch Release và xuất thành phẩm vào thư mục `VnDocAssist\dist\`:
   - **`dist\VnDocAssist_Setup.exe`** *(nếu có Inno Setup 6)*: **1 file cài đặt duy nhất**, bấm Next → Install → mở Word là dùng ngay, không cần quyền Admin, gỡ cài đặt được trong Windows Settings.
   - **`dist\VnDocAssist_BoCai_TrucTiep.zip`** *(luôn được tạo)*: Giải nén rồi bấm đúp **`CaiDat_VnDocAssist.bat`** là cài xong.

### Bước 2: Cài đặt và sử dụng trên máy văn thư
1. Đóng Microsoft Word.
2. Chạy **`VnDocAssist_Setup.exe`** (hoặc giải nén `.zip` rồi chạy **`CaiDat_VnDocAssist.bat`**).
3. Mở Microsoft Word → chọn tab **`Trợ lý Văn bản`** → bấm **`Tùy chỉnh Đơn vị & Người ký`** để nhập tên cơ quan, đơn vị, người ký và lưu lại dùng cho tất cả các lần sau.

### Chạy kiểm thử tự động phần lõi (Core)
```bash
dotnet test tests/VnDocAssist.Tests/VnDocAssist.Tests.csproj
```

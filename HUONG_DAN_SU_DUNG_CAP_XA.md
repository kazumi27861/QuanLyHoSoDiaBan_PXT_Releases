# 📘 HƯỚNG DẪN SỬ DỤNG CHI TIẾT PHẦN MỀM QUẢN LÝ HỒ SƠ ĐỊA BÀN ĐIỆN TỬ (PHẦN 2: DÀNH CHO CẤP CƠ SỞ — XÃ / PHƯỜNG / ĐẶC KHU)

**Phiên bản:** `2.5.1` *(Đa cấp UBKT: Tỉnh/TP & Cơ sở Xã/Phường)*  
**Chuẩn nghiệp vụ:** **Quy chế / Hướng dẫn số 08-QC/UBKTTW** của Ủy ban Kiểm tra Trung ương *(áp dụng cho UBKT Đảng ủy Cấp Cơ sở trên 34 Tỉnh/Thành phố)*  
**Trang phát hành chính thức:** [GitHub Releases — QuanLyHoSoDiaBan_PXT_Releases](https://github.com/kazumi27861/QuanLyHoSoDiaBan_PXT_Releases/releases)  
**Tác giả xây dựng & hỗ trợ kỹ thuật:** Đ/c Phạm Xuân Thành — ĐT/Zalo: `0904.917.172`

> [!IMPORTANT]
> Tài liệu này hướng dẫn chi tiết từng bước cài đặt, tổ chức kho chi bộ và thao tác hằng ngày dành riêng cho **Chủ nhiệm, Phó Chủ nhiệm, Ủy viên UBKT Đảng ủy và Cán bộ kiêm nhiệm công tác kiểm tra cấp Xã / Phường / Đặc khu** trên cả nước.

---

## Mục Lục

1. [Giới thiệu chung & Khung lưu trữ chuyên biệt Cấp Cơ sở](#1-giới-thiệu-chung--khung-lưu-trữ-chuyên-biệt-cấp-cơ-sở)
2. [Yêu cầu hệ thống & Cài đặt 1 tệp Setup duy nhất](#2-yêu-cầu-hệ-thống--cài-đặt-1-tệp-setup-duy-nhất)
3. [Khởi tạo hệ thống lần đầu cho Cấp Xã / Phường / Đặc khu](#3-khởi-tạo-hệ-thống-lần-đầu-cho-cấp-xã--phường--đặc-khu)
4. [Cấu trúc Cây Thư Mục Cấp Cơ sở (Khối Chỉ đạo A–E & 05 Nhóm / Chi bộ)](#4-cấu-trúc-cây-thư-mục-cấp-cơ-sở-khối-chỉ-đạo-ae--05-nhóm--chi-bộ)
5. [Theo dõi Tổng quan toàn Đảng bộ & Chi tiết từng Chi bộ](#5-theo-dõi-tổng-quan-toàn-đảng-bộ--chi-tiết-từng-chi-bộ)
6. [Cách đưa tệp tin vào kho & AI tự động đổi tên theo chuẩn công văn](#6-cách-đưa-tệp-tin-vào-kho--ai-tự-động-đổi-tên-theo-chuẩn-công-văn)
7. [Quét thư mục hàng loạt (`Batch Scan`), AI Nhận diện lại & Ghép Phụ lục (AI)](#7-quét-thư-mục-hàng-loạt-batch-scan-ai-nhận-diện-lại--ghép-phụ-lục-ai)
8. [Tab `Bảng chi tiết`, Tìm kiếm toàn văn FTS5 & Phím tắt](#8-tab-bảng-chi-tiết-tìm-kiếm-toàn-văn-fts5--phím-tắt)
9. [Xuất báo cáo tổng hợp Excel (`.xlsx`) & Word (`.docx`)](#9-xuất-báo-cáo-tổng-hợp-excel-xlsx--word-docx)
10. [Bàn giao công tác UBKT & Sao lưu dữ liệu an toàn](#10-bàn-giao-công-tác-ubkt--sao-lưu-dữ-liệu-an-toàn)
11. [Chính sách Bản quyền (Miễn phí · Dùng thử 90 ngày), Sổ tay PDF & Cập nhật](#11-chính-sách-bản-quyền-miễn-phí--dùng-thử-90-ngày-sổ-tay-pdf--cập-nhật)
12. [Giải đáp vướng mắc thường gặp (FAQ) & Hỗ trợ kỹ thuật](#12-giải-đáp-vướng-mắc-thường-gặp-faq--hỗ-trợ-kỹ-thuật)

---

## 1. Giới thiệu chung & Khung lưu trữ chuyên biệt Cấp Cơ sở

Khác với cấp Tỉnh/Thành phố quản lý địa bàn rộng qua 08 nhóm nghiệp vụ chuyên sâu, **UBKT Đảng ủy cấp Xã / Phường / Đặc khu** vừa phải quản lý văn bản chỉ đạo của Trung ương, Tỉnh/Thành ủy, Đảng ủy xã/phường, vừa phải theo dõi trực tiếp từng **Chi bộ thôn, tổ dân phố, chi bộ trường học, trạm y tế, công an, quân sự và cơ quan trực thuộc**.

Vì vậy, chế độ **UBKT Cấp Cơ sở** trong `Phiên bản 2.5.1` được thiết kế gọn nhẹ, sát thực tiễn cơ sở:

- **Khối Văn bản chỉ đạo & điều hành mở rộng (Khối A–E):** Tách rõ văn bản Trung ương (`A`), Tỉnh/Thành ủy (`B`), UBKT cấp trên (`C`), **Đảng ủy & BTV Đảng ủy xã/phường (`D`)**, và **Điều hành nội bộ UBKT & Phối hợp UBND, MTTQ, Công an, Thanh tra (`E`)**.
- **Tinh gọn còn 05 Nhóm hồ sơ cho mỗi Chi bộ:** Bao phủ trọn vẹn từ nhân sự chi ủy, sinh hoạt chi bộ định kỳ, kiểm tra/giám sát/kỷ luật, kiểm điểm cuối năm tới đơn thư phản ánh.
- **Độ tương phản dịu mắt chuẩn Nordic (Sáng / Tối):** Chữ đậm nét trên nền dịu nhẹ, không chói mắt khi làm báo cáo cuối tháng/cuối năm.
- **Tìm kiếm toàn văn FTS5 + OCR tích hợp sẵn:** Gõ vài chữ trong nội dung công văn (kể cả không dấu) là tìm thấy ngay văn bản cần thiết, không phụ thuộc Internet.

---

## 2. Yêu cầu hệ thống & Cài đặt 1 tệp Setup duy nhất

### 2.1. Yêu cầu máy tính cơ quan Đảng ủy

- **Hệ điều hành:** Windows 10 hoặc Windows 11 (64-bit).
- **Cấu hình tối thiểu:** CPU Core i3 trở lên, RAM 4 GB (khuyến nghị 8 GB), ổ cứng trống tối thiểu 1,5 GB.
- **Hoạt động độc lập:** Phần mềm đã tích hợp sẵn công cụ đọc PDF, OCR tiếng Việt và xuất Excel/Word, không cần cài thêm phần mềm phụ trợ.

### 2.2. Cài đặt bằng 1 tệp `Setup_QuanLyHoSoDiaBan_PXT.exe`

1. Tải tệp `Setup_QuanLyHoSoDiaBan_PXT.exe` từ trang [GitHub Releases chính thức](https://github.com/kazumi27861/QuanLyHoSoDiaBan_PXT_Releases/releases).
2. Nhấp đúp chạy tệp cài đặt *(nếu Windows SmartScreen hiện bảng xanh, bấm **`More info`** → **`Run anyway`**)*.
3. Chọn thư mục cài đặt (mặc định `C:\QuanLyHoSoDiaBan_PXT`, có thể chọn ổ `D:\` nếu ổ `C:\` ít dung lượng).
4. Bấm **`Install`** → hoàn tất và tích khởi chạy phần mềm.

> [!IMPORTANT]
> **Cài nâng cấp không mất dữ liệu:** Khi có phiên bản mới, chỉ cần chạy lại tệp `Setup_QuanLyHoSoDiaBan_PXT.exe` vào đúng thư mục cũ — phần mềm tự động cập nhật chương trình mới và giữ nguyên toàn bộ văn bản chi bộ, cơ sở dữ liệu (`ho_so_dia_ban.db`), bản quyền (`license.lic`) và bản sao lưu (`Backups`).

---

## 3. Khởi tạo hệ thống lần đầu cho Cấp Xã / Phường / Đặc khu

Ngay lần mở đầu tiên, hộp thoại **Thiết Lập Thông Tin Cán Bộ & Địa Bàn Lần Đầu** hiện ra:

### Tab 1: Chọn Cấp Cơ sở & Nhập Thông Tin Cán Bộ

1. **Tại mục `1. CHỌN CẤP ĐƠN VỊ SỬ DỤNG PHẦN MỀM`:** Tick chọn **`UBKT Cấp Cơ sở (Xã / Phường / Đặc khu) — Khối A–E & 5 nhóm gọn/Chi bộ`**.
   - Các nhãn giao diện và tiêu đề nhập liệu tự động đổi sang ngôn ngữ cấp cơ sở (`Chức vụ / Chức danh`, `Đảng ủy / Đơn vị`).
2. **Tại mục `2. THÔNG TIN CÁN BỘ PHỤ TRÁCH`:**
   - **Họ và tên Cán bộ (`*`):** Ví dụ `Trần Thị B`.
   - **Chức vụ / Chức danh:** Mặc định `Ủy viên UBKT Đảng ủy` *(có thể sửa thành `Chủ nhiệm UBKT Đảng ủy`, `Phó Chủ nhiệm UBKT Đảng ủy`...)*.
   - **Đảng ủy / Đơn vị (`*`):** Ví dụ `Đảng ủy xã Hòa Bình` hoặc `UBKT Đảng ủy phường Lê Chân`.
   - **Tỉnh / Thành phố:** Chọn đúng tỉnh/thành phố nơi xã/phường/đặc khu trực thuộc trong danh sách **34 Tỉnh / Thành phố**. Phần mềm tự động đồng bộ chuẩn **Quy chế / Hướng dẫn số 08-QC/UBKTTW** của UBKT Trung ương.
   - **Số điện thoại / Zalo (`*`):** Nhập SĐT cán bộ phụ trách.

### Tab 2: Danh Sách Chi Bộ Trực Thuộc

Chuyển sang Tab **`2. Danh Sách Chi Bộ Trực Thuộc`** để khai báo các chi bộ thuộc Đảng bộ xã/phường/đặc khu (ví dụ: `Chi bộ Thôn 1`, `Chi bộ Khu phố 2`, `Chi bộ Trường Tiểu học`, `Chi bộ Trạm Y tế`, `Chi bộ Công an xã`...):

- **Cách nhanh nhất cho cấp Xã:** Dùng nút **Nhập nhanh danh sách nhiều dòng** — chỉ cần copy cột tên các chi bộ từ tệp danh sách Word/Excel sẵn có của Đảng ủy rồi dán vào (mỗi chi bộ 1 dòng). Hệ thống tự sinh mã `CB01`, `CB02`, `CB03`... chuẩn xác.
- Bấm **`HOÀN TẤT THIẾT LẬP & VÀO HỆ THỐNG`**. Toàn bộ cây thư mục các chi bộ và khối chỉ đạo `A–E` được khởi tạo tự động trên ổ cứng.

> [!TIP]
> Khi Đảng bộ xã/phường sáp nhập hoặc thành lập thêm chi bộ mới, vào menu **`Hệ thống`** → **`Cấu Hình Cán Bộ & Địa Bàn`** để thêm/sửa danh sách chi bộ bất kỳ lúc nào.

---

## 4. Cấu trúc Cây Thư Mục Cấp Cơ sở (Khối Chỉ đạo A–E & 05 Nhóm / Chi bộ)

```text
KHO_HO_SO_DIA_BAN_PXT/
├── VB00_Văn bản lãnh đạo, chỉ đạo/                      # Kho văn bản chỉ đạo & điều hành chung
│   ├── A. VĂN BẢN TRUNG ƯƠNG/
│   │   ├── A.1. Điều lệ, NQ, QĐ, KL của BCH TW, Bộ Chính trị, Ban Bí thư/
│   │   └── A.2. Quy chế, Quyết định, Hướng dẫn của UBKT Trung ương/
│   ├── B. VĂN BẢN THÀNH ỦY HẢI PHÒNG/                   # (Văn bản Tỉnh ủy / Thành ủy)
│   ├── C. VĂN BẢN UBKT THÀNH ỦY/                        # (C.1..C.4 của UBKT cấp trên)
│   ├── D. VĂN BẢN ĐẢNG ỦY & BTV ĐẢNG ỦY CƠ SỞ/          # Chuyên biệt cho Đảng ủy xã/phường
│   │   ├── D.1. Nghị quyết, Chương trình, Kế hoạch của Đảng ủy/
│   │   └── D.2. Thông báo, Kết luận, Chỉ đạo của BTV Đảng ủy/
│   └── E. ĐIỀU HÀNH NỘI BỘ UBKT & PHỐI HỢP NGANG CẤP/   # Chuyên biệt cho UBKT cơ sở
│       ├── E.1. Quy chế, Phân công, Chương trình KTGS của UBKT cơ sở/
│       └── E.2. Văn bản phối hợp UBND, MTTQ, Công an, Thanh tra/
│
├── CB01_<Tên Chi Bộ 01>/                                # Mỗi Chi bộ gọn trong 05 nhóm
│   ├── 1. NHÂN SỰ CHI ỦY & ĐẢNG VIÊN/
│   │   ├── 1.1. Quyết định chuẩn y, chỉ định chi ủy, bí thư/
│   │   └── 1.2. Danh sách, biến động đảng viên chi bộ/
│   ├── 2. SINH HOẠT CHI BỘ & BÁO CÁO ĐỊNH KỲ/
│   │   ├── 2.1. Nghị quyết, Biên bản sinh hoạt chi bộ/
│   │   └── 2.2. Báo cáo tháng, quý, năm của chi bộ/
│   ├── 3. KIỂM TRA, GIÁM SÁT & THI HÀNH KỶ LUẬT/
│   │   ├── 3.1. Kế hoạch, Hồ sơ kiểm tra, giám sát chi bộ/
│   │   └── 3.2. Hồ sơ xử lý kỷ luật đảng viên/
│   ├── 4. KIỂM ĐIỂM, ĐÁNH GIÁ XẾP LOẠI HẰNG NĂM/
│   │   ├── 4.1. Bản kiểm điểm, tự đánh giá tập thể & cá nhân/
│   │   └── 4.2. Thông báo kết quả xếp loại chất lượng chi bộ/
│   └── 5. ĐƠN THƯ, PHẢN ÁNH LIÊN QUAN CHI BỘ/
│       └── 5.1. Đơn thư, kiến nghị, phản ánh & kết quả giải quyết/
│
└── DB99_Mục khác (ngoài địa bàn)/                       # Kiểm tra lại các tệp đưa nhầm đối tượng
```

---

## 5. Theo dõi Tổng quan toàn Đảng bộ & Chi tiết từng Chi bộ

```mermaid
flowchart LR
    A["Tổng quan toàn kho\n4 KPI + Biểu đồ tròn 3D Chi bộ"] -->|"Nhấp vào lát cắt / tên Chi bộ"| B["Chi tiết Chi bộ\nMini Donut + Biểu đồ cột 3D 5 nhóm + Bảng danh mục"]
    B -->|"Bấm 'Phóng to bảng'"| C["Bảng danh sách toàn màn hình"]
    B -->|"Bấm 'Quay lại tổng quan'"| A
    A <-->|"Tab 'Bảng chi tiết' hoặc Ctrl+D"| D["Tab Bảng Chi Tiết\nTải tệp, Quét lô, Xuất Excel/Word"]
```

### 5.1. Màn hình Tổng quan toàn Đảng bộ (Stage 0)

- **4 ô thống kê KPI:** Tổng số văn bản đang lưu trữ, số hồ sơ thuộc các chi bộ, số văn bản chỉ đạo (`Khối A–E`) và tổng dung lượng kho số (`MB`).
- **Biểu đồ tròn 3D:** Hiển thị trực quan tỷ trọng tài liệu của từng chi bộ và khối văn bản chỉ đạo; kéo để xoay khối 3D hoặc nhấp trực tiếp vào lát cắt/tên chi bộ ở cây thư mục bên trái để mở chi tiết chi bộ đó.

### 5.2. Màn hình Chi tiết từng Chi bộ (Stage 1 Drill-Down)

- **Biểu đồ cột 3D 05 nhóm hồ sơ chi bộ:** Kiểm tra viên nhìn ngay được chi bộ nào còn thiếu báo cáo sinh hoạt (`Mục 2`), thiếu bản kiểm điểm cuối năm (`Mục 4`) hay đang có hồ sơ kiểm tra/đơn thư (`Mục 3`, `Mục 5`).
- **Đảo thứ tự biểu đồ cột:** Chuyển nhanh giữa **`Theo thứ tự nhóm`** (`1 → 5`) và **`Theo số lượng giảm dần`**.
- **Bảng danh mục chi bộ (mặc định `Ngày VB: Mới -> Cũ`):**
  - Nghị quyết, biên bản sinh hoạt hoặc công văn mới nhất luôn nằm ở những dòng đầu tiên.
  - Có nút **`Thu gọn bảng`** và **`Phóng to bảng`** (ẩn tạm khu vực biểu đồ để đối chiếu danh sách dài).
  - Nhấp đúp vào bất kỳ dòng nào để mở xem tệp gốc ngay lập tức.

---

## 6. Cách đưa tệp tin vào kho & AI tự động đổi tên theo chuẩn công văn

### 6.1. Nạp văn bản đơn giản trong 3 bước

1. Bấm nút **`Tải tệp lên`** (`Ctrl+N`) hoặc **kéo-thả thẳng tệp PDF, Word, Excel, Ảnh chụp biên bản** từ máy tính vào cửa sổ phần mềm.
2. Chờ 1–2 giây để **AI Offline + Tesseract OCR** *(hoặc Gemini API nếu có nhập Key)* đọc trang đầu văn bản.
3. Kiểm tra lại kết quả AI vừa điền sẵn rồi bấm **`Lưu Hồ Sơ Vào Thư Mục Này`**.

### 6.2. AI tự động đọc, phân loại & đổi tên tệp chuẩn hành chính

- **Tự bóc tách thông tin trang 1:** Tự điền **Số/Ký hiệu** (`08-BC/CB`, `15-NQ/ĐU`...), **Ngày ban hành** và **Trích yếu nội dung**.
- **Tự phân định tuyến vào đúng Chi bộ hoặc Khối A–E:**
  - Công văn, nghị quyết của **Đảng ủy / BTV Đảng ủy xã/phường** → tự đưa vào `Khối D` (`D.1` / `D.2`).
  - Kế hoạch, quy chế của **UBKT Đảng ủy xã/phường** hoặc văn bản phối hợp **UBND/MTTQ/Công an** → tự đưa vào `Khối E` (`E.1` / `E.2`).
  - Biên bản sinh hoạt, báo cáo, bản kiểm điểm của **Chi bộ cụ thể** → tự đưa vào đúng `CB01..CBxx` và nhóm `1..5` tương ứng.
- **Tự động đổi tên tệp theo chuẩn `[Số ký hiệu] - [Nội dung vắn tắt].ext`:** Dù tệp gốc trên Zalo hay máy scan tên là `img_20261205.jpg` hay `Scan_0012.pdf`, phần mềm tự động đổi sang tên sạch chuẩn công văn (ví dụ: `08-BC-CB - Báo cáo tình hình thực hiện nhiệm vụ tháng 11.pdf`) và lưu ngay ngắn trong thư mục chi bộ.
- **Tùy chọn xóa tệp gốc ngoài Desktop:** Tick **`Xóa tệp gốc sau khi nạp thành công`** để tránh lưu trùng 2 nơi tốn dung lượng ổ cứng.

---

## 7. Quét thư mục hàng loạt (`Batch Scan`), AI Nhận diện lại & Ghép Phụ lục (AI)

- **Quét thư mục PDF / Ảnh (`Quét Thư Mục` — Tính năng Pro):** Khi tiếp nhận bàn giao nhiều năm hồ sơ của chi bộ hoặc văn bản của Đảng ủy xã trong 1 thư mục, chỉ cần chọn thư mục nguồn → hệ thống tự động đọc, chống trùng lặp, đổi tên tệp chuẩn và xếp toàn bộ vào đúng các thư mục con `CB01..CBxx` / `Khối A–E`.
- **`AI Nhận Diện Lại`:** Tích chọn các hồ sơ cũ có tên chưa chuẩn trong `Bảng chi tiết` → bấm **`AI Nhận Diện Lại`** để đọc lại nội dung trang 1 và chuẩn hóa tên tệp ngay lập tức.
- **`Ghép Phụ Lục (AI)`:** Gom các bảng biểu danh sách đảng viên, bảng điểm xếp loại chi bộ... thành phụ lục `(PL1)`, `(PL2)` xếp gọn dưới quyết định/báo cáo chính.

---

## 8. Tab `Bảng chi tiết`, Tìm kiếm toàn văn FTS5 & Phím tắt

### 8.1. Quản lý gọn nhẹ với 3 nút chính & menu `Hệ thống`

- Thanh công cụ `Bảng chi tiết` chỉ giữ 3 nút dùng hằng ngày: **`Tải Tệp Lên`**, **`Quét Thư Mục`**, **`Xuất Báo Cáo`**.
- Toàn bộ tiện ích mở rộng nằm trong nút bánh răng **`Hệ thống`**: `Xem Chi Tiết (Ctrl+I)`, `Bàn Giao Cán Bộ`, `Sao Lưu & Đóng Gói ZIP`, `Cấu Hình Cán Bộ & Địa Bàn`, `Lập chỉ mục tìm kiếm toàn văn (FTS5)`, `Thông Tin Bản Quyền`, `Kiểm Tra Cập Nhật`, `Sổ Tay Hướng Dẫn` và `Thông Tin Phần Mềm`.

### 8.2. Tìm kiếm toàn văn FTS5 trong ruột PDF / Word

Khi lãnh đạo Đảng ủy cần kiểm tra gấp một nội dung, chỉ thị hay tên đảng viên nằm bên trong các tệp đã lưu:

- Nhấn **`Ctrl+K`** (hoặc gõ vào ô **Tìm nhanh** ở `Tổng quan` / `Bảng chi tiết`).
- Phần mềm tìm kiếm **không dấu lẫn có dấu** cả ở tên văn bản, số hiệu lẫn **toàn bộ nội dung bên trong ruột tệp PDF/Word** (tự động lập chỉ mục FTS5 chạy nền sau khi mở máy 4 giây, kèm OCR 2 trang đầu cho tệp scan).
- Trên bảng lệnh `Ctrl+K`, kết quả khớp nội dung bên trong sẽ hiện trích đoạn **`· [Nội dung]: ...`** để chọn đúng văn bản chỉ với 1 phím `Enter`.

### 8.3. Bảng Phím tắt cho cán bộ cơ sở

| Phím tắt | Thao tác nhanh |
| :--- | :--- |
| <kbd>Ctrl+K</kbd> | Mở Bảng lệnh nhanh (tìm trong ruột PDF/Word, nhảy nhanh sang từng Chi bộ) |
| <kbd>Ctrl+N</kbd> | Mở hộp thoại **Tải Tệp Lên** thêm văn bản mới |
| <kbd>Ctrl+F</kbd> | Nhảy thẳng vào ô **Tìm nhanh** |
| <kbd>Ctrl+D</kbd> | Đổi nhanh giữa màn hình **Tổng quan** và **Bảng chi tiết** |
| <kbd>Ctrl+I</kbd> | Bật / tắt khung **Xem Chi Tiết** văn bản ở cạnh phải |
| <kbd>Esc</kbd> | Đóng bảng lệnh nhanh / xóa bộ lọc tìm kiếm |

---

## 9. Xuất báo cáo tổng hợp Excel (`.xlsx`) & Word (`.docx`)

Trong tab **`Bảng chi tiết`**, lọc theo **1 Chi bộ** cụ thể hoặc **Toàn bộ Chi bộ** (hoặc riêng **Khối A–E**), rồi bấm **`Xuất Báo Cáo`**:

- **Xuất Excel (`.xlsx`):** Phục vụ tổng hợp số liệu báo cáo UBKT cấp trên hoặc giao ban Đảng ủy hằng tháng/quý.
  - *Bản Miễn phí:* Xuất danh mục cơ bản kèm ghi chú chế độ Miễn phí.
  - *Bản Pro (Dùng thử 90 ngày / Key Pro):* Xuất **đầy đủ 12 cột chuẩn nghiệp vụ**, không có dòng ghi chú dùng thử.
- **Xuất Word (`.docx`):** Tự động dàn bảng **khổ ngang Landscape** chuẩn mực theo **Hướng dẫn số 08-QC/UBKTTW**, tự động điền địa danh ngày tháng theo **Tỉnh / Thành phố** đang chọn và chừa sẵn 2 khung ký **`THỦ TRƯỞNG ĐƠN VỊ`** và **`NGƯỜI LẬP BIỂU`**.

---

## 10. Bàn giao công tác UBKT & Sao lưu dữ liệu an toàn

- **Đóng gói ZIP bàn giao cuối nhiệm kỳ hoặc khi chuyển công tác:** Vào **`Hệ thống`** → **`Sao Lưu & Đóng Gói ZIP`** để đóng gói toàn bộ cây thư mục các chi bộ, văn bản chỉ đạo `Khối A–E` và cơ sở dữ liệu thành 1 tệp `.zip` duy nhất bàn giao cho đồng chí kế nhiệm.
- **Chuyển kho sang ổ `D:\` / `E:\`:** Dễ dàng đổi nơi chứa kho sang phân vùng dữ liệu lớn hơn mà không mất liên kết tệp trong phần mềm.
- **Tự động sao lưu mỗi lần tắt ứng dụng:** Mỗi khi đóng phần mềm, hệ thống tự động sao lưu xoay vòng cơ sở dữ liệu vào `Backups\auto_backup_YYYYMMDD_HHMMSS.db` (luôn giữ 5 bản mới nhất), giúp khôi phục ngay nếu máy tính gặp trục trặc.

---

## 11. Chính sách Bản quyền (Miễn phí · Dùng thử 90 ngày), Sổ tay PDF & Cập nhật

### 11.1. Bản Miễn Phí Vĩnh Viễn & Dùng Thử Pro 90 Ngày

- **Bản Miễn Phí Vĩnh Viễn (`FREE`):** Đã đáp ứng đầy đủ công tác hằng ngày tại xã/phường — không giới hạn số chi bộ hay số văn bản, AI/OCR đọc và đổi tên chuẩn từng tệp lẻ, tìm kiếm toàn văn FTS5 (`Ctrl+K`), xuất Excel/Word cơ bản và sao lưu tự động.
- **Dùng Thử Pro 90 Ngày (Miễn Phí):** Bấm **`NÂNG CẤP KEY`** (góc dưới bên phải) hoặc **`Hệ thống`** → **`Thông Tin Bản Quyền`** → bấm **`Dùng Thử Pro 90 Ngày (Miễn Phí)`** để trải nghiệm **Quét thư mục hàng loạt**, **AI Nhận Diện Lại**, **Ghép Phụ Lục (AI)**, **Xuất Excel/Word 12 cột không watermark** và **Đóng gói ZIP** trong suốt **3 tháng** (mỗi máy dùng thử 1 lần).
- Hết 90 ngày, phần mềm **tự động chuyển về Bản Miễn Phí** mà **không khóa hay làm mất bất kỳ tệp hồ sơ nào đã lưu**. Nếu có nhu cầu sử dụng Pro lâu dài, đồng chí sao chép **Mã thiết bị (`PXT-...`)** gửi tác giả để kích hoạt bản quyền `1 Năm` (`ACT1Y-...`) hoặc `Vĩnh Viễn` (`ACT-...`).

### 11.2. Xuất Sổ tay PDF & Cập nhật trực tuyến

- **Xuất Sổ tay hướng dẫn PDF:** Vào **`Hệ thống`** → **`Sổ Tay Hướng Dẫn`** → bấm **`Xuất ra PDF`** để lưu bản hướng dẫn chuẩn khổ A4 đọc ngoại tuyến hoặc in phát cho các thành viên UBKT kiêm nhiệm.
- **Tự động cập nhật:** Phần mềm tự kiểm tra phiên bản mới sau khi mở 5 giây (hoặc kiểm tra thủ công tại **`Hệ thống`** → **`Kiểm Tra Cập Nhật`**) qua GitHub Releases với xác thực toàn vẹn SHA-256 an toàn tuyệt đối.

---

## 12. Giải đáp vướng mắc thường gặp (FAQ) & Hỗ trợ kỹ thuật

1. **Một chi bộ đổi tên (sau sáp nhập thôn/khu phố) thì xử lý thế nào?**
   - Vào **`Hệ thống`** → **`Cấu Hình Cán Bộ & Địa Bàn`** để sửa tên hiển thị chi bộ; toàn bộ hồ sơ đã lưu trước đó vẫn giữ nguyên vẹn.
2. **Khi tải file ảnh chụp biên bản họp chi bộ bằng điện thoại, AI đọc chưa hết chữ?**
   - Nên chụp thẳng trang giấy đủ sáng (hoặc dùng ứng dụng scan ra PDF rõ nét). Đồng chí có thể gõ chỉnh nhanh lại Trích yếu/Số ký hiệu trước khi bấm Lưu; phần mềm vẫn tự đổi tên tệp chuẩn theo thông tin đồng chí vừa sửa.
3. **Làm sao tìm nhanh một nghị quyết chi bộ đã lưu từ năm trước khi quên tên tệp?**
   - Nhấn **`Ctrl+K`**, gõ vài từ khóa nằm bên trong nội dung nghị quyết đó (không dấu hoặc có dấu) — công cụ **Tìm kiếm toàn văn FTS5** sẽ tìm trong ruột tệp và hiển thị trích đoạn khớp để đồng chí mở xem ngay.

---

**Liên hệ hỗ trợ kỹ thuật, tập huấn & cấp mã bản quyền Pro:**  
👤 **Đ/c Phạm Xuân Thành**  
📞 **Điện thoại / Zalo:** `0904.917.172`  
📦 **Kênh phát hành & cập nhật chính thức:** [https://github.com/kazumi27861/QuanLyHoSoDiaBan_PXT_Releases/releases](https://github.com/kazumi27861/QuanLyHoSoDiaBan_PXT_Releases/releases)

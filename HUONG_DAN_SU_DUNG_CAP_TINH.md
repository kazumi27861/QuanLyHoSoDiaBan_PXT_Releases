# 📘 HƯỚNG DẪN SỬ DỤNG CHI TIẾT PHẦN MỀM QUẢN LÝ HỒ SƠ ĐỊA BÀN ĐIỆN TỬ (PHẦN 1: DÀNH CHO CẤP TỈNH / THÀNH PHỐ)

**Phiên bản:** `2.5.1` *(Đa cấp UBKT: Tỉnh/TP & Cơ sở Xã/Phường)*  
**Chuẩn nghiệp vụ:** **Quy chế / Hướng dẫn số 08-QC/UBKTTW** của Ủy ban Kiểm tra Trung ương *(áp dụng toàn quốc cho 34 Tỉnh/Thành phố)*  
**Trang phát hành chính thức:** [GitHub Releases — QuanLyHoSoDiaBan_PXT_Releases](https://github.com/kazumi27861/QuanLyHoSoDiaBan_PXT_Releases/releases)  
**Tác giả xây dựng & hỗ trợ kỹ thuật:** Đ/c Phạm Xuân Thành — ĐT/Zalo: `0904.917.172`

> [!IMPORTANT]
> Tài liệu này hướng dẫn đầy đủ quy trình cài đặt, thiết lập, vận hành và bảo trì phần mềm dành riêng cho **Kiểm tra viên, Cán bộ Cơ quan Ủy ban Kiểm tra Tỉnh ủy / Thành ủy** phụ trách theo dõi các địa bàn, đơn vị trực thuộc (Xã, Phường, Đặc khu, Sở/Ngành, Đảng ủy trực thuộc).

---

## Mục Lục

1. [Giới thiệu chung & Căn cứ nghiệp vụ](#1-giới-thiệu-chung--căn-cứ-nghiệp-vụ)
2. [Yêu cầu hệ thống & Cài đặt 1 tệp Setup duy nhất](#2-yêu-cầu-hệ-thống--cài-đặt-1-tệp-setup-duy-nhất)
3. [Khởi tạo hệ thống lần đầu tiên (`FirstRunSetupWizard`)](#3-khởi-tạo-hệ-thống-lần-đầu-tiên)
4. [Cấu trúc Cây Thư Mục 3 Cấp Chuẩn Nghiệp Vụ (08 Nhóm Hồ Sơ)](#4-cấu-trúc-cây-thư-mục-3-cấp-chuẩn-nghiệp-vụ-08-nhóm-hồ-sơ)
5. [Màn hình Tổng quan & Chế độ Xem chi tiết từng Địa bàn](#5-màn-hình-tổng-quan--chế-độ-xem-chi-tiết-từng-địa-bàn)
6. [Quy trình đưa tệp tin vào kho & AI tự động chuẩn hóa tên tệp](#6-quy-trình-đưa-tệp-tin-vào-kho--ai-tự-động-chuẩn-hóa-tên-tệp)
7. [Quét thư mục hàng loạt (`Batch Scan`), AI Nhận diện lại & Ghép Phụ lục (AI)](#7-quét-thư-mục-hàng-loạt-batch-scan-ai-nhận-diện-lại--ghép-phụ-lục-ai)
8. [Tab `Bảng chi tiết`, Tìm kiếm toàn văn FTS5 & Phím tắt](#8-tab-bảng-chi-tiết-tìm-kiếm-toàn-văn-fts5--phím-tắt)
9. [Xuất báo cáo tổng hợp Excel (`.xlsx`) & Word (`.docx`)](#9-xuất-báo-cáo-tổng-hợp-excel-xlsx--word-docx)
10. [Bàn giao / Luân chuyển cán bộ & Sao lưu, Đóng gói dữ liệu](#10-bàn-giao--luân-chuyển-cán-bộ--sao-lưu-đóng-gói-dữ-liệu)
11. [Chính sách Bản quyền, Sổ tay PDF & Tự động cập nhật](#11-chính-sách-bản-quyền-sổ-tay-pdf--tự-động-cập-nhật)
12. [Xử lý sự cố thường gặp (FAQ) & Hỗ trợ kỹ thuật](#12-xử-lý-sự-cố-thường-gặp-faq--hỗ-trợ-kỹ-thuật)

---

## 1. Giới thiệu chung & Căn cứ nghiệp vụ

**Hệ thống Quản lý Cây Thư Mục & Hồ Sơ Địa Bàn Điện Tử (`Phiên bản 2.5.1`)** giúp cán bộ Ủy ban Kiểm tra cấp Tỉnh/Thành phố số hóa, sắp xếp, tra cứu và thống kê toàn bộ văn bản chỉ đạo cũng như hồ sơ theo dõi địa bàn trực tiếp trên máy tính Windows (hoạt động ngoại tuyến 100%, dữ liệu nằm hoàn toàn trên ổ cứng cá nhân).

- **Chuẩn hóa toàn quốc 34 Tỉnh/Thành phố:** Đồng bộ cấu trúc **08 nhóm hồ sơ địa bàn** theo **Quy chế / Hướng dẫn số 08-QC/UBKTTW** của Ủy ban Kiểm tra Trung ương. *(Riêng khi cán bộ chọn địa phương là `Thành phố Hải Phòng`, hệ thống tự động nạp bổ sung chuẩn Quy chế số 01-QC/UBKTTU và gói văn bản chỉ đạo địa phương đặc thù).*
- **Giao diện Nordic dịu mắt (Sáng / Tối):** Chế độ Sáng làm việc ban ngày có độ tương phản cao, nền xám sương dịu mắt; Chế độ Tối (`Nền Tối`) phù hợp làm việc buổi tối.
- **Tích hợp AI Offline + OCR Tesseract + FTS5:** Tự động đọc trang đầu tệp PDF/Word/Ảnh để trích xuất số hiệu, ngày ban hành, trích yếu, định tuyến đúng địa bàn/nhóm mục, đổi tên tệp theo chuẩn hành chính và lập chỉ mục tìm kiếm toàn văn trong ruột văn bản.

---

## 2. Yêu cầu hệ thống & Cài đặt 1 tệp Setup duy nhất

### 2.1. Yêu cầu máy tính

| Thành phần | Yêu cầu tối thiểu | Khuyến nghị |
| :--- | :--- | :--- |
| **Hệ điều hành** | Windows 10 (64-bit) | Windows 10 / Windows 11 (64-bit) |
| **Bộ vi xử lý (CPU)** | Intel Core i3 hoặc tương đương | Core i5 trở lên (OCR & FTS5 nhanh hơn) |
| **RAM** | 4 GB | 8 GB trở lên |
| **Ổ cứng trống** | 1,5 GB cho bộ cài & kho ban đầu | Tùy dung lượng kho hồ sơ lưu trữ thực tế |
| **Phần mềm hỗ trợ** | Không cần cài Python hay Tesseract riêng | Tích hợp sẵn PDF viewer, Office/Word/Excel export & Tesseract OCR |

### 2.2. Các bước cài đặt từ `Setup_QuanLyHoSoDiaBan_PXT.exe`

Phần mềm được đóng gói gọn trong **1 tệp cài đặt duy nhất**: `Setup_QuanLyHoSoDiaBan_PXT.exe` tải từ [GitHub Releases](https://github.com/kazumi27861/QuanLyHoSoDiaBan_PXT_Releases/releases).

1. Nhấp đúp chuột chạy tệp `Setup_QuanLyHoSoDiaBan_PXT.exe`.
2. Nếu Windows Defender SmartScreen hiện cảnh báo tệp tải từ Internet, bấm **`More info`** → **`Run anyway`**.
3. Chọn thư mục cài đặt (mặc định: `C:\QuanLyHoSoDiaBan_PXT` hoặc chọn ổ `D:\` nếu muốn lưu kho trực tiếp sang ổ dữ liệu).
4. Bấm **`Install`** và chờ tiến trình giải nén hoàn tất, sau đó tick **`Khởi chạy phần mềm`** → **`Finish`**.

> [!IMPORTANT]
> **Khi nâng cấp từ phiên bản cũ lên bản mới:** Chỉ cần chạy trực tiếp `Setup_QuanLyHoSoDiaBan_PXT.exe` **cài đè vào đúng thư mục cũ**. Trình cài đặt tự động giữ nguyên 100% cơ sở dữ liệu (`ho_so_dia_ban.db`), toàn bộ kho tệp (`KHO_HO_SO_DIA_BAN_PXT`), tệp bản quyền (`license.lic`) và thư mục sao lưu (`Backups`).

---

## 3. Khởi tạo hệ thống lần đầu tiên

Ở lần mở đầu tiên sau khi cài mới, hộp thoại **Thiết Lập Thông Tin Cán Bộ & Địa Bàn Lần Đầu** sẽ xuất hiện gồm **2 Tab**:

### Tab 1: Thông Tin Cán Bộ & Chọn Tỉnh/Thành phố

1. **Chọn cấp đơn vị sử dụng phần mềm:** Tick chọn **`UBKT Cấp Tỉnh / Thành phố — 8 nhóm chuẩn Hướng dẫn 08-QC/UBKTTW cho từng địa bàn`**.
2. **Điền thông tin cán bộ:**
   - **Họ và tên Cán bộ (`*`):** Nhập đầy đủ họ tên kiểm tra viên (bắt buộc).
   - **Chức danh / Ngạch:** Ví dụ `Kiểm tra viên`, `Kiểm tra viên chính`, `Phó Trưởng phòng`...
   - **Phòng công tác:** Ví dụ `Phòng Nghiệp vụ I`.
   - **Tỉnh / Thành phố:** Chọn đúng tỉnh/thành phố công tác trong danh sách **34 Tỉnh / Thành phố** trên toàn quốc. Hệ thống sẽ tự cập nhật tên **Cơ quan đơn vị** (ví dụ `Cơ quan UBKT Tỉnh ủy ...`) và tự ẩn các quy chế địa phương không liên quan.
   - **Số điện thoại / Zalo (`*`):** Nhập số liên hệ để đồng bộ vào biểu mẫu xuất báo cáo và hỗ trợ kỹ thuật.

### Tab 2: Danh Sách Địa Bàn Phụ Trách

Khai báo toàn bộ các địa bàn, đơn vị được Thường trực / Lãnh đạo phòng phân công theo dõi (ví dụ: `Đảng bộ phường Hoàn Kiếm`, `Đảng bộ xã Đông Anh`, `Sở Nội vụ`...).

- **Thêm từng dòng:** Nhập **Tên Địa bàn đầy đủ**, **Tên hiển thị ngắn** (hiện trên biểu đồ 3D & cây thư mục) và **Mã viết tắt**.
- **Nhập hàng loạt cực nhanh:** Dùng nút **Nhập nhanh danh sách nhiều dòng** (dán mỗi địa bàn 1 dòng từ Word/Excel) — hệ thống tự sinh mã định danh `DB01_...`, `DB02_...` không trùng lặp.
- Bấm **`HOÀN TẤT THIẾT LẬP & VÀO HỆ THỐNG`**. Phần mềm tự động khởi tạo cây thư mục 3 cấp trên ổ cứng và sẵn sàng sử dụng ngay.

> [!TIP]
> Nếu sau này được phân công thêm hoặc đổi địa bàn phụ trách, đồng chí vào menu **`Hệ thống`** (icon bánh răng) → **`Cấu Hình Cán Bộ & Địa Bàn`** để cập nhật lại bất cứ lúc nào.

---

## 4. Cấu trúc Cây Thư Mục 3 Cấp Chuẩn Nghiệp Vụ (08 Nhóm Hồ Sơ)

```text
KHO_HO_SO_DIA_BAN_PXT/
├── VB00_Văn bản lãnh đạo, chỉ đạo/                      # Kho dùng chung (lưu 1 bản duy nhất)
│   ├── A. VĂN BẢN TRUNG ƯƠNG/
│   │   ├── A.1. Điều lệ, NQ, QĐ, KL của BCH TW, Bộ Chính trị, Ban Bí thư/
│   │   └── A.2. Quy chế, Quyết định, Hướng dẫn của UBKT Trung ương/
│   ├── B. VĂN BẢN THÀNH ỦY HẢI PHÒNG/                   # (Cấp ủy Tỉnh/Thành ủy)
│   └── C. VĂN BẢN UBKT THÀNH ỦY/                        # (UBKT Tỉnh/Thành ủy)
│       ├── C.1. Quy chế, Quy định, Hướng dẫn nghiệp vụ/
│       ├── C.2. Chương trình, Kế hoạch kiểm tra, giám sát năm/
│       ├── C.3. Thông báo phân công, chỉ đạo/
│       └── C.4. Công văn chỉ đạo, đôn đốc/
│
├── DB01_<Tên Địa Bàn 01>/                               # Mỗi địa bàn có đủ 08 nhóm chuẩn
│   ├── 1. VĂN BẢN PHÂN CÔNG (Mục a - QC01)/
│   ├── 2. TÀI LIỆU THEO DÕI, NẮM TÌNH HÌNH (Mục b - QC01)/
│   │   ├── 2.1. Văn bản cơ bản, Quy chế làm việc/
│   │   ├── 2.2. Báo cáo của cấp ủy địa bàn, tình hình KT-XH/
│   │   ├── 2.3. Kết quả các NQ, KL, QĐ của Đảng/
│   │   ├── 2.4. Phục vụ Giám sát thường xuyên (GSTX)/
│   │   ├── 2.5. Thông tin dư luận, báo chí, phản ánh/
│   │   └── 2.6. Chương trình, Kế hoạch/
│   ├── 3. HỒ SƠ CÁN BỘ DIỆN BTV QUẢN LÝ (Mục b-c - Bảo mật)/
│   │   ├── 3.1. Cán bộ diện BTV Thành ủy quản lý/
│   │   ├── 3.2. Cán bộ diện BTV Đảng ủy quản lý/
│   │   ├── 3.3. Kê khai tài sản, thu nhập/
│   │   └── 3.4. Kiểm điểm, đánh giá, nhận xét cán bộ hằng năm/
│   ├── 4. HỒ SƠ CÁC CUỘC KT, GS, THI HÀNH KỶ LUẬT (Mục b-d - QC08)/
│   │   ├── 4.1. Hồ sơ các cuộc Kiểm tra, Giám sát, XLKL/
│   │   ├── 4.2. Hồ sơ Thẩm định nhân sự, Khen thưởng/
│   │   └── 4.3. Giải quyết khiếu nại, tố cáo/
│   ├── 5. BÁO CÁO THAM MƯU & ĐƠN THƯ (Mục c - QC01)/
│   │   ├── 5.1. Báo cáo tham mưu của cán bộ địa bàn (Ngày, Tuần, Tháng, Năm)/
│   │   ├── 5.2. Báo cáo tham mưu xử lý Đơn thư/
│   │   └── 5.3. Đơn thư khiếu nại, tố cáo, phản ánh (gồm cả chưa giải quyết)/
│   ├── 6. VĂN BẢN, Ý KIẾN CHỈ ĐẠO CỦA LÃNH ĐẠO (Mục d - QC01)/
│   ├── 7. TÀI LIỆU THAM MƯU DỰ HỌP & CHUYỂN ĐẾN (Mục d-g - QC01)/
│   │   ├── 7.1. Giấy mời, Tài liệu dự họp Cấp ủy địa bàn/
│   │   └── 7.2. Tài liệu UBKT và cơ quan cấp trên chuyển đến/
│   └── 8. KẾT LUẬN KT, TT, KIỂM TOÁN & HỒ SƠ KHÁC (Mục e - QC01)/
│       ├── 8.1. Kết luận Kiểm tra, Thanh tra, Kiểm toán, Điều tra/
│       ├── 8.2. Tài liệu Mật - Tối mật & Hồ sơ khác/
│       └── 8.3. Văn bản nhận xét hằng năm của đơn vị (Trước 05-12)/
│
└── DB99_Mục khác (ngoài địa bàn)/                       # Cách ly tệp đưa nhầm địa bàn để rà soát
```

> [!NOTE]
> Tên thư mục vật lý được giữ đồng nhất với cấu trúc lõi của phần mềm và thay ký tự `/` bằng `-` để bảo đảm an toàn tuyệt đối trên hệ thống tệp Windows.

---

## 5. Màn hình Tổng quan & Chế độ Xem chi tiết từng Địa bàn

```mermaid
flowchart LR
    A["Tổng quan toàn kho (Stage 0)\n4 KPI + Biểu đồ tròn 3D"] -->|"Nhấp lát cắt 3D / Legend / Cây thư mục"| B["Chi tiết Địa bàn (Stage 1 Drill-Down)\nMini Donut + Biểu đồ cột 3D 8 nhóm + Bảng gọn"]
    B -->|"Bấm 'Phóng to bảng'"| C["Bảng toàn màn hình\nTra cứu dày đặc"]
    B -->|"Bấm 'Quay lại tổng quan'"| A
    A <-->|"Nút 'Bảng chi tiết' hoặc Ctrl+D"| D["Tab Bảng Chi Tiết\nQuét lô + Xuất Báo Cáo + Hệ thống"]
```

### 5.1. Màn hình Tổng quan toàn kho (Stage 0)

- **4 Thẻ chỉ số KPI phía trên:** `Tổng hồ sơ lưu trữ`, `Hồ sơ các địa bàn`, `Văn bản chỉ đạo`, và `Dung lượng kho số (MB)` kèm số nhánh thư mục đã có hồ sơ.
- **Biểu đồ tròn 3D phân bố theo địa bàn:** Kéo chuột để xoay góc nhìn 3D, xem trực tiếp tỷ lệ % từng địa bàn và nhấp vào lát cắt hoặc dòng chú thích (Legend) bên phải để đi sâu vào địa bàn đó.
- **Thanh tìm kiếm trên cùng & Lọc thời gian:** Hỗ trợ lọc nhanh theo **Năm** / **Tháng**, gõ tìm trực tiếp hoặc bấm **`Ctrl+K`**, và chuyển đổi giao diện Sáng/Tối bằng nút **`Nền Tối`** / **`Nền Sáng`**.

### 5.2. Màn hình Chi tiết Địa bàn (Stage 1 Drill-Down)

Khi chọn một địa bàn bất kỳ:

1. **Biểu đồ tròn 3D thu nhỏ (`Tỷ lệ địa bàn`)** bên trái và **Biểu đồ cột 3D nhóm hồ sơ** (08 nhóm) bên phải.
   - Có nút chuyển nhanh góc trên bên phải: **`Theo thứ tự nhóm`** (cố định `1 → 8`) và **`Theo số lượng giảm dần`** để ưu tiên nhìn nhóm có nhiều hồ sơ nhất.
   - Nhấp vào từng cột trên biểu đồ cột 3D để lọc nhanh bảng văn bản bên dưới đúng theo nhóm đó (nhấp lại hoặc xóa lọc để xem cả 8 nhóm).
2. **Bảng danh sách hồ sơ gọn bên dưới:**
   - **Mặc định sắp xếp `Ngày VB: Mới -> Cũ`:** Các văn bản mới ban hành luôn nổi lên trên đầu để kiểm tra viên nắm tình hình tức thời. Có thể đổi sang `Ngày VB: Cũ -> Mới` hoặc `Mới nạp lên đầu` tại mục **`Sắp xếp:`**.
   - **Nút `Thu gọn bảng` / `Phóng to bảng`:** Cho phép thu gọn bảng để tập trung xem biểu đồ hoặc bấm **`Phóng to bảng`** để ẩn tạm biểu đồ, mở rộng bảng danh sách chiếm trọn chiều cao màn hình khi rà soát hàng trăm hồ sơ.
   - **Thao tác từng dòng:** Nhấp đúp vào bất kỳ dòng nào để mở trực tiếp tệp Word/PDF; cột **`Thao Tác`** có sẵn 4 biểu tượng nhanh: **Xem tệp**, **Mở thư mục chứa tệp**, **Sửa thông tin**, **Xóa**.

---

## 6. Quy trình đưa tệp tin vào kho & AI tự động chuẩn hóa tên tệp

### 6.1. Ba cách đưa văn bản vào phần mềm

1. **Bấm nút `Tải tệp lên`** trên thanh tiêu đề (hoặc nhấn phím tắt **`Ctrl+N`**).
2. **Kéo-thả trực tiếp tệp** (`PDF`, `.docx`, `.doc`, `.xlsx`, `.xls`, ảnh chụp `.png/.jpg`) từ Desktop/Zalo/Thư mục vào thẳng cửa sổ phần mềm hoặc vào khung đứt nét trong hộp thoại `Tải Tệp Lên`.
3. **Nạp nhiều tệp một lúc bằng `Quét Thư Mục`** (xem chi tiết tại [Mục 7](#7-quét-thư-mục-hàng-loạt-batch-scan-ai-nhận-diện-lại--ghép-phụ-lục-ai)).

### 6.2. AI tự động đọc, phân loại & đặt tên tệp theo tiêu chuẩn

Ngay khi chọn hoặc kéo-thả tệp vào hộp thoại `Tải Tệp Lên`, AI Offline (kèm Tesseract OCR cho file scan/ảnh) — hoặc Gemini Vision nếu đồng chí có nhập Gemini API Key tùy chọn — sẽ chạy ở luồng nền và tự động hoàn tất 4 việc:

1. **Trích xuất siêu dữ liệu trang 1:** Bóc tách chuẩn xác **Số / Ký hiệu văn bản** (ví dụ `125-BC/ĐU`), **Ngày ban hành** (`DD/MM/YYYY`) và **Trích yếu nội dung** đầy đủ.
2. **Định tuyến đúng Địa bàn & Nhóm hồ sơ:** Đối chiếu văn bản với danh sách Địa bàn phụ trách và 08 nhóm nghiệp vụ để chọn đúng thư mục con 3 cấp.
   - Nếu văn bản thuộc kho chỉ đạo dùng chung (`TW`, `Tỉnh ủy/Thành ủy`, `UBKT`), AI đưa về `VB00_Văn bản lãnh đạo, chỉ đạo`.
   - Nếu văn bản mang tên một xã/phường **ngoài danh sách địa bàn đồng chí phụ trách**, hệ thống bật cảnh báo đỏ và tự chuyển vào **`DB99_Mục khác (ngoài địa bàn)`** kèm nút **`Thêm "<tên địa bàn>" vào địa bàn theo dõi`** nếu đồng chí thực sự phụ trách mới.
3. **Tự động đổi tên tệp chuẩn hành chính:** Chuẩn hóa tên tệp lưu trữ theo quy tắc **`[Số ký hiệu] - [Nội dung vắn tắt].ext`** (giữ nguyên các từ viết tắt `UBND`, `UBKT`, `BCH`, `TW`; thay `/` bằng `-` hợp lệ trên Windows; hiển thị trước toàn bộ đường dẫn lưu thực tế trong khung xem trước).
4. **Tùy chọn xóa tệp gốc an toàn:** Tick **`Xóa tệp gốc sau khi nạp thành công`** nếu muốn dọn gọn tệp ngoài Desktop sau khi phần mềm đã sao chép và ghi CSDL xong *(tệp gốc đang mở trong Word/PDF sẽ được nhắc đóng rồi thử xóa lại, không bao giờ mất dữ liệu)*.

Bấm **`Lưu Hồ Sơ Vào Thư Mục Này`** để hoàn tất. Phần mềm cũng tự lập chỉ mục toàn văn FTS5 ngay cho tệp vừa lưu.

---

## 7. Quét thư mục hàng loạt (`Batch Scan`), AI Nhận diện lại & Ghép Phụ lục (AI)

### 7.1. Quét thư mục PDF / Ảnh thông minh (`Batch Scan`) — Tính năng Pro

Phù hợp khi đồng chí có sẵn cả thư mục chứa hàng chục đến hàng trăm công văn, báo cáo cần đưa vào kho cùng lúc:

1. Tại tab **`Bảng chi tiết`**, bấm nút **`Quét Thư Mục`** (nên chọn quét theo **từng thư mục nhỏ** hoặc quét **cả cây thư mục con**).
2. AI tự động duyệt từng tệp: đọc OCR/text trang 1, nhận diện đúng địa bàn & 08 nhóm mục, kiểm tra **chống nạp trùng lặp**, chuẩn hóa tên tệp `[Số hiệu] - [Tên công văn]`, sao chép vào cây thư mục 3 cấp và lập chỉ mục FTS5 hàng loạt.
3. Kết thúc quét, bảng thống kê hiển thị rõ số tệp thành công, số tệp trùng lặp đã xử lý và cảnh báo các tệp ngoài địa bàn (`DB99`).

### 7.2. AI Nhận Diện Lại

Nếu có hồ sơ cũ trước đây bị đặt tên chung chung hoặc tên mã máy (ví dụ `scan_001.pdf`), đồng chí tích chọn các dòng đó trong tab `Bảng chi tiết` rồi bấm **`AI Nhận Diện Lại`** (hoặc bấm chuột phải vào 1 dòng → **`AI nhận diện lại tệp hồ sơ này`**). Hệ thống sẽ đọc lại nội dung trang 1, cập nhật Số hiệu, Ngày VB, Trích yếu, đổi lại tên tệp chuẩn trên ổ cứng và sắp xếp đúng vị trí thư mục.

### 7.3. Ghép Phụ Lục (AI)

Khi một báo cáo hoặc quyết định có các tệp phụ lục, biểu mẫu đi kèm (được đánh dấu hoặc có tên chứa `Phụ lục`), đồng chí bấm nút **`Ghép Phụ Lục (AI)`**:

- Hệ thống tự động dò tìm mối liên hệ giữa phụ lục và văn bản chính, đổi ký hiệu thành `(PL1)`, `(PL2)`... và **gom thụt lề (`↳ 📎 Phụ lục...`) nằm ngay bên dưới văn bản gốc** trong bảng danh mục để theo dõi trọn bộ hồ sơ không bị thất lạc.

---

## 8. Tab `Bảng chi tiết`, Tìm kiếm toàn văn FTS5 & Phím tắt

### 8.1. Thanh công cụ & Menu `Hệ thống`

Trong tab **`Bảng chi tiết`**, thanh công cụ phía trên được tinh gọn với **3 nút tác vụ chính** bên ngoài (`Tải Tệp Lên`, `Quét Thư Mục`, `Xuất Báo Cáo`) và nút bánh răng **`Hệ thống`** chứa các công cụ quản trị:

- **`Xem Chi Tiết (Ctrl+I)`**: Mở/tắt khung **Chi Tiết & AI Inspector** ở cạnh phải màn hình (xem tóm tắt nội dung trang 1, đường dẫn vật lý, trạng thái hồ sơ).
- **`Bàn Giao Cán Bộ`**: Mở hộp thoại bàn giao hồ sơ cán bộ khi luân chuyển địa bàn.
- **`Sao Lưu & Đóng Gói ZIP`**: Sao lưu CSDL, khôi phục, đổi ổ đĩa kho (`D:\`, `E:\`) và xuất gói ZIP.
- **`Cấu Hình Cán Bộ & Địa Bàn`**: Sửa thông tin kiểm tra viên, chuyển cấp đơn vị, thêm/sửa danh sách địa bàn và nhập **Gemini API Key** (tùy chọn nâng cao).
- **`Lập chỉ mục tìm kiếm toàn văn (FTS5)`**: Chủ động quét lập chỉ mục toàn bộ kho văn bản để tìm kiếm trong ruột tệp.
- **`Thông Tin Bản Quyền` / `Kiểm Tra Cập Nhật` / `Sổ Tay Hướng Dẫn` / `Thông Tin Phần Mềm`**.

### 8.2. Tìm kiếm toàn văn FTS5 trong ruột tệp PDF / Word

Ngoài tìm theo **Tên văn bản**, **Số hiệu**, **Mã hồ sơ**, phần mềm trang bị động cơ **SQLite FTS5** (tự động chạy nền sau khi mở ứng dụng 4 giây, hỗ trợ cả chữ **không dấu** và **OCR 2 trang đầu cho PDF scan**):

- Gõ từ khóa bất kỳ (kể cả nội dung chỉ xuất hiện ở trang 2, trang 3 bên trong ruột tệp PDF/Word) vào ô **Tìm nhanh** ở `Tổng quan`, ô lọc của `Bảng chi tiết` hoặc bảng lệnh **`Ctrl+K`**.
- Trên **`Ctrl+K`**, các kết quả khớp từ nội dung bên trong văn bản sẽ hiển thị kèm trích đoạn **`· [Nội dung]: ...`** giúp nhận biết ngay trước khi nhấp mở tệp.

### 8.3. Bảng Phím tắt thao tác nhanh

| Phím tắt | Chức năng |
| :--- | :--- |
| <kbd>Ctrl+K</kbd> | Mở Bảng lệnh nhanh (Tìm kiếm toàn văn FTS5, nhảy nhanh tới địa bàn, gọi lệnh tức thì) |
| <kbd>Ctrl+N</kbd> | Mở hộp thoại **Tải Tệp Lên** để nạp văn bản mới |
| <kbd>Ctrl+F</kbd> | Đưa con trỏ thẳng vào ô **Tìm nhanh** đang hiển thị |
| <kbd>Ctrl+D</kbd> | Chuyển đổi qua lại giữa chế độ **Tổng quan** và **Bảng chi tiết** |
| <kbd>Ctrl+I</kbd> | Bật / tắt khung **Xem Chi Tiết & AI Inspector** ở cạnh phải |
| <kbd>Esc</kbd> | Đóng hộp thoại tìm nhanh / xóa từ khóa hoặc bỏ chọn dòng đang bôi đen |

> [!TIP]
> **Menu chuột phải trên từng dòng bảng:** Hỗ trợ tích chọn nhanh nhiều dòng đang bôi đen, **Mở tệp tin**, **Mở vị trí tệp trên ổ cứng**, **Sửa thông tin**, **Thêm phụ lục kèm theo**, **AI nhận diện lại**, **Đổi trạng thái hồ sơ** hàng loạt (`Đang xử lý` / `Đã hoàn thành` / `Lưu hồ sơ`), **Bàn giao cán bộ (Mục 3)** và **Xóa hồ sơ**.

---

## 9. Xuất báo cáo tổng hợp Excel (`.xlsx`) & Word (`.docx`)

Tại nút **`Xuất Báo Cáo`** ở tab `Bảng chi tiết`, hệ thống xuất danh mục đúng theo phạm vi **Địa bàn**, **Nhóm mục** và bộ lọc thời gian/từ khóa đồng chí đang chọn:

- **Xuất Excel (`.xlsx`):** Tự động định dạng bảng kẻ ô chuẩn hành chính, phân tách tiêu đề quy chuẩn (**Quy chế / Hướng dẫn số 08-QC/UBKTTW**, hoặc kèm `01-QC/UBKTTU` nếu chọn Hải Phòng).
  - *Bản Miễn phí:* Xuất danh mục cơ bản kèm ghi chú chế độ Miễn phí.
  - *Bản Pro (Dùng thử 90 ngày hoặc Key Pro):* Xuất **đầy đủ 12 cột chuẩn nghiệp vụ** không có dòng ghi chú dùng thử.
- **Xuất Word (`.docx`):** Xuất **khổ giấy ngang Landscape** chuẩn tỷ lệ văn bản Đảng, tự động điền địa danh ngày tháng lập biểu theo đúng **Tỉnh / Thành phố** đang chọn và tạo khung ký tên **`THỦ TRƯỞNG ĐƠN VỊ`** (bên trái) & **`NGƯỜI LẬP BIỂU`** (bên phải).

---

## 10. Bàn giao / Luân chuyển cán bộ & Sao lưu, Đóng gói dữ liệu

### 10.1. Bàn giao / Luân chuyển cán bộ

Phục vụ **Quy định 08-QC/UBKTTW** khi cán bộ kiểm tra chuyển địa bàn phụ trách hoặc đối tượng giám sát thuộc **Mục 3 (Hồ sơ cán bộ diện BTV quản lý)** được điều động sang địa phương khác:

- Vào **`Hệ thống`** → **`Bàn Giao Cán Bộ`** (hoặc chuột phải vào hồ sơ Mục 3 → **`Bàn giao / Luân chuyển cán bộ sang địa bàn khác`**) để chuyển hồ sơ sang địa bàn đích mới đồng thời ghi nhận lịch sử luân chuyển.
- Để bàn giao toàn bộ hồ sơ của một địa bàn cho kiểm tra viên khác nhận nhiệm vụ, vào **`Sao Lưu & Đóng Gói ZIP`** để đóng gói trọn vẹn kho tệp kèm danh mục CSDL thành 1 tệp `.zip`.

### 10.2. Chuyển ổ lưu kho & Tự động sao lưu an toàn

- **Chuyển ổ lưu kho (`C:\` → `D:\` / `E:\`):** Trong **`Sao Lưu & Đóng Gói ZIP`**, chọn thư mục kho mới trên ổ dữ liệu; phần mềm tự đồng bộ đường dẫn vật lý trong CSDL và cập nhật vị trí chỉ mục FTS5.
- **Tự động sao lưu xoay vòng khi đóng phần mềm:** Mỗi lần đồng chí thoát ứng dụng, hệ thống tự động tạo bản sao lưu nóng SQLite (`Backups\auto_backup_YYYYMMDD_HHMMSS.db`) và giữ lại **5 bản gần nhất** để phòng ngừa sự cố mất điện hoặc hỏng ổ cứng.

---

## 11. Chính sách Bản quyền, Sổ tay PDF & Tự động cập nhật

### 11.1. Bảng so sánh Bản Miễn Phí (FREE) & Bản PRO

| Nhóm tính năng | Bản Miễn Phí Vĩnh Viễn (`FREE`) | Bản `PRO` (Dùng thử 90 ngày / Key) |
| :--- | :---: | :---: |
| Số lượng địa bàn, hồ sơ & dung lượng lưu trữ | Không giới hạn | Không giới hạn |
| Cây thư mục 3 cấp chuẩn 08-QC/UBKTTW & 34 Tỉnh/TP | Đầy đủ | Đầy đủ |
| Đưa từng tệp vào + AI Offline/OCR đọc & đổi tên tệp chuẩn | Đầy đủ | Đầy đủ |
| Tìm kiếm toàn văn FTS5 trong ruột PDF/Word & `Ctrl+K` | Đầy đủ | Đầy đủ |
| Xuất danh mục Excel/Word | Cơ bản (kèm ghi chú Free) | Chuẩn 12 cột đầy đủ (không watermark) |
| Quét thư mục hàng loạt (`Batch Scan`) | — | Không giới hạn |
| `AI Nhận Diện Lại` hàng loạt & `Ghép Phụ Lục (AI)` | — | Đầy đủ |
| Bàn giao / Luân chuyển & Đóng gói ZIP | — | Đầy đủ |
| Thay đổi ổ đĩa lưu trữ kho (`C:\` → `D:\`) | — | Đầy đủ |

### 11.2. Kích hoạt Dùng thử Pro 90 ngày miễn phí

1. Bấm nút **`NÂNG CẤP KEY`** (góc dưới bên phải) hoặc **`Hệ thống`** → **`Thông Tin Bản Quyền`**.
2. Bấm **`Dùng Thử Pro 90 Ngày (Miễn Phí)`** để mở khóa ngay toàn bộ tính năng Pro trong **90 ngày** (mỗi máy tính sử dụng 1 lần).
3. Khi hết hạn 90 ngày, phần mềm tự động chuyển về **Bản Miễn Phí Vĩnh Viễn**; **toàn bộ hồ sơ, cây thư mục và CSDL của đồng chí được bảo toàn 100%**. Để tiếp tục dùng Pro lâu dài, đồng chí gửi **Mã thiết bị (`PXT-...`)** cho tác giả để nhận mã kích hoạt `1 Năm` (`ACT1Y-...`) hoặc `Vĩnh Viễn` (`ACT-...`).

### 11.3. Xuất Sổ tay hướng dẫn ra PDF & Tự động cập nhật

- **Xuất Sổ tay PDF:** Mở **`Hệ thống`** → **`Sổ Tay Hướng Dẫn`** → bấm nút **`Xuất ra PDF`** ở chân hộp thoại để lưu thành tệp `Huong_Dan_Su_Dung_PXT_Ver251.pdf` chuẩn khổ A4 phục vụ tập huấn hoặc in lưu hành.
- **Thông Tin Phần Mềm:** Mở **`Hệ thống`** → **`Thông Tin Phần Mềm`** để kiểm tra nhanh số phiên bản, Mã thiết bị, trạng thái bản quyền và thông tin tác giả.
- **Tự động cập nhật:** Mỗi khi mở ứng dụng (sau 5 giây) nếu máy có kết nối Internet, phần mềm tự kiểm tra bản mới từ GitHub Releases (im lặng hoàn toàn khi ngoại tuyến hoặc đã ở bản mới nhất). Đồng chí cũng có thể kiểm tra thủ công qua **`Hệ thống`** → **`Kiểm Tra Cập Nhật`**.

---

## 12. Xử lý sự cố thường gặp (FAQ) & Hỗ trợ kỹ thuật

1. **Tải tệp lên nhưng báo không xóa được tệp gốc:**
   - Do tệp PDF/Word đó đang mở ở phần mềm khác (Word, Adobe Reader, Foxit, trình duyệt). Hãy đóng cửa sổ đang mở tệp rồi bấm thử lại; tệp đã lưu vào kho hoàn toàn an toàn.
2. **Tệp PDF scan ảnh chưa tìm được chữ bên trong bằng `Ctrl+K`:**
   - Đợi luồng lập chỉ mục nền chạy xong hoặc vào **`Hệ thống`** → **`Lập chỉ mục tìm kiếm toàn văn (FTS5)`** để quét OCR lại cho tệp scan. Lưu ý ảnh chụp quá mờ, nghiêng nhiều có thể làm giảm độ chính xác OCR.
3. **Đổi sang máy tính mới có giữ được dữ liệu không?**
   - Có. Chỉ cần sao chép toàn bộ thư mục chứa `ho_so_dia_ban.db` và `KHO_HO_SO_DIA_BAN_PXT` (hoặc dùng gói ZIP từ chức năng `Sao Lưu & Đóng Gói ZIP`) sang máy mới, sau đó vào **`Hệ thống`** → **`Cấu Hình`** cập nhật lại đường dẫn kho. *(Nếu máy mới khác phần cứng, gửi Mã thiết bị mới để tác giả hỗ trợ cấp lại key theo chính sách bản quyền).*

---

**Liên hệ hỗ trợ kỹ thuật, tập huấn & cấp mã bản quyền Pro:**  
👤 **Đ/c Phạm Xuân Thành**  
📞 **Điện thoại / Zalo:** `0904.917.172`  
📦 **Kênh phát hành & cập nhật chính thức:** [https://github.com/kazumi27861/QuanLyHoSoDiaBan_PXT_Releases/releases](https://github.com/kazumi27861/QuanLyHoSoDiaBan_PXT_Releases/releases)

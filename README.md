# ExpenseGuard – Hệ thống Phân tích Chi phí, Lá chắn Thuế TNDN & Giả lập Dòng tiền Ứng dụng AI

**ExpenseGuard** là nền tảng phân tích chi phí, kiểm soát ngân sách, bảo vệ lá chắn thuế TNDN (20%), phát hiện gian lận nội bộ và mô phỏng dòng tiền dành cho doanh nghiệp vừa và nhỏ (**SME**) tại Việt Nam. Hệ thống kết hợp **Deterministic Rule Engine**, **Google Gemini 2.5 Flash (Batch JSON + Vision OCR)** và **Thuật toán Kiểm toán Thuế – Tài chính** với cơ chế con người kiểm soát (**Human-in-the-Loop**).

- **Trải nghiệm trực tuyến (Live Web App 24/7):** https://expenseguard-sme.streamlit.app/

---

## Tính năng nổi bật

1. **Chuẩn hóa 5 định dạng chứng từ & Lõi Hybrid AI 3 Lớp (`~1,3 – 2,0 giây / 100 giao dịch`, độ chính xác `99,0%`):**
   - Đọc trực tiếp **Excel (`.xlsx`)**, **CSV (`.csv`)**, **Bảng kê PDF (`.pdf`)**, **Ảnh chụp hóa đơn bán lẻ (`.png`/`.jpg` – Gemini Vision OCR)** và **Hóa đơn điện tử gốc (`.xml` chuẩn Thông tư 78)**.
   - Tự động lọc sạch 100% các dòng không phải chi phí thực: *Chuyển khoản nội bộ*, *Tạm ứng nhân viên (TK 141)* và *Giao dịch trùng sao kê*.
   - Phân loại vào **10 nhóm chi phí quản trị chuẩn SME** (ánh xạ tài khoản Thông tư 133 / Thông tư 200), cảnh báo Ngân sách **Xanh / Vàng / Đỏ** và bắt **Biến phí tăng vọt bất thường (`>= 2,5x` trung vị nhóm)** mà không báo giả vào Định phí (lương, thuê nhà).

2. **Kiểm duyệt Con người & Tách Giao dịch Chi gộp (Split Transaction):**
   - Tự động giữ lại các khoản chi lớn (`> 10.000.000 đ`) hoặc nội dung viết tắt mơ hồ (`Độ tự tin AI < 85%`) ở trạng thái **Tạm tính** kèm nhãn giải thích rõ nguyên nhân chờ kế toán xác nhận để **Chốt sổ chính thức**.
   - Hỗ trợ **Tách 1 lệnh chuyển khoản gộp** (VD: *"Ck a Hung grab + an trua doi tac"*) thành 2 khoản mục hạch toán độc lập, tự động bù trừ khớp 100% số tiền sao kê gốc.
   - Cho phép dạy thêm từ khóa viết tắt riêng của từng doanh nghiệp cho AI ghi nhớ theo tài khoản.

3. **Lá chắn Thuế TNDN (20%), Đối chiếu Hóa đơn XML Chuẩn TT78 & Đòi Hóa đơn Zalo 1 Chạm:**
   - Chấm **Điểm An toàn Hồ sơ Thuế (0–100)** theo **Điều 4 Thông tư 96/2015/TT-BTC** & **Nghị định 123/2020/NĐ-CP**; định lượng trực tiếp số tiền **Thuế TNDN (20%) có nguy cơ mất oan** và số tiền thuế cứu lại được nếu thu hồi đủ hóa đơn.
   - **Khớp Hóa đơn điện tử `.xml` 3 chiều tự động:** Bóc tách MST, Số HĐ, Tiền trước thuế, Thuế GTGT, Mã CQT và ghép khớp với giao dịch ngân hàng đang thiếu chứng từ.
   - **Trung tâm Đòi hóa đơn tự động:** Gom nợ hóa đơn theo từng nhân sự và soạn sẵn tin nhắn nhắc Zalo / Email (hỗ trợ Gemini AI biên tập 3 sắc thái văn phong 1 chạm).

4. **Radar Chống "Xé nhỏ Lệnh chi Lách Hạn mức" & Kiểm toán Phần mềm SaaS:**
   - **Thuật toán Cửa sổ trượt 7 ngày (7-Day Sliding Window):** Phát hiện hành vi chia nhỏ khoản chi lớn thành nhiều lệnh chuyển khoản liên tiếp dưới ngưỡng phê duyệt để né trình Giám đốc ký.
   - Quy đổi chi phí thuê bao Phần mềm/Cloud định kỳ ra định mức 12 tháng và thống kê cá nhân tái phạm chi không có hóa đơn.

5. **Phòng Giả lập Điều hành CFO (What-If & Đường băng Tiền mặt 6 Tháng):**
   - Mô phỏng tác động của các kịch bản tái cấu trúc biến phí và biến động doanh thu lên **Dòng tiền ròng hàng tháng** và **Đường băng tiền mặt (Cash Runway)** trong 6 tháng tới.
   - Tích hợp **Cố vấn AI CFO** lập phương án cắt giảm chi phí theo mục tiêu tiết kiệm tháng, **Chatbot `● Hỏi AI CFO`** lưu lịch sử hội thoại theo báo cáo và xuất **Hồ sơ Excel Quản trị 4 Sheet** định dạng chuyên nghiệp.

---

## Cấu trúc Thư mục Dự án

```text
ExpenseGuard/
├── app.py                     # Ứng dụng Web điều hành 5 phân hệ (Streamlit B2B SaaS UI)
├── engine.py                  # Lõi Hybrid AI 3 Lớp, Phân bổ Ngân sách & AI CFO Copilot
├── advanced_analytics.py      # Lá chắn Thuế TNDN, Khớp XML TT78, Radar 7 ngày & Giả lập Runway
├── parsers.py                 # Bộ đọc chuẩn hóa Excel, CSV, PDF & Ảnh hóa đơn (Gemini Vision)
├── db.py                      # Xác thực OTP 6 số, PBKDF2 & Lưu trữ kép (SQLite / Supabase Cloud)
├── exporter.py                # Xuất Hồ sơ Excel Quản trị 4 Sheet định dạng sẵn & CSV UTF-8
├── run_tests.py               # Bộ kiểm thử tự động 9 nhóm kịch bản nghiệp vụ (9/9 PASS)
├── supabase_schema.sql        # Lược đồ PostgreSQL phục vụ triển khai trực tuyến trên Supabase
├── data/                      # Kho dữ liệu mẫu đa định dạng (Excel 100 GD, F&B, PDF, Ảnh, 3 file XML)
└── docs/                      # Báo cáo Tổng kết R&D (.docx) & Bộ 12 Slide Trình bày (.pptx, .html)
```

---

## Hướng dẫn Cài đặt & Khởi chạy

### 1. Cài đặt thư viện
```bash
pip install -r requirements.txt
```

### 2. Cấu hình biến môi trường
Sao chép file `.env.example` thành `.env` và điền khóa kết nối Google Gemini:
```env
GEMINI_API_KEY=your_gemini_api_key_here
GEMINI_MODEL=gemini-2.5-flash
```

### 3. Khởi chạy ứng dụng Web
```bash
python -m streamlit run app.py --server.port 8501
```
Mở trình duyệt tại `http://localhost:8501` và bấm nút **Trải nghiệm ngay với Dữ liệu Mẫu Doanh nghiệp (1 chạm)** để khám phá toàn bộ tính năng.

### 4. Chạy bộ kiểm thử tự động (9/9 Test Cases)
```bash
python run_tests.py
```

---

## Tác giả
- **Lại Trung Lâm** – Giảng viên CNTT, **Rikkei Education**
- **Lĩnh vực nghiên cứu R&D:** Tài chính – Kế toán Doanh nghiệp (Finance & Accounting)
- **Liên hệ:** `laitrunglamjr@gmail.com` | `0855582837`

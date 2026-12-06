import os
import fitz  # PyMuPDF
import pandas as pd
from PIL import Image, ImageDraw, ImageFont

DATA_DIR = r"f:\Nghiên cứu tài thính_Kế toán\ExpenseGuard_PoC\data"
os.makedirs(DATA_DIR, exist_ok=True)


def make_extra_excel():
    budgets = [
        {"Thang": "2026-12", "Phong_Ban": "Nhân sự", "Ma_Nhom": "EXP-01", "Ten_Nhom": "Nhân sự & Phúc lợi", "Han_Muc_VND": 80_000_000},
        {"Thang": "2026-12", "Phong_Ban": "Vận hành", "Ma_Nhom": "EXP-02", "Ten_Nhom": "Mặt bằng & Tiện ích", "Han_Muc_VND": 30_000_000},
        {"Thang": "2026-12", "Phong_Ban": "Marketing", "Ma_Nhom": "EXP-03", "Ten_Nhom": "Marketing & Quảng cáo", "Han_Muc_VND": 25_000_000},
        {"Thang": "2026-12", "Phong_Ban": "Kinh doanh", "Ma_Nhom": "EXP-04", "Ten_Nhom": "Tiếp khách & Công tác", "Han_Muc_VND": 10_000_000},
        {"Thang": "2026-12", "Phong_Ban": "Vận hành", "Ma_Nhom": "EXP-05", "Ten_Nhom": "Công cụ & Phần mềm", "Han_Muc_VND": 12_000_000},
        {"Thang": "2026-12", "Phong_Ban": "Kinh doanh", "Ma_Nhom": "EXP-06", "Ten_Nhom": "Giá vốn / Thuê ngoài", "Han_Muc_VND": 40_000_000},
        {"Thang": "2026-12", "Phong_Ban": "Vận hành", "Ma_Nhom": "EXP-07", "Ten_Nhom": "Logistics & Vận chuyển", "Han_Muc_VND": 8_000_000},
    ]
    txs = [
        ("2026-12-01", "FNB01", 25_000_000, "Thanh toán tiền thuê mặt bằng cửa hàng tháng 12", "Kế toán", "Vận hành", "Có"),
        ("2026-12-01", "FNB02", 4_100_000, "Thanh toán tiền điện EVN cửa hàng tháng 12", "Quản lý", "Vận hành", "Có"),
        ("2026-12-02", "FNB03", 12_500_000, "Nhập hàng hóa nguyên liệu pha chế lô đầu tháng", "Kho", "Kinh doanh", "Có"),
        ("2026-12-02", "FNB04", 8_200_000, "Chạy quảng cáo Facebook Ads khai trương cơ sở 2", "Marketing", "Marketing", "Có"),
        ("2026-12-02", "FNB05", 19_500_000, "Chạy quảng cáo TikTok Ads và booking KOL review", "Marketing", "Marketing", "Có"),
        ("2026-12-02", "FNB06", 62_000_000, "Chi lương nhân viên phục vụ và pha chế T11", "Kế toán", "Nhân sự", "Có"),
        ("2026-12-03", "FNB07", 2_400_000, "Phí giao hàng Giao Hàng Nhanh GHN tuần 1", "Kho", "Vận hành", "Có"),
        ("2026-12-03", "FNB08", 1_500_000, "Gia hạn phần mềm quản lý bán hàng MISA", "Quản lý", "Vận hành", "Có"),
        ("2026-12-03", "FNB09", 9_200_000, "Tiếp khách đối tác nhượng quyền tại nhà hàng", "Giám đốc", "Kinh doanh", "Có"),
        ("2026-12-03", "FNB10", 20_000_000, "Chuyển tiền nội bộ sang tài khoản Techcombank cty", "Kế toán", "Vận hành", "Không"),
        ("2026-12-03", "FNB11", 3_000_000, "Tạm ứng cho nhân viên Lan đi mua vật tư", "LanNV", "Vận hành", "Không"),
        ("2026-12-03", "FNB12", 850_000, "Ck anh Minh grab + cafe trao doi", "MinhKD", "Kinh doanh", "Không"),
    ]
    out_xlsx = os.path.join(DATA_DIR, "chi_phi_thang_12_FNB.xlsx")
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as w:
        pd.DataFrame(txs, columns=["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Nguoi_Chi", "Phong_Ban", "Co_Hoa_Don"]).to_excel(w, sheet_name="Giao_Dich_Chi", index=False)
        pd.DataFrame(budgets).to_excel(w, sheet_name="Ngan_Sach", index=False)
    print("Created:", out_xlsx)


def make_sample_pdf():
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    font_path = "C:\\Windows\\Fonts\\arial.ttf"
    font_bold = "C:\\Windows\\Fonts\\arialbd.ttf"
    page.insert_font(fontname="ar", fontfile=font_path)
    page.insert_font(fontname="arb", fontfile=font_bold)

    page.insert_text((110, 60), "BANG KE CHI PHI THANG 12/2026 (MAU TEST PDF)", fontsize=14, fontname="arb", color=(0.1, 0.21, 0.36))

    rows = [
        ("Ngày", "Nội dung chi phí", "Số tiền (VNĐ)"),
        ("2026-12-01", "Thanh toán tiền thuê văn phòng tháng 12", "22,000,000"),
        ("2026-12-01", "Thanh toán tiền điện EVN tháng 12", "3,250,000"),
        ("2026-12-02", "Nạp tiền chạy quảng cáo Facebook Ads T12", "14,500,000"),
        ("2026-12-02", "Tiếp khách đối tác tại nhà hàng Sen Tây Hồ", "2,800,000"),
        ("2026-12-02", "Gia hạn máy chủ AWS Cloud tháng 12", "3,900,000"),
        ("2026-12-03", "Cước chuyển phát nhanh Viettel Post", "1,150,000"),
        ("2026-12-03", "Chuyển tiền nội bộ sang TK VCB công ty", "30,000,000"),
        ("2026-12-03", "Ck a Hung grab + an trua doi tac", "950,000"),
    ]
    y = 100
    col_x = [40, 140, 440]
    col_w = [100, 300, 115]
    row_h = 28
    for idx, r in enumerate(rows):
        fill = (0.11, 0.21, 0.36) if idx == 0 else ((0.96, 0.97, 0.99) if idx % 2 == 0 else (1, 1, 1))
        txt_col = (1, 1, 1) if idx == 0 else (0.13, 0.13, 0.13)
        fn = "arb" if idx == 0 else "ar"
        for c_i in range(3):
            rect = fitz.Rect(col_x[c_i], y, col_x[c_i] + col_w[c_i], y + row_h)
            page.draw_rect(rect, color=(0.7, 0.75, 0.8), fill=fill, width=0.7)
            page.insert_text((col_x[c_i] + 6, y + 18), r[c_i], fontsize=9.5, fontname=fn, color=txt_col)
        y += row_h

    out_pdf = os.path.join(DATA_DIR, "bang_ke_chi_phi_T12.pdf")
    doc.save(out_pdf)
    doc.close()
    print("Created:", out_pdf)


def make_sample_receipt_image():
    img = Image.new("RGB", (600, 720), color=(255, 255, 255))
    draw = ImageDraw.Draw(img)
    try:
        font_title = ImageFont.truetype("C:\\Windows\\Fonts\\arialbd.ttf", 24)
        font_reg = ImageFont.truetype("C:\\Windows\\Fonts\\arial.ttf", 18)
    except Exception:
        font_title = ImageFont.load_default()
        font_reg = ImageFont.load_default()

    draw.rectangle([20, 20, 580, 700], outline=(30, 58, 138), width=3)
    draw.text((130, 50), "NHÀ HÀNG SEN TÂY HỒ", fill=(27, 54, 93), font=font_title)
    draw.text((160, 90), "PHIẾU THANH TOÁN / HÓA ĐƠN", fill=(80, 80, 80), font=font_reg)
    draw.line([50, 130, 550, 130], fill=(180, 180, 180), width=2)

    lines = [
        "Ngày: 03/12/2026",
        "Khách hàng: Công ty TNHH ABC",
        "Nội dung: Tiếp khách đối tác kinh doanh",
        "--------------------------------------------------",
        "1. Set ăn trưa đối tác (4 suất)     1,400,000 đ",
        "2. Đồ uống & nước suối                250,000 đ",
        "3. Phí dịch vụ & VAT                  200,000 đ",
        "--------------------------------------------------",
        "TỔNG CỘNG THANH TOÁN:             1,850,000 VNĐ",
        "Trạng thái: Đã xuất hóa đơn điện tử",
    ]
    y = 160
    for line in lines:
        draw.text((55, y), line, fill=(30, 30, 30), font=font_reg)
        y += 45

    out_img = os.path.join(DATA_DIR, "hoa_don_tiep_khach_mau.png")
    img.save(out_img)
    print("Created:", out_img)


if __name__ == "__main__":
    make_extra_excel()
    make_sample_pdf()
    make_sample_receipt_image()

import base64
import html as _html
import importlib
import io
import json
import os
import time

import altair as alt
import pandas as pd
from PIL import Image
import streamlit as st
import streamlit.components.v1 as components

import engine as _engine_mod
import db as _db_mod
import parsers as _par_mod
import exporter as _exp_mod
import advanced_analytics as _adv_mod

_APP_MODULE_REV = "2026.12.31.v2"
for _mod in (_engine_mod, _db_mod, _par_mod, _exp_mod, _adv_mod):
    if getattr(_mod, "_LOADED_REV", None) != _APP_MODULE_REV:
        importlib.reload(_mod)
        setattr(_mod, "_LOADED_REV", _APP_MODULE_REV)

from advanced_analytics import (
    ADJUSTABLE_CATS,
    ai_recommend_cost_cuts,
    analyze_tax_shield,
    detect_structuring_and_leaks,
    generate_adaptive_sample_xmls,
    match_xml_invoices_to_transactions,
    parse_einvoice_xml,
    polish_chaser_with_gemini,
    simulate_what_if_runway,
)
from db import (
    append_chat_message,
    authenticate_user,
    change_password,
    clear_user_rules,
    create_guest_user,
    delete_report,
    generate_otp,
    get_chat_messages,
    get_report,
    get_user_by_email,
    get_user_rules,
    init_db,
    is_guest_email,
    is_online_db,
    list_user_reports,
    register_user,
    save_report,
    send_otp_email,
    update_user_profile,
    upsert_user_rule,
)
from engine import (
    CATEGORIES,
    allocate_total_budget,
    ask_cfo_copilot,
    generate_cfo_summary,
    load_env_config,
    process_expenses,
    strip_accents,
    suggest_budget_with_gemini,
)

explain_screen_for_beginner = getattr(
    _engine_mod,
    "explain_screen_for_beginner",
    lambda step_num, context_summary, api_key, model="gemini-2.5-flash": (
        "Hệ thống đang đồng bộ bản cập nhật mới; bạn xem hộp Tóm tắt nhanh ngay đầu màn hình nhé!"
    ),
)

from exporter import export_formatted_excel, export_utf8_csv
from parsers import extract_receipt_with_gemini, parse_excel_or_csv, parse_pdf_transactions

ROLE_PRESETS = [
    "Chủ doanh nghiệp / Giám đốc",
    "Giảng viên CNTT",
    "Kế toán viên",
    "Kế toán trưởng",
    "Trưởng bộ phận",
    "Quản trị viên",
    "Khác (tự nhập)",
]
ORG_PRESETS = [
    "Doanh nghiệp SME",
    "Rikkei Education",
    "Rikkeisoft",
    "Khác (tự nhập)",
]


def image_to_avatar_b64(img_bytes: bytes) -> str:
    img = Image.open(io.BytesIO(img_bytes)).convert("RGB")
    img.thumbnail((160, 160))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("utf-8")


def select_with_custom(label: str, presets: list, current_val: str, key_prefix: str) -> str:
    default_idx = presets.index(current_val) if current_val in presets else len(presets) - 1
    choice = st.selectbox(label, presets, index=default_idx, key=f"{key_prefix}_sel")
    if choice == "Khác (tự nhập)":
        custom_default = "" if current_val in presets else current_val
        return st.text_input(f"Nhập {label.lower()} của bạn", value=custom_default, key=f"{key_prefix}_txt")
    return choice


def build_mini_6row_dataset():
    """Bộ ví dụ siêu gọn đúng 6 dòng để bất kỳ người mới nào nhìn bằng mắt thường cũng hiểu hết hệ thống trong 30 giây."""
    txs = [
        {"Ngay": "2026-12-01", "Ma_GD": "VD01", "So_Tien": 50_000_000, "Noi_Dung_CK": "Chuyển tiền nội bộ sang TK Techcombank công ty", "Nguoi_Chi": "Kế toán", "Phong_Ban": "Vận hành", "Co_Hoa_Don": "Không"},
        {"Ngay": "2026-12-02", "Ma_GD": "VD02", "So_Tien": 25_000_000, "Noi_Dung_CK": "Chạy quảng cáo Facebook Ads chiến dịch tháng 12", "Nguoi_Chi": "LanMKT", "Phong_Ban": "Marketing", "Co_Hoa_Don": "Có"},
        {"Ngay": "2026-12-03", "Ma_GD": "VD03", "So_Tien": 1_350_000, "Noi_Dung_CK": "Ck a Hung grab + an trua doi tac", "Nguoi_Chi": "HùngKD", "Phong_Ban": "Kinh doanh", "Co_Hoa_Don": "Không"},
        {"Ngay": "2026-12-04", "Ma_GD": "VD04", "So_Tien": 5_000_000, "Noi_Dung_CK": "Thuê ngoài freelancer dựng video quảng cáo", "Nguoi_Chi": "LanMKT", "Phong_Ban": "Marketing", "Co_Hoa_Don": "Không"},
        {"Ngay": "2026-12-05", "Ma_GD": "VD05", "So_Tien": 6_000_000, "Noi_Dung_CK": "Tiếp khách đối tác chiến lược đợt 1 tại nhà hàng", "Nguoi_Chi": "TuấnKD", "Phong_Ban": "Kinh doanh", "Co_Hoa_Don": "Có"},
        {"Ngay": "2026-12-06", "Ma_GD": "VD06", "So_Tien": 6_200_000, "Noi_Dung_CK": "Tiếp khách đối tác chiến lược đợt 2 tại nhà hàng", "Nguoi_Chi": "TuấnKD", "Phong_Ban": "Kinh doanh", "Co_Hoa_Don": "Có"},
    ]
    budget_map = {
        "EXP-01": 0, "EXP-02": 0, "EXP-03": 20_000_000, "EXP-04": 15_000_000, "EXP-05": 0,
        "EXP-06": 10_000_000, "EXP-07": 0, "EXP-08": 0, "EXP-09": 0, "EXP-10": 0,
    }
    budgets = [
        {"Thang": "2026-12", "Phong_Ban": "Toàn công ty", "Ma_Nhom": code, "Ten_Nhom": info["name"], "Han_Muc_VND": budget_map.get(code, 0)}
        for code, info in CATEGORIES.items()
    ]
    return pd.DataFrame(txs), pd.DataFrame(budgets)


def build_excel_template_bytes() -> bytes:
    buf = io.BytesIO()
    sample_tx, sample_b = build_mini_6row_dataset()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        sample_tx.to_excel(writer, sheet_name="Giao_Dich_Chi", index=False)
        sample_b.to_excel(writer, sheet_name="Ngan_Sach", index=False)
    return buf.getvalue()


def render_6row_explainer_html() -> str:
    return (
        '<div class="story6-wrap">'
        '<div class="story6-hdr">'
        "<b>Hiểu toàn bộ ExpenseGuard trong 30 giây qua đúng 6 dòng sao kê thực tế:</b>"
        "<span>Bên trái là file ngân hàng gửi về bị lẫn lộn — Bên phải là cách máy tự động bảo vệ túi tiền của bạn.</span>"
        "</div>"
        '<div class="eg-table-wrap" style="margin-bottom:0">'
        '<table class="eg-table story6-table" style="font-size:0.88rem">'
        "<thead><tr>"
        '<th style="width:29%">Dòng sao kê ngân hàng gửi về</th>'
        '<th style="width:26%">Vấn đề dễ mất tiền ngoài đời</th>'
        '<th style="width:45%">ExpenseGuard tự động xử lý ra sao?</th>'
        "</tr></thead><tbody>"
        '<tr><td class="txt"><b>VD01 · 50.000.000 đ</b><br>“Chuyển tiền nội bộ sang TK Techcombank công ty”</td>'
        '<td class="txt">Dễ bị cộng nhầm thành chi phí làm báo cáo sai lệch lớn.</td>'
        '<td class="txt"><span class="pill pill-grey">Tự động gạch bỏ</span> Chỉ là chuyển tiền từ ví trái sang ví phải của bạn, không tính vào tiền đã tiêu.</td></tr>'
        '<tr><td class="txt"><b>VD02 · 25.000.000 đ</b><br>“Chạy quảng cáo Facebook Ads” <i>(Trần giao: 20 triệu)</i></td>'
        '<td class="txt">Cuối tháng mới cộng sổ thì tiền đã tiêu lố mất rồi.</td>'
        '<td class="txt"><span class="pill pill-red">Báo Đỏ tại Bước 1</span> Hú còi vượt kế hoạch <b>125% (+5 triệu)</b> và giữ lại ở Bước 2 vì khoản chi lớn &gt;10 triệu.</td></tr>'
        '<tr><td class="txt"><b>VD03 · 1.350.000 đ</b><br>“Ck a Hung grab + an trua doi tac” <i>(Không hóa đơn)</i></td>'
        '<td class="txt">Ghi tắt lại còn gộp cả tiền đi xe lẫn tiền ăn trong 1 lần chuyển.</td>'
        '<td class="txt"><span class="pill pill-yellow">Giữ lại hỏi bạn ở Bước 2</span> Cho bấm 1 nút tách riêng thành <b>350k Đi xe</b> + <b>1 triệu Tiếp khách</b>.</td></tr>'
        '<tr><td class="txt"><b>VD04 · 5.000.000 đ</b><br>“Thuê dựng video quảng cáo” <i>(Quên lấy Hóa đơn đỏ)</i></td>'
        '<td class="txt">Cuối năm Thuế gạch chi phí này, bắt đóng phạt thêm 20% thuế!</td>'
        '<td class="txt"><span class="pill pill-red">Cứu tiền Thuế ở Bước 3</span> Báo sắp mất oan <b>1.000.000 đ tiền thuế</b> &amp; viết sẵn tin Zalo nhắc nhân viên đi lấy hóa đơn.</td></tr>'
        '<tr><td class="txt"><b>VD05 (6,0 tr) + VD06 (6,2 tr)</b><br>TuấnKD chuyển 2 ngày liên tiếp <i>(Luật công ty: &ge;10tr phải xin Sếp)</i></td>'
        '<td class="txt">Mỗi lệnh đều dưới 10 triệu nên phần mềm thường bỏ lọt 100%!</td>'
        '<td class="txt"><span class="pill pill-red">Bắt lách luật ở Bước 3</span> Cộng ngầm 7 ngày phát hiện TuấnKD chẻ nhỏ khoản <b>12,2 triệu</b> để né chữ ký Sếp!</td></tr>'
        "</tbody></table></div></div>"
    )


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_DATA = os.path.join(BASE_DIR, "data", "chi_phi_mau.xlsx")
FNB_DATA = os.path.join(BASE_DIR, "data", "chi_phi_thang_12_FNB.xlsx")
SAMPLE_PDF = os.path.join(BASE_DIR, "data", "bang_ke_chi_phi_T12.pdf")
SAMPLE_IMG = os.path.join(BASE_DIR, "data", "hoa_don_tiep_khach_mau.png")
XML_SAMPLE_DIR = os.path.join(BASE_DIR, "data", "xml_mau")
API_KEY, GEMINI_MODEL = load_env_config()

FOOTER_CONTACT = {
    "name": "Lại Trung Lâm",
    "role": "Giảng viên CNTT",
    "org": "Rikkei Education",
    "phone": "0855582837",
    "email": "laitrunglamjr@gmail.com",
}

st.set_page_config(
    page_title="ExpenseGuard – Kiểm soát Chi tiêu, Cứu tiền Thuế & Dự báo Két tiền",
    layout="wide",
    initial_sidebar_state="auto",
)

init_db()

# ---------------------------------------------------------------------------
# CSS toàn cục – Tối giản, rõ ràng, mỗi màn hình 1 trọng tâm
# ---------------------------------------------------------------------------
st.markdown(
    """
<style>
.stApp { background-color: #F4F6FA !important; }
.stApp, .stMarkdown p, .stMarkdown li, label[data-testid="stWidgetLabel"] p { font-size: 15.5px; color: #1E293B; }
.block-container, [data-testid="stMainBlockContainer"], .stMainBlockContainer {
    max-width: 100% !important; width: 100% !important; padding: 2.2rem 1.5rem 0 1.5rem !important;
}
.stAppDeployButton, #MainMenu, footer { display: none !important; }
[data-testid="InputInstructions"] { display: none !important; }
[data-testid="stSidebar"] {
    background-color: #FFFFFF !important; border-right: 1px solid #E2E8F0;
    min-width: 248px !important; max-width: 268px !important;
}

/* Nút Primary chữ TRẮNG sắc nét trên nền Xanh — cho phép tự xuống dòng, không cắt '...' */
button[kind="primary"], [data-testid="stBaseButton-primary"],
[data-testid="stFormSubmitButton"] button[kind="primary"] {
    background-color: #2563EB !important; border-color: #2563EB !important; color: #FFFFFF !important;
    border-radius: 10px !important; white-space: normal !important;
    height: auto !important; min-height: 40px !important; line-height: 1.3 !important; padding: 7px 12px !important;
}
button[kind="primary"] *, [data-testid="stBaseButton-primary"] *,
[data-testid="stFormSubmitButton"] button[kind="primary"] * {
    color: #FFFFFF !important; font-weight: 700 !important; white-space: normal !important;
}
button[kind="primary"]:hover, [data-testid="stBaseButton-primary"]:hover {
    background-color: #1D4ED8 !important; border-color: #1D4ED8 !important;
}
button[kind="secondary"], [data-testid="stBaseButton-secondary"] {
    background-color: #FFFFFF !important; border: 1.5px solid #CBD5E1 !important; color: #1E293B !important;
    border-radius: 10px !important; white-space: normal !important;
    height: auto !important; min-height: 40px !important; line-height: 1.3 !important; padding: 7px 12px !important;
}
button[kind="secondary"] *, [data-testid="stBaseButton-secondary"] * {
    color: #1E293B !important; font-weight: 600 !important; white-space: normal !important;
}
button[kind="secondary"]:hover, [data-testid="stBaseButton-secondary"]:hover {
    border-color: #2563EB !important; background-color: #EFF6FF !important;
}

[data-baseweb="tab-highlight"] { background-color: #2563EB !important; height: 3px !important; }
div[data-baseweb="slider"] div[role="slider"] { background-color: #2563EB !important; border-color: #2563EB !important; }

/* Header */
.eg-title {
    font-size: 1.68rem; font-weight: 800; color: #0F172A; letter-spacing: -0.4px;
    margin: 0; line-height: 1.15; white-space: nowrap;
}
.eg-subtitle { font-size: 0.9rem; color: #64748B; margin: 4px 0 8px 0; line-height: 1.4; }

.st-key-hdr_story button, .st-key-hdr_tour button, .st-key-hdr_gear button, .st-key-hdr_profile button {
    height: 38px !important; min-height: 38px !important; border-radius: 999px !important;
    padding: 0 10px !important; white-space: nowrap !important; min-width: 0 !important; width: 100% !important;
    box-shadow: 0 2px 6px rgba(15, 23, 42, 0.06); gap: 3px !important;
}
.st-key-hdr_story button *, .st-key-hdr_tour button *, .st-key-hdr_gear button *, .st-key-hdr_profile button * {
    white-space: nowrap !important; font-size: 0.82rem !important;
}
.st-key-hdr_story button { background: #ECFDF5 !important; border: 1.5px solid #10B981 !important; }
.st-key-hdr_story button * { color: #065F46 !important; font-weight: 700 !important; }
.st-key-hdr_tour button, .st-key-hdr_gear button { background: #FFFFFF !important; border: 1.5px solid #CBD5E1 !important; }
.st-key-hdr_tour button *, .st-key-hdr_gear button * { color: #1B365D !important; font-weight: 600 !important; }
.st-key-hdr_profile button { background: #1B365D !important; border: 1px solid #1B365D !important; }
.st-key-hdr_profile button * { color: #FFFFFF !important; font-weight: 700 !important; }

.eg-avatar-img { width: 64px; height: 64px; border-radius: 50%; object-fit: cover; border: 2.5px solid #2563EB; }
.eg-avatar-init {
    width: 64px; height: 64px; border-radius: 50%; background: #1B365D; color: #FFFFFF;
    display: flex; align-items: center; justify-content: center; font-size: 1.6rem; font-weight: 800;
}

/* Auth Screen */
.auth-brand { font-size: 2.05rem; font-weight: 900; color: #0F172A; text-align: center; letter-spacing: -0.5px; }
.auth-sub { font-size: 1.02rem; color: #334155; text-align: center; margin: 6px 0 16px 0; line-height: 1.5; }
.auth-vp-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin-bottom: 18px; }
@media (max-width: 900px) { .auth-vp-grid { grid-template-columns: repeat(2, 1fr); } }
.auth-vp {
    background: #FFFFFF; border: 1px solid #DBEAFE; border-top: 4px solid #2563EB;
    border-radius: 12px; padding: 12px 14px; font-size: 0.86rem; color: #334155; line-height: 1.45;
}
.auth-vp b { display: block; color: #0F172A; font-size: 0.92rem; margin-bottom: 4px; }

/* 4 Focused KPI Cards */
.kpi-grid-4 { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 14px; margin: 12px 0 16px 0; }
@media (max-width: 1050px) { .kpi-grid-4 { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
.kpi-card {
    position: relative; overflow: hidden; height: 138px; background: #FFFFFF;
    border: 1px solid #E2E8F0; border-top: 4px solid var(--accent); border-radius: 12px;
    padding: 13px 16px; box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04); cursor: help;
    transition: transform .15s ease, box-shadow .15s ease;
}
.kpi-card:hover { transform: translateY(-2px); box-shadow: 0 8px 20px rgba(15, 23, 42, 0.08); }
.kpi-label { font-size: 0.83rem; font-weight: 700; color: #475569; }
.kpi-value { font-size: 1.62rem; font-weight: 800; color: #0F172A; margin-top: 6px; line-height: 1.15; white-space: nowrap; }
.kpi-sub {
    display: inline-block; margin-top: 8px; padding: 3px 9px; border-radius: 6px;
    font-size: 0.8rem; font-weight: 600; background: var(--soft); color: var(--accent);
}
.kpi-hint { position: absolute; bottom: 7px; right: 12px; font-size: 0.74rem; color: #94A3B8; }
.kpi-tip {
    position: absolute; inset: 0; background: var(--accent); color: #FFFFFF !important;
    padding: 13px 15px; font-size: 0.87rem; line-height: 1.42; opacity: 0;
    transition: opacity .2s ease; display: flex; flex-direction: column; justify-content: center;
}
.kpi-tip, .kpi-tip * { color: #FFFFFF !important; }
.kpi-tip b { font-size: 0.93rem; margin-bottom: 4px; }
.kpi-card:hover .kpi-tip { opacity: 1; }

/* Workspace Card Container & Step Summary Banner */
.step-panel {
    background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 14px;
    padding: 20px 24px; margin-top: 8px; box-shadow: 0 2px 10px rgba(15,23,42,0.03);
}
.takeaway-box {
    background: #EFF6FF; border: 1px solid #BFDBFE; border-left: 5px solid #2563EB;
    border-radius: 11px; padding: 13px 16px; font-size: 0.95rem; color: #1E293B; line-height: 1.5;
}
.takeaway-box.warn { background: #FFFBEB; border-color: #FDE68A; border-left-color: #D97706; }
.takeaway-box.danger { background: #FEF2F2; border-color: #FECACA; border-left-color: #DC2626; }
.takeaway-box.ok { background: #ECFDF5; border-color: #A7F3D0; border-left-color: #10B981; }
.takeaway-box b { color: #0F172A; }

/* 6-Row Story Box */
.story6-wrap {
    background: #FFFFFF; border: 2px solid #10B981; border-radius: 14px;
    padding: 16px 18px; margin: 10px 0 16px 0; box-shadow: 0 8px 24px rgba(16,185,129,0.10);
    overflow: hidden;
}
.story6-table { table-layout: fixed; width: 100%; }
.story6-table th { white-space: normal !important; line-height: 1.3; }
.story6-table td.txt { max-width: none !important; word-wrap: break-word; }
.story6-hdr { margin-bottom: 10px; }
.story6-hdr b { display: block; font-size: 1.05rem; color: #065F46; }
.story6-hdr span { font-size: 0.89rem; color: #475569; }

/* Next Step CTA Bar */
.next-cta-bar {
    background: #F8FAFC; border: 1px dashed #93C5FD; border-radius: 12px;
    padding: 14px 18px; margin-top: 20px; display: flex; align-items: center; justify-content: space-between;
}

.sec-h { font-size: 1.14rem; font-weight: 800; color: #0F172A; margin: 6px 0 3px 0; }
.sec-sub { font-size: 0.9rem; color: #64748B; margin-bottom: 12px; line-height: 1.45; }

/* Sub-tabs (inside Step 3) */
.stTabs [data-baseweb="tab-list"] {
    gap: 6px; background: #F1F5F9; padding: 6px; border-radius: 10px; border: 1px solid #E2E8F0;
}
.stTabs [data-baseweb="tab"] { padding: 8px 18px !important; border-radius: 8px; background: transparent; }
.stTabs [data-baseweb="tab"] * { font-size: 0.93rem !important; font-weight: 600 !important; color: #334155 !important; }
.stTabs [aria-selected="true"] { background: #1B365D !important; }
.stTabs [aria-selected="true"], .stTabs [aria-selected="true"] * { color: #FFFFFF !important; }
.stTabs [data-baseweb="tab-panel"] { padding: 16px 4px 8px 4px; }

/* Tables */
.eg-table-wrap { overflow: auto; border: 1px solid #E2E8F0; border-radius: 10px; margin-bottom: 12px; }
.eg-table { width: 100%; border-collapse: collapse; font-size: 0.92rem; }
.eg-table th {
    position: sticky; top: 0; z-index: 1; background: #1B365D; color: #FFFFFF !important;
    font-weight: 600; padding: 10px 11px; text-align: center; vertical-align: middle; white-space: nowrap;
}
.eg-table td {
    padding: 9px 11px; text-align: center; vertical-align: middle;
    border-bottom: 1px solid #EEF2F7; color: #1E293B;
}
.eg-table tr:nth-child(even) td { background: #F8FAFC; }
.eg-table tr:hover td { background: #EFF6FF; }
.eg-table td.txt { max-width: 360px; text-align: left; }
.pill { display: inline-block; padding: 3px 9px; border-radius: 6px; font-size: 0.81rem; font-weight: 600; white-space: nowrap; }
.pill-red { background: #FEE2E2; color: #B91C1C; }
.pill-yellow { background: #FEF3C7; color: #92400E; }
.pill-green { background: #DCFCE7; color: #166534; }
.pill-grey { background: #F1F5F9; color: #475569; }
.pill-blue { background: #DBEAFE; color: #1E40AF; }
.muted { color: #94A3B8; }

/* Review item */
.rv-title { font-weight: 700; color: #0F172A; font-size: 0.98rem; line-height: 1.45; }
.rv-amt { font-weight: 800; color: #1B365D; }
.rv-desc { color: #334155; margin: 4px 0; font-weight: 500; }
.rv-reason { color: #64748B; font-size: 0.86rem; }

/* Tax Hero & Structuring Cards */
.tax-hero {
    background: linear-gradient(135deg, #0F172A 0%, #1B365D 55%, #1E40AF 100%);
    border-radius: 15px; padding: 20px 24px; color: #FFFFFF; margin-bottom: 16px;
    display: grid; grid-template-columns: 210px 1fr; gap: 22px; align-items: center;
}
@media (max-width: 1000px) { .tax-hero { grid-template-columns: 1fr; } }
.tax-gauge-box {
    display: flex; flex-direction: column; align-items: center; justify-content: center;
    background: rgba(255,255,255,0.08); border: 1px solid rgba(255,255,255,0.16);
    border-radius: 13px; padding: 12px; text-align: center;
}
.tax-gauge-tag { margin-top: 6px; padding: 3px 11px; border-radius: 999px; font-size: 0.79rem; font-weight: 700; }
.tax-hero-right h3 { margin: 0 0 5px 0; font-size: 1.22rem; font-weight: 800; color: #FFFFFF !important; }
.tax-hero-desc { color: #DBEAFE !important; font-size: 0.9rem; margin-bottom: 13px; line-height: 1.48; }
.tax-stat-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 12px; }
@media (max-width: 900px) { .tax-stat-grid { grid-template-columns: 1fr; } }
.tax-stat-tile {
    background: rgba(255, 255, 255, 0.10); border: 1px solid rgba(255, 255, 255, 0.18);
    border-radius: 11px; padding: 11px 14px;
}
.tax-stat-lbl { font-size: 0.77rem; text-transform: uppercase; color: #93C5FD !important; font-weight: 700; }
.tax-stat-val { font-size: 1.32rem; font-weight: 800; color: #FFFFFF !important; margin: 4px 0 2px 0; }
.tax-stat-sub { font-size: 0.8rem; color: #E2E8F0 !important; }

.struct-card {
    background: #FFFFFF; border: 1px solid #E2E8F0; border-left: 5px solid #DC2626;
    border-radius: 12px; padding: 14px 18px; margin-bottom: 12px;
}
.struct-card.med { border-left-color: #D97706; }
.struct-top { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; margin-bottom: 8px; }
.struct-who { font-size: 1.02rem; font-weight: 800; color: #0F172A; }
.struct-metrics {
    display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px;
    background: #F8FAFC; border: 1px solid #EEF2F7; border-radius: 10px; padding: 10px 12px; margin: 8px 0;
}
@media (max-width: 900px) { .struct-metrics { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
.sm-lbl { font-size: 0.75rem; color: #64748B; font-weight: 700; }
.sm-val { font-size: 1.0rem; font-weight: 800; color: #0F172A; margin-top: 2px; }

/* Simulator KPIs */
.sim-kpi-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 13px; margin: 14px 0 16px 0; }
@media (max-width: 1050px) { .sim-kpi-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
.sim-kpi {
    background: #FFFFFF; border: 1px solid #E2E8F0; border-top: 4px solid var(--c);
    border-radius: 12px; padding: 13px 15px;
}
.sim-kpi-lbl { font-size: 0.8rem; font-weight: 700; color: #64748B; }
.sim-kpi-val { font-size: 1.44rem; font-weight: 800; color: #0F172A; margin: 5px 0; }
.sim-kpi-delta { display: inline-block; padding: 3px 8px; border-radius: 6px; font-size: 0.8rem; font-weight: 600; }

/* Floating Chatbot */
.st-key-fab_chat { position: fixed; right: 16px; bottom: 56px; z-index: 1000; width: auto !important; }
.st-key-fab_chat button {
    height: 42px !important; min-height: 42px !important; padding: 0 16px !important; border-radius: 999px !important;
    background: linear-gradient(135deg, #1B365D 0%, #2563EB 100%) !important;
    border: 1.5px solid #93C5FD !important;
    box-shadow: 0 8px 20px rgba(15, 23, 42, 0.28); white-space: nowrap !important;
}
.st-key-fab_chat button * { color: #FFFFFF !important; font-size: 0.88rem !important; font-weight: 700 !important; white-space: nowrap !important; }
[data-testid="stPopoverBody"] { min-width: 350px; max-width: min(460px, 92vw); }

/* Footer */
.eg-footer-full {
    margin: 56px -1.5rem 0 -1.5rem; background: #0F172A; color: #CBD5E1;
    padding: 24px 2.2rem 96px 2.2rem; border-top: 3px solid #2563EB;
}
.ft-grid { display: grid; grid-template-columns: 1.5fr 1.1fr 1fr; gap: 28px; }
@media (max-width: 820px) { .ft-grid { grid-template-columns: 1fr; gap: 16px; } }
.ft-brand { font-size: 1.18rem; font-weight: 800; color: #FFFFFF; margin-bottom: 6px; }
.ft-title { font-size: 0.8rem; font-weight: 700; color: #94A3B8; text-transform: uppercase; letter-spacing: 0.8px; margin-bottom: 7px; }
.ft-line { margin: 4px 0; font-size: 0.9rem; color: #CBD5E1; }
.ft-line a { color: #93C5FD; text-decoration: none; }
.ft-bottom {
    border-top: 1px solid #1E293B; margin-top: 16px; padding-top: 10px;
    display: flex; justify-content: space-between; flex-wrap: wrap; gap: 8px; font-size: 0.82rem; color: #94A3B8;
}
</style>
""",
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Helpers: Nhãn tiếng Việt đời thường 100%
# ---------------------------------------------------------------------------
LABELS = {
    "Ngay": "Ngày",
    "Ma_GD": "Mã GD",
    "So_Tien": "Số tiền (đ)",
    "Noi_Dung_CK": "Nội dung chuyển khoản",
    "Nguoi_Chi": "Người chi",
    "Ma_Nhom": "Xếp vào giỏ chi tiêu",
    "Ten_Nhom": "Khoản mục chi",
    "Confidence": "Độ chắc chắn AI",
    "Layer_Xu_Ly": "Cách xử lý",
    "Hop_Le_Thue": "Hóa đơn Thuế",
    "Anomaly": "Mức chi",
    "Ly_Do_Anomaly": "Vì sao bất thường?",
    "Phong_Ban": "Bộ phận",
    "Han_Muc_VND": "Trần cho phép (đ)",
    "Thuc_Chi": "Đã tiêu (đ)",
    "Chenh_Lech": "Lố / Còn dư (đ)",
    "Ty_Le_%": "Đã dùng",
    "Canh_Bao": "Đèn báo",
    "Ly_Do": "Giải thích của AI",
    "Co_Hoa_Don": "Hóa đơn",
    "Loai_Rui_Ro": "Lý do mất tiền thuế",
    "Thue_TNDN_Nguy_Co": "Thuế mất thêm (20%)",
    "So_Hoa_Don": "Số hóa đơn XML",
    "Ngay_Lap": "Ngày HĐ",
    "Nha_Cung_Cap": "Đơn vị bán",
    "MST_NCC": "Mã số thuế",
    "Tong_Thanh_Toan": "Số tiền HĐ (đ)",
    "Ma_GD_Khop": "Khớp với GD",
    "Do_Chinh_Xac_Khop": "Độ khớp",
    "Ket_Qua_Doi_Chieu": "Kết quả ghép",
    "So_Lan_Khong_HD": "Số lần quên HĐ",
    "Tong_Tien": "Tổng tiền (đ)",
    "Cac_Ma_GD": "Các mã GD",
    "Loai_Chi_Phi": "Tính chất",
    "Chi_Hien_Tai": "Đang chi (đ)",
    "Dieu_Chinh_%": "Tăng / Giảm",
    "Chi_Kich_Ban_Moi": "Sau khi chỉnh (đ)",
    "Tiet_Kiem_Thang": "Giữ lại / tháng (đ)",
}
MONEY_COLS = {
    "So_Tien", "Han_Muc_VND", "Thuc_Chi", "Chenh_Lech", "Thue_TNDN_Nguy_Co",
    "Tong_Thanh_Toan", "Tong_Tien", "Chi_Hien_Tai", "Chi_Kich_Ban_Moi", "Tiet_Kiem_Thang",
}
TEXT_COLS = {"Noi_Dung_CK", "Ly_Do", "Ly_Do_Anomaly", "Ket_Qua_Doi_Chieu", "Nha_Cung_Cap"}

FRIENDLY_EXCLUDED = {
    "EXCLUDED_INTERNAL": "Đã gạch bỏ: Chuyển giữa 2 TK công ty",
    "EXCLUDED_ADVANCE": "Đã gạch bỏ: Tiền đưa tạm ứng",
    "EXCLUDED_DUPLICATE": "Đã gạch bỏ: Dòng sao kê bị trùng",
}


def _friendly_layer(val: str) -> str:
    s = str(val or "")
    if "Learned Rule" in s:
        return "Tự động (Từ khóa bạn dạy)"
    if "Layer 1" in s:
        return "Tự động (Luật chuẩn)"
    if "Fallback" in s:
        return "Chờ bạn chọn giỏ"
    if "Layer 2" in s:
        return "AI đọc hiểu"
    return s


def _cell(col, v):
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return '<span class="muted">–</span>'
    if col in MONEY_COLS:
        return f"{float(v):,.0f}"
    if col == "Ty_Le_%":
        return f"{float(v):.1f}%"
    if col == "Dieu_Chinh_%":
        val = float(v)
        cls = "pill-green" if val < 0 else ("pill-red" if val > 0 else "pill-grey")
        return f'<span class="pill {cls}">{val:+.0f}%</span>'
    if col == "Confidence":
        c = float(v)
        cls = "pill-green" if c >= 0.85 else ("pill-yellow" if c >= 0.6 else "pill-red")
        return f'<span class="pill {cls}">{c:.0%}</span>'
    if col == "Anomaly":
        return '<span class="pill pill-red">Vọt cao bất thường</span>' if bool(v) else '<span class="muted">Bình thường</span>'
    if col == "Canh_Bao":
        s = str(v)
        cls = "pill-red" if s.startswith("Đỏ") else "pill-yellow" if s.startswith("Vàng") else "pill-green" if s.startswith("Xanh") else "pill-grey"
        return f'<span class="pill {cls}">{_html.escape(s)}</span>'
    if col == "Hop_Le_Thue":
        s = str(v)
        if s == "Hợp lệ":
            return '<span class="pill pill-green">Đủ hóa đơn</span>'
        if "XML" in s:
            return '<span class="pill pill-green">Đã ghép file XML</span>'
        if "Thiếu HĐ" in s:
            return '<span class="pill pill-red">Thiếu hóa đơn đỏ</span>'
        if "Tiền phạt" in s:
            return '<span class="pill pill-red">Tiền phạt (Thuế loại)</span>'
        return f'<span class="pill pill-grey">{_html.escape(s)}</span>'
    if col == "Loai_Rui_Ro":
        s = str(v)
        cls = "pill-red" if "phạt" in s.lower() or "20 triệu" in s.lower() else "pill-yellow"
        return f'<span class="pill {cls}">{_html.escape(s)}</span>'
    if col == "Do_Chinh_Xac_Khop":
        s = str(v)
        cls = "pill-green" if s != "0%" else "pill-red"
        return f'<span class="pill {cls}">{_html.escape(s)}</span>'
    if col == "Layer_Xu_Ly":
        fl = _friendly_layer(str(v))
        cls = "pill-green" if "Đã duyệt" in fl else ("pill-blue" if "AI" in fl else "pill-grey")
        return f'<span class="pill {cls}">{_html.escape(fl)}</span>'
    if col == "Ma_Nhom":
        s = str(v)
        if s in FRIENDLY_EXCLUDED:
            return f'<span class="pill pill-grey">{_html.escape(FRIENDLY_EXCLUDED[s])}</span>'
        cat_name = CATEGORIES.get(s, {}).get("name", "")
        label = cat_name if cat_name else s
        return f'<span class="pill pill-blue">{_html.escape(label)}</span>'
    if col == "Ma_GD_Khop":
        s = str(v)
        return '<span class="muted">–</span>' if s == "–" else f'<span class="pill pill-blue">{_html.escape(s)}</span>'
    if isinstance(v, pd.Timestamp):
        return v.strftime("%Y-%m-%d")
    return _html.escape(str(v))


def render_table(df: pd.DataFrame, max_height: int = 440):
    if df is None or df.empty:
        st.info("Không có dòng nào trong mục này.")
        return
    head = "".join(f"<th>{_html.escape(LABELS.get(c, c))}</th>" for c in df.columns)
    rows_html = []
    for _, row in df.iterrows():
        tds = "".join(f'<td class="{"txt" if c in TEXT_COLS else ""}">{_cell(c, row[c])}</td>' for c in df.columns)
        rows_html.append(f"<tr>{tds}</tr>")
    tbl = f'<table class="eg-table"><thead><tr>{head}</tr></thead><tbody>{"".join(rows_html)}</tbody></table>'
    st.markdown(f'<div class="eg-table-wrap" style="max-height:{max_height}px">{tbl}</div>', unsafe_allow_html=True)


def render_tax_gauge_svg(score: int, label: str) -> str:
    color = "#10B981" if score >= 85 else ("#F59E0B" if score >= 70 else "#EF4444")
    tag_bg = "rgba(16,185,129,0.2)" if score >= 85 else ("rgba(245,158,11,0.22)" if score >= 70 else "rgba(239,68,68,0.24)")
    r = 48
    circ = 2 * 3.14159 * r
    dash = circ * (score / 100.0)
    return (
        f'<div class="tax-gauge-box">'
        f'<svg width="118" height="118" viewBox="0 0 118 118">'
        f'<circle cx="59" cy="59" r="{r}" fill="none" stroke="rgba(255,255,255,0.15)" stroke-width="10"/>'
        f'<circle cx="59" cy="59" r="{r}" fill="none" stroke="{color}" stroke-width="10" '
        f'stroke-linecap="round" stroke-dasharray="{dash:.1f} {circ:.1f}" transform="rotate(-90 59 59)"/>'
        f'<text x="59" y="57" text-anchor="middle" fill="#FFFFFF" font-size="25" font-weight="800">{score}</text>'
        f'<text x="59" y="76" text-anchor="middle" fill="#93C5FD" font-size="10.5" font-weight="600">/ 100 ĐIỂM</text>'
        f"</svg>"
        f'<div class="tax-gauge-tag" style="background:{tag_bg};color:{color};border:1px solid {color}66">{_html.escape(label)}</div>'
        f"</div>"
    )


def render_step_ai_lifeline(step_num: int, takeaway_html: str, box_cls: str, ai_ctx_text: str, source_id: str):
    """Hiển thị Hộp kết luận 1 câu cực dễ hiểu + Nút 'AI đọc màn hình này & chỉ việc giùm tôi' (không cần gõ chữ)."""
    c_take, c_ai = st.columns([3.2, 1.15], vertical_alignment="center")
    with c_take:
        st.markdown(f'<div class="takeaway-box {box_cls}">{takeaway_html}</div>', unsafe_allow_html=True)
    with c_ai:
        cache_k = f"step_explain_{source_id}_{step_num}"
        if st.button("AI đọc & chỉ việc giùm tôi", use_container_width=True, key=f"btn_exp_{source_id}_{step_num}"):
            with st.spinner("Trợ lý đang đọc màn hình này cho bạn..."):
                st.session_state[cache_k] = explain_screen_for_beginner(step_num, ai_ctx_text, API_KEY, model=GEMINI_MODEL)
    if st.session_state.get(f"step_explain_{source_id}_{step_num}"):
        with st.container(border=True):
            st.markdown("**Trợ lý AI giải thích nhanh màn hình này cho bạn:**")
            st.markdown(st.session_state[f"step_explain_{source_id}_{step_num}"])


def go_to_step(step_idx: int):
    st.session_state["nav_step"] = step_idx
    st.rerun()


def seed_sample_reports(uid: int):
    """Tài khoản mới (hoặc khách dùng thử) có sẵn 3 bộ mẫu để bấm thử ngay. Trả về id sổ 100 dòng."""
    flagship_id = None
    if os.path.exists(FNB_DATA):
        with open(FNB_DATA, "rb") as f:
            d_tx, d_b = parse_excel_or_csv(f.read(), "chi_phi_thang_12_FNB.xlsx", DEFAULT_DATA)
        save_report(
            uid, "Quán F&B tháng 12 (12 GD)", "chi_phi_thang_12_FNB.xlsx",
            float(d_tx["So_Tien"].sum()), float(d_b["Han_Muc_VND"].sum()),
            "Tạm tính", d_tx.to_dict("records"), d_b.to_dict("records"), {},
        )
    if os.path.exists(DEFAULT_DATA):
        d_tx = pd.read_excel(DEFAULT_DATA, sheet_name="Giao_Dich_Chi")
        d_b = pd.read_excel(DEFAULT_DATA, sheet_name="Ngan_Sach")
        flagship_id = save_report(
            uid, "Công ty mẫu SME (100 GD)", "chi_phi_mau.xlsx",
            float(d_tx["So_Tien"].sum()), float(d_b["Han_Muc_VND"].sum()),
            "Tạm tính", d_tx.to_dict("records"), d_b.to_dict("records"), {},
        )
    ensure_mini_6row_report(uid)
    return flagship_id


def ensure_mini_6row_report(uid: int) -> int:
    reps = list_user_reports(uid)
    found = next((r for r in reps if r.get("file_name") == "vi_du_6_dong.xlsx"), None)
    if found:
        return int(found["id"])
    d_tx, d_b = build_mini_6row_dataset()
    return save_report(
        user_id=uid,
        title="Ví dụ siêu gọn (6 dòng – Hiểu ngay)",
        file_name="vi_du_6_dong.xlsx",
        total_actual=float(d_tx["So_Tien"].sum()),
        total_budget=float(d_b["Han_Muc_VND"].sum()),
        status="Tạm tính",
        tx_records=d_tx.to_dict("records"),
        budget_records=d_b.to_dict("records"),
        overrides={},
    )


def start_guest_session(open_mini: bool):
    guest = create_guest_user()
    if not guest:
        st.error("Tạm thời chưa tạo được phiên dùng thử, bạn thử lại sau vài giây nhé.")
        return
    st.session_state["user"] = guest
    st.session_state["open_mini_6"] = open_mini
    st.session_state["prefer_flagship_100"] = not open_mini
    st.session_state["show_story6_banner"] = open_mini
    st.session_state["nav_step"] = 1
    st.rerun()


# ---------------------------------------------------------------------------
# Màn hình Chào / Đăng nhập (Nhìn 3 giây biết ngay app làm 4 việc gì & có Ví dụ 6 dòng)
# ---------------------------------------------------------------------------
def render_auth_screen():
    st.markdown("<style>[data-testid='stSidebar'], [data-testid='collapsedControl'] { display: none !important; }</style>", unsafe_allow_html=True)
    _, mid, _ = st.columns([0.55, 2.2, 0.55])
    with mid:
        st.markdown(
            '<div class="auth-brand">ExpenseGuard</div>'
            '<div class="auth-sub">Bạn chỉ cần tải bảng sao kê chi tiêu lên — Máy tự động làm <b>4 việc</b> giúp công ty không mất tiền oan:</div>'
            '<div class="auth-vp-grid">'
            '<div class="auth-vp"><b>1. Lọc tiền thật, báo tiêu lố</b>Tự gạch bỏ tiền chuyển qua lại giữa 2 TK công ty; hú còi Đỏ ngay khi có phòng tiêu quá định mức.</div>'
            '<div class="auth-vp"><b>2. Soi khoản chi mập mờ</b>Giữ lại các khoản tiền lớn hoặc ghi tắt (“grab + ăn trưa”) để bạn kiểm tra hoặc chẻ đôi dễ dàng.</div>'
            '<div class="auth-vp"><b>3. Cứu 20% tiền phạt Thuế</b>Chỉ rõ ai quên lấy Hóa đơn đỏ làm công ty mất tiền thuế, tự viết sẵn tin nhắn Zalo đòi hóa đơn.</div>'
            '<div class="auth-vp"><b>4. Bắt lách luật &amp; Tính két tiền</b>Bắt sống nhân viên chẻ nhỏ tiền né chữ ký Sếp &amp; tính xem tiền trong két còn trụ được mấy tháng.</div>'
            "</div>",
            unsafe_allow_html=True,
        )

        d_c1, d_c2 = st.columns(2)
        with d_c1:
            if st.button("Người mới? Xem Ví dụ siêu gọn 6 dòng (Hiểu hết trong 30 giây)", type="primary", use_container_width=True):
                start_guest_session(open_mini=True)
        with d_c2:
            if st.button("Xem Dữ liệu Mẫu Công ty 100 giao dịch (Đầy đủ biểu đồ)", use_container_width=True):
                start_guest_session(open_mini=False)
        st.caption("Hai nút dùng thử trên tự tạo cho bạn một phiên riêng, không cần đăng ký và không ảnh hưởng tới ai khác.")

        st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
        t_login, t_reg = st.tabs(["Đăng nhập tài khoản riêng", "Tạo tài khoản mới (Nhận mã OTP)"])
        with t_login:
            with st.form("login_form"):
                em = st.text_input("Email của bạn", placeholder="ten.ban@congty.vn")
                pw = st.text_input("Mật khẩu", type="password", placeholder="Nhập mật khẩu")
                ok = st.form_submit_button("Đăng nhập", type="primary", use_container_width=True)
            if ok:
                success, msg, logged_u = authenticate_user(em, pw)
                if success and logged_u:
                    st.session_state["user"] = logged_u
                    st.session_state["nav_step"] = 1
                    st.rerun()
                else:
                    st.error(msg)

        with t_reg:
            pending = st.session_state.get("pending_reg")
            if not pending:
                rc1, rc2 = st.columns(2)
                with rc1:
                    r_name = st.text_input("Họ và tên", placeholder="Nguyễn Văn A", key="reg_name")
                    r_email = st.text_input("Email nhận mã xác thực OTP", placeholder="ten.ban@congty.vn", key="reg_email")
                    r_pw = st.text_input("Mật khẩu (tối thiểu 6 ký tự)", type="password", key="reg_pw")
                with rc2:
                    r_org = select_with_custom("Tên công ty / Đơn vị", ORG_PRESETS, "Doanh nghiệp SME", "reg_org")
                    r_role = select_with_custom("Vai trò của bạn", ROLE_PRESETS, "Chủ doanh nghiệp / Giám đốc", "reg_role")
                    r_phone = st.text_input("Số điện thoại", placeholder="09xxxxxxxx", key="reg_phone")

                if st.button("Gửi mã OTP 6 số", type="primary", use_container_width=True):
                    em_clean = r_email.strip().lower()
                    if not r_name.strip():
                        st.error("Vui lòng nhập họ và tên.")
                    elif not em_clean or "@" not in em_clean:
                        st.error("Email không hợp lệ.")
                    elif len(r_pw) < 6:
                        st.error("Mật khẩu cần tối thiểu 6 ký tự.")
                    elif get_user_by_email(em_clean):
                        st.error("Email này đã có tài khoản. Bạn chuyển sang mục Đăng nhập nhé.")
                    else:
                        otp = generate_otp()
                        ok_send, mode = send_otp_email(em_clean, otp)
                        if not ok_send:
                            st.error(mode)
                        else:
                            st.session_state["pending_reg"] = {
                                "name": r_name.strip(), "email": em_clean, "pw": r_pw,
                                "org": r_org.strip(), "role": r_role.strip(), "phone": r_phone.strip(),
                                "otp": otp, "mode": mode, "exp": time.time() + 300,
                            }
                            st.rerun()
            else:
                if pending["mode"] == "SENT_EMAIL":
                    st.info(f"Đã gửi mã OTP 6 số tới **{pending['email']}** (hiệu lực 5 phút).")
                else:
                    st.info(f"Mã OTP 6 số kích hoạt cho **{pending['email']}** là: **{pending['otp']}**")
                otp_in = st.text_input("Nhập mã OTP 6 số", max_chars=6, placeholder="123456")
                c_v1, c_v2 = st.columns(2)
                with c_v1:
                    if st.button("Kích hoạt tài khoản", type="primary", use_container_width=True):
                        if time.time() > pending["exp"]:
                            st.error("Mã OTP đã hết hạn.")
                        elif otp_in.strip() != pending["otp"]:
                            st.error("Mã OTP chưa đúng.")
                        else:
                            ok_reg, msg_reg, _ = register_user(
                                pending["email"], pending["pw"], pending["name"],
                                pending["role"], pending["org"], pending["phone"],
                            )
                            if ok_reg:
                                st.session_state.pop("pending_reg", None)
                                st.session_state["reg_success_msg"] = f"Tạo tài khoản {pending['email']} thành công! Mời bạn đăng nhập."
                                st.rerun()
                            else:
                                st.error(msg_reg)
                with c_v2:
                    if st.button("Sửa lại thông tin", use_container_width=True):
                        st.session_state.pop("pending_reg", None)
                        st.rerun()

            if st.session_state.get("reg_success_msg"):
                st.success(st.session_state.pop("reg_success_msg"))


if "user" not in st.session_state or not st.session_state["user"]:
    render_auth_screen()
    st.stop()

user = st.session_state["user"]
user_id = int(user["id"])

# Chỉ phiên Khách dùng thử mới tự nạp sẵn 3 bộ mẫu; tài khoản đăng ký riêng bắt đầu sạch (0 sổ)
reports_list = list_user_reports(user_id)
is_guest = is_guest_email(user.get("email", ""))
if not reports_list and is_guest:
    with st.spinner("Đang chuẩn bị sẵn 3 bộ dữ liệu mẫu cho phiên dùng thử..."):
        new_rid = seed_sample_reports(user_id)
    if new_rid:
        st.session_state["active_report_id"] = new_rid
    reports_list = list_user_reports(user_id)

if st.session_state.pop("open_mini_6", False):
    mini_rid = ensure_mini_6row_report(user_id)
    st.session_state["active_report_id"] = mini_rid
    reports_list = list_user_reports(user_id)
elif st.session_state.pop("prefer_flagship_100", False) and reports_list:
    flagship = next((r for r in reports_list if "100" in str(r.get("title", "")) or r.get("file_name") == "chi_phi_mau.xlsx"), None)
    st.session_state["active_report_id"] = flagship["id"] if flagship else reports_list[0]["id"]

if "active_report_id" not in st.session_state or not any(r["id"] == st.session_state["active_report_id"] for r in reports_list):
    flagship = next((r for r in reports_list if "100" in str(r.get("title", "")) or r.get("file_name") == "chi_phi_mau.xlsx"), None)
    st.session_state["active_report_id"] = (flagship["id"] if flagship else reports_list[0]["id"]) if reports_list else None

st.session_state.setdefault("conf_thresh", 0.85)
st.session_state.setdefault("high_val", 10_000_000)
st.session_state.setdefault("nav_step", 1)

# ---------------------------------------------------------------------------
# Sidebar trái: Đổi kỳ báo cáo hoặc Tải file mới
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### Sổ báo cáo của bạn")
    if st.button("+ Tải file sao kê / hóa đơn mới", type="primary", use_container_width=True):
        st.session_state["show_upload_panel"] = True

    if st.button("Mở Ví dụ 6 dòng (Siêu dễ hiểu)", use_container_width=True):
        mini_rid = ensure_mini_6row_report(user_id)
        st.session_state["active_report_id"] = mini_rid
        st.session_state["show_upload_panel"] = False
        st.session_state["show_story6_banner"] = True
        st.session_state["nav_step"] = 1
        st.rerun()

    st.markdown("---")
    if not reports_list:
        st.caption("Chưa có sổ báo cáo nào. Hãy tải file sao kê/hóa đơn của bạn lên để bắt đầu.")
    for rep in reports_list:
        is_cur = rep["id"] == st.session_state.get("active_report_id") and not st.session_state.get("show_upload_panel", False)
        c_btn, c_del = st.columns([4.5, 1])
        label_txt = f"{'▸ ' if is_cur else ''}{rep['title']}"
        with c_btn:
            if st.button(label_txt, key=f"open_rep_{rep['id']}", use_container_width=True, type="primary" if is_cur else "secondary"):
                st.session_state["active_report_id"] = rep["id"]
                st.session_state["show_upload_panel"] = False
                st.rerun()
        with c_del:
            if st.button("×", key=f"del_rep_{rep['id']}", help="Xóa báo cáo này"):
                delete_report(rep["id"], user_id)
                if st.session_state.get("active_report_id") == rep["id"]:
                    st.session_state["active_report_id"] = None
                st.rerun()
        st.caption(f"{rep['status']} · {rep['updated_at'][:16]}")

# ---------------------------------------------------------------------------
# Header: Tiêu đề & Cụm Phao cứu sinh góc trên phải
# ---------------------------------------------------------------------------
short_name = (user.get("full_name") or user.get("email") or "User").strip().split()[-1]
avatar_char = short_name[0].upper()
h_left, h_right = st.columns([1.3, 2.7], vertical_alignment="center")

with h_left:
    st.markdown('<div class="eg-title">ExpenseGuard</div>', unsafe_allow_html=True)

with h_right:
    b_story, b_guide, b_gear, b_prof = st.columns([1.0, 1.05, 0.95, 1.0], vertical_alignment="center")
    with b_story:
        with st.container(key="hdr_story"):
            if st.button("Ví dụ 30s", use_container_width=True):
                st.session_state["show_story6_banner"] = not st.session_state.get("show_story6_banner", False)

    with b_guide:
        with st.container(key="hdr_tour"):
            with st.popover("Hướng dẫn", use_container_width=True):
                st.markdown("#### Cách dùng toàn bộ hệ thống trong 4 bước")
                st.markdown(
                    "- **Bước 1 (Tiêu lố ở đâu?):** Nhìn thanh màu **Đỏ** để biết bộ phận nào đã tiêu vượt số tiền cho phép.\n"
                    "- **Bước 2 (Duyệt khoản đáng ngờ):** Những khoản tiền to (`>10 triệu`) hoặc ghi tắt (`grab + ăn trưa`) được giữ lại chờ bạn bấm **Duyệt**.\n"
                    "- **Bước 3 (Đòi hóa đơn & Bắt lách luật):** Copy tin nhắn Zalo nhắc nhân viên đi lấy Hóa đơn đỏ (để không bị phạt 20% thuế) và xem ai đang chẻ nhỏ tiền né chữ ký bạn.\n"
                    "- **Bước 4 & 5 (Két tiền & Xuất Excel):** Thử cắt giảm chi tiêu xem công ty sống khỏe thêm bao lâu, rồi tải file Excel sạch về máy."
                )
                st.markdown("---")
                st.markdown("**Giải thích 3 từ hay gặp bằng ngôn ngữ đời thường:**")
                st.caption(
                    "• **Đã gạch bỏ (Chuyển nội bộ / Tạm ứng):** Tiền bạn rút từ ví Vietcombank bỏ sang ví Techcombank của chính công ty, hoặc đưa nhân viên cầm tạm — chưa phải tiêu mất tiền nên máy gạch ra.\n\n"
                    "• **Mất oan 20% tiền Thuế:** Chi 10 triệu tiền thật nhưng quên lấy Hóa đơn đỏ điện tử ➔ Thuế không công nhận ➔ Công ty bị phạt đóng thêm 2 triệu tiền thuế!\n\n"
                    "• **Chẻ nhỏ tiền lách luật:** Bạn quy định trên 10 triệu phải hỏi ý bạn; nhân viên lén chuyển 2 lần 6 triệu + 6 triệu để tự tiêu 12 triệu mà không cần hỏi."
                )

    with b_gear:
        with st.container(key="hdr_gear"):
            with st.popover("Cài đặt", use_container_width=True):
                st.markdown("#### Luật kiểm soát của bạn")
                st.session_state["high_val"] = st.number_input(
                    "Khoản chi từ bao nhiêu tiền trở lên bắt buộc phải hỏi bạn duyệt? (VNĐ)",
                    min_value=1_000_000, value=int(st.session_state["high_val"]), step=1_000_000,
                )
                st.caption(f"Đang đặt: **{int(st.session_state['high_val']):,.0f} đ** (= {int(st.session_state['high_val'])/1e6:,.1f} triệu đ)")
                st.session_state["conf_thresh"] = st.slider(
                    "Độ chắc chắn tối thiểu để AI tự xếp giỏ",
                    0.50, 0.95, float(st.session_state["conf_thresh"]), 0.05,
                )
                st.markdown("---")
                user_rules = get_user_rules(user_id)
                st.markdown(f"**Từ viết tắt riêng bạn đã dạy máy ({len(user_rules)})**")
                if user_rules:
                    st.json(user_rules)
                    if st.button("Xóa từ viết tắt đã dạy", use_container_width=True):
                        clear_user_rules(user_id)
                        st.rerun()
                st.caption(f"Lưu trữ: {'Supabase Cloud (Online 24/7)' if is_online_db() else 'SQLite Nội bộ'}")

    with b_prof:
        with st.container(key="hdr_profile"):
            with st.popover(f"{avatar_char} · {short_name}", use_container_width=True):
                av_b64 = user.get("avatar_b64") or ""
                av_col, info_col = st.columns([1, 2.3], vertical_alignment="center")
                with av_col:
                    if av_b64:
                        st.markdown(f'<img class="eg-avatar-img" src="data:image/png;base64,{av_b64}" />', unsafe_allow_html=True)
                    else:
                        st.markdown(f'<div class="eg-avatar-init">{avatar_char}</div>', unsafe_allow_html=True)
                with info_col:
                    st.markdown(f"**{user.get('full_name', '')}**")
                    st.caption(f"{user.get('role', '')} · {user.get('org', '')}")
                    st.caption(f"{user.get('email', '')}")

                av_upload = st.file_uploader("Đổi ảnh đại diện (.png, .jpg)", type=["png", "jpg", "jpeg"], key="av_up")
                p_name = st.text_input("Họ và tên", value=user.get("full_name", ""), key="prof_name")
                p_role = select_with_custom("Vai trò", ROLE_PRESETS, user.get("role", ""), "prof_role")
                p_org = select_with_custom("Đơn vị", ORG_PRESETS, user.get("org", ""), "prof_org")
                p_phone = st.text_input("Số điện thoại", value=user.get("phone", ""), key="prof_phone")
                if st.button("Lưu hồ sơ", type="primary", use_container_width=True, key="save_prof_btn"):
                    new_av = image_to_avatar_b64(av_upload.getvalue()) if av_upload is not None else None
                    updated_u = update_user_profile(user_id, p_name, p_role, p_org, p_phone, avatar_b64=new_av)
                    if updated_u:
                        st.session_state["user"] = updated_u
                        st.rerun()
                st.markdown("---")
                if not is_guest:
                    with st.expander("Đổi mật khẩu"):
                        pw_old = st.text_input("Mật khẩu hiện tại", type="password", key="pw_old")
                        pw_new = st.text_input("Mật khẩu mới (tối thiểu 6 ký tự)", type="password", key="pw_new")
                        pw_new2 = st.text_input("Nhập lại mật khẩu mới", type="password", key="pw_new2")
                        if st.button("Lưu mật khẩu mới", use_container_width=True, key="pw_save_btn"):
                            if pw_new != pw_new2:
                                st.error("Hai lần nhập mật khẩu mới chưa giống nhau.")
                            else:
                                ok_pw, msg_pw = change_password(user_id, pw_old, pw_new)
                                (st.success if ok_pw else st.error)(msg_pw)
                if st.button("Đăng xuất", use_container_width=True, key="logout_btn"):
                    for k in ["user", "active_report_id", "show_upload_panel", "cfo_summary", "show_story6_banner"]:
                        st.session_state.pop(k, None)
                    st.rerun()

subtitle_slot = st.empty()

conf_thresh = float(st.session_state["conf_thresh"])
high_val = int(st.session_state["high_val"])

if is_guest:
    g_l, g_r = st.columns([2.5, 1.15], vertical_alignment="center")
    with g_l:
        st.markdown(
            '<div class="takeaway-box warn"><b>Bạn đang ở phiên dùng thử riêng.</b> Mọi thao tác chỉ ảnh hưởng tới phiên của bạn, '
            "không ai khác thấy. Muốn lưu lại sổ báo cáo và lịch sử trò chuyện lâu dài, hãy tạo tài khoản miễn phí.</div>",
            unsafe_allow_html=True,
        )
    with g_r:
        if st.button("Tạo tài khoản miễn phí", type="primary", use_container_width=True, key="guest_signup_btn"):
            for k in ["user", "active_report_id", "show_upload_panel", "cfo_summary", "show_story6_banner"]:
                st.session_state.pop(k, None)
            st.session_state["reg_success_msg"] = "Mời bạn điền thông tin ở mục 'Tạo tài khoản mới' bên dưới để nhận mã OTP."
            st.rerun()

# ---------------------------------------------------------------------------
# Màn hình Upload File Mới
# ---------------------------------------------------------------------------
if st.session_state.get("show_upload_panel", False):
    u_top1, u_top2 = st.columns([3, 1.1], vertical_alignment="center")
    with u_top1:
        st.markdown('<div class="sec-h">Tải bảng sao kê chi tiêu hoặc ảnh hóa đơn lên để kiểm tra</div>', unsafe_allow_html=True)
    with u_top2:
        if st.button("← Quay lại báo cáo đang xem", use_container_width=True):
            st.session_state["show_upload_panel"] = False
            st.session_state.pop("preview_sample_img", None)
            st.rerun()

    st.markdown(
        '<div class="takeaway-box">'
        "<b>Cách chuẩn bị file cực đơn giản:</b> Bạn có thể tải <b>File Excel (.xlsx) / CSV</b> sao kê ngân hàng "
        "(chỉ cần có cột <b>Ngày</b>, <b>Số tiền</b>, <b>Nội dung</b>), hoặc thả thẳng <b>Bảng kê PDF</b> hay <b>Ảnh chụp tờ hóa đơn (.png/.jpg)</b> vào ô bên dưới. "
        "Chưa có sẵn file? Hãy bấm thử 1 trong các nút mẫu ngay dưới đây!"
        "</div>",
        unsafe_allow_html=True,
    )
    st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
    dl_c, try0_c, try1_c, tryf_c, try2_c, try3_c = st.columns(6)
    with dl_c:
        st.download_button(
            "Tải File Excel Mẫu",
            data=build_excel_template_bytes(),
            file_name="Mau_Chi_Tieu_ExpenseGuard.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with try0_c:
        if st.button("Thử Ví dụ 6 dòng", type="primary", use_container_width=True):
            st.session_state["active_report_id"] = ensure_mini_6row_report(user_id)
            st.session_state["show_upload_panel"] = False
            st.session_state["show_story6_banner"] = True
            st.session_state["nav_step"] = 1
            st.rerun()
    with try1_c:
        if os.path.exists(DEFAULT_DATA) and st.button("Thử Bộ 100 dòng SME", use_container_width=True):
            existing_100 = next((r for r in list_user_reports(user_id) if r.get("file_name") == "chi_phi_mau.xlsx"), None)
            if existing_100:
                rid = int(existing_100["id"])
            else:
                d_tx = pd.read_excel(DEFAULT_DATA, sheet_name="Giao_Dich_Chi")
                d_b = pd.read_excel(DEFAULT_DATA, sheet_name="Ngan_Sach")
                out_n, b_n = process_expenses(d_tx, d_b, conf_thresh, high_val, gemini_api_key=API_KEY, custom_rules_override=get_user_rules(user_id))
                rid = save_report(
                    user_id, "Bộ mẫu chuẩn SME (100 GD)", "chi_phi_mau.xlsx",
                    float(out_n[~out_n["Is_Excluded"]]["So_Tien"].sum()), float(b_n["Han_Muc_VND"].sum()),
                    "Tạm tính", d_tx.to_dict("records"), d_b.to_dict("records"), {},
                )
            st.session_state["active_report_id"] = rid
            st.session_state["show_upload_panel"] = False
            st.session_state["nav_step"] = 1
            st.rerun()
    with tryf_c:
        if os.path.exists(FNB_DATA) and st.button("Thử Quán F&B (12 dòng)", use_container_width=True):
            existing_f = next((r for r in list_user_reports(user_id) if r.get("file_name") == "chi_phi_thang_12_FNB.xlsx"), None)
            if existing_f:
                rid = int(existing_f["id"])
            else:
                with open(FNB_DATA, "rb") as f:
                    d_tx, d_b = parse_excel_or_csv(f.read(), "chi_phi_thang_12_FNB.xlsx", DEFAULT_DATA)
                out_n, b_n = process_expenses(d_tx, d_b, conf_thresh, high_val, gemini_api_key=API_KEY, custom_rules_override=get_user_rules(user_id))
                rid = save_report(
                    user_id, "Quán F&B tháng 12 (12 GD)", "chi_phi_thang_12_FNB.xlsx",
                    float(out_n[~out_n["Is_Excluded"]]["So_Tien"].sum()), float(b_n["Han_Muc_VND"].sum()),
                    "Tạm tính", d_tx.to_dict("records"), d_b.to_dict("records"), {},
                )
            st.session_state["active_report_id"] = rid
            st.session_state["show_upload_panel"] = False
            st.session_state["nav_step"] = 1
            st.rerun()
    with try2_c:
        if os.path.exists(SAMPLE_PDF) and st.button("Thử Bảng kê PDF", use_container_width=True):
            with open(SAMPLE_PDF, "rb") as f:
                d_tx, d_b = parse_pdf_transactions(f.read(), DEFAULT_DATA)
            out_n, b_n = process_expenses(d_tx, d_b, conf_thresh, high_val, gemini_api_key=API_KEY, custom_rules_override=get_user_rules(user_id))
            rid = save_report(
                user_id, "Bảng kê PDF Tháng 12 (8 GD)", "bang_ke_chi_phi_T12.pdf",
                float(out_n[~out_n["Is_Excluded"]]["So_Tien"].sum()), float(b_n["Han_Muc_VND"].sum()),
                "Tạm tính", d_tx.to_dict("records"), d_b.to_dict("records"), {},
            )
            st.session_state["active_report_id"] = rid
            st.session_state["show_upload_panel"] = False
            st.session_state["nav_step"] = 1
            st.rerun()
    with try3_c:
        if os.path.exists(SAMPLE_IMG) and st.button("Thử Đọc Ảnh Hóa đơn", use_container_width=True):
            st.session_state["preview_sample_img"] = True

    st.markdown("---")
    new_title = st.text_input("Đặt tên gợi nhớ cho sổ báo cáo này", placeholder="VD: Chi tiêu Tháng 12/2026")
    up_file = st.file_uploader(
        "Chọn file từ máy tính (.xlsx, .csv, .pdf, .png, .jpg)",
        type=["xlsx", "csv", "pdf", "png", "jpg", "jpeg"],
    )

    active_img_bytes = None
    active_img_name = ""
    if up_file is not None:
        fname = up_file.name.lower()
        raw = up_file.getvalue()
        title_use = new_title.strip() or up_file.name
        if fname.endswith((".xlsx", ".csv")):
            d_tx, d_b = parse_excel_or_csv(raw, up_file.name, DEFAULT_DATA)
            out_n, b_n = process_expenses(d_tx, d_b, conf_thresh, high_val, gemini_api_key=API_KEY, custom_rules_override=get_user_rules(user_id))
            rid = save_report(
                user_id, title_use, up_file.name,
                float(out_n[~out_n["Is_Excluded"]]["So_Tien"].sum()), float(b_n["Han_Muc_VND"].sum()),
                "Đã chốt" if int(out_n["Can_Nguoi_Duyet"].sum()) == 0 else "Tạm tính",
                d_tx.to_dict("records"), d_b.to_dict("records"), {},
            )
            st.session_state["active_report_id"] = rid
            st.session_state["show_upload_panel"] = False
            st.session_state["nav_step"] = 1
            st.rerun()
        elif fname.endswith(".pdf"):
            d_tx, d_b = parse_pdf_transactions(raw, DEFAULT_DATA)
            if d_tx.empty:
                st.error("Không đọc được bảng giao dịch từ file PDF này.")
            else:
                out_n, b_n = process_expenses(d_tx, d_b, conf_thresh, high_val, gemini_api_key=API_KEY, custom_rules_override=get_user_rules(user_id))
                rid = save_report(
                    user_id, title_use, up_file.name,
                    float(out_n[~out_n["Is_Excluded"]]["So_Tien"].sum()), float(b_n["Han_Muc_VND"].sum()),
                    "Đã chốt" if int(out_n["Can_Nguoi_Duyet"].sum()) == 0 else "Tạm tính",
                    d_tx.to_dict("records"), d_b.to_dict("records"), {},
                )
                st.session_state["active_report_id"] = rid
                st.session_state["show_upload_panel"] = False
                st.session_state["nav_step"] = 1
                st.rerun()
        else:
            active_img_bytes = raw
            active_img_name = up_file.name
    elif st.session_state.get("preview_sample_img") and os.path.exists(SAMPLE_IMG):
        with open(SAMPLE_IMG, "rb") as f:
            active_img_bytes = f.read()
        active_img_name = "hoa_don_tiep_khach_mau.png"

    if active_img_bytes is not None:
        title_use = new_title.strip() or f"Hóa đơn ảnh – {active_img_name}"
        c_img, c_frm = st.columns([1, 1.2])
        with c_img:
            st.image(active_img_bytes, caption=f"Ảnh hóa đơn: {active_img_name}", use_container_width=True)
        mime = "image/png" if active_img_name.lower().endswith(".png") else "image/jpeg"
        with st.spinner("AI đang đọc chữ và số tiền trên ảnh..."):
            ocr = extract_receipt_with_gemini(active_img_bytes, mime, API_KEY, model=GEMINI_MODEL) if API_KEY else None
        with c_frm:
            st.markdown("**Thông tin AI vừa đọc được từ ảnh:**")
            with st.form("img_save_form"):
                r_date = st.text_input("Ngày hóa đơn", value=str(ocr.get("ngay", "2026-12-04")) if ocr else "2026-12-04")
                r_amt = st.number_input("Số tiền (VNĐ)", value=int(ocr.get("so_tien", 0) or 0) if ocr else 0, step=50_000)
                r_desc = st.text_input("Nội dung mua / chi", value=str(ocr.get("noi_dung", "")) if ocr else "")
                r_inv = st.selectbox("Có Hóa đơn đỏ GTGT hợp lệ không?", ["Có", "Không"])
                if st.form_submit_button("Lưu vào báo cáo", type="primary", use_container_width=True):
                    d_tx = pd.DataFrame([{"Ngay": r_date, "Ma_GD": "IMG001", "So_Tien": r_amt, "Noi_Dung_CK": r_desc, "Nguoi_Chi": user["full_name"], "Phong_Ban": "Kinh doanh", "Co_Hoa_Don": r_inv}])
                    d_b = pd.read_excel(DEFAULT_DATA, sheet_name="Ngan_Sach")
                    d_b["Han_Muc_VND"] = 0
                    rid = save_report(user_id, title_use, active_img_name, float(r_amt), 0.0, "Tạm tính", d_tx.to_dict("records"), d_b.to_dict("records"), {})
                    st.session_state["active_report_id"] = rid
                    st.session_state["show_upload_panel"] = False
                    st.session_state.pop("preview_sample_img", None)
                    st.session_state["nav_step"] = 1
                    st.rerun()
    st.stop()

# ---------------------------------------------------------------------------
# Tải báo cáo hiện tại & Chạy phân tích
# ---------------------------------------------------------------------------
active_rid = st.session_state.get("active_report_id")
active_rep = get_report(active_rid, user_id) if active_rid else None
if not active_rep:
    subtitle_slot.markdown(
        '<div class="eg-subtitle">Không gian làm việc riêng của bạn · <b>Chưa có sổ báo cáo nào</b></div>',
        unsafe_allow_html=True,
    )
    if st.session_state.get("show_story6_banner", False):
        st.markdown(render_6row_explainer_html(), unsafe_allow_html=True)

    st.markdown(
        '<div class="step-panel" style="padding:28px 32px;margin-top:14px">'
        f'<div class="sec-h" style="font-size:1.35rem;margin-bottom:6px">Chào mừng {_html.escape(user.get("full_name") or "bạn")}! Không gian tài chính của bạn đã sẵn sàng.</div>'
        '<div class="sec-sub" style="font-size:0.96rem;margin-bottom:14px">'
        'Tài khoản riêng luôn bắt đầu sạch sẽ (không trộn sẵn dữ liệu mẫu của công ty khác). '
        'Bạn có thể tải ngay bảng sao kê ngân hàng (Excel, CSV, PDF) hoặc ảnh chụp hóa đơn của công ty mình lên để kiểm tra.'
        '</div></div>',
        unsafe_allow_html=True,
    )
    st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)
    em_c1, em_c2 = st.columns([1.4, 1])
    with em_c1:
        if st.button("+ Tải file sao kê / hóa đơn công ty bạn lên ngay", type="primary", use_container_width=True, key="empty_up_btn"):
            st.session_state["show_upload_panel"] = True
            st.rerun()
    with em_c2:
        st.download_button(
            "Tải File Excel mẫu chuẩn cấu trúc (.xlsx)",
            data=build_excel_template_bytes(),
            file_name="Mau_Chi_Tieu_ExpenseGuard.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="empty_dl_tpl",
        )

    st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)
    st.markdown("**Chưa có sẵn file? Bạn có thể chủ động nạp 1 bộ dữ liệu mẫu để tập thao tác** *(có thể bấm × ở thanh bên trái để xóa bất cứ lúc nào)*:")
    sp1, sp2, sp3 = st.columns(3)
    with sp1:
        if st.button("Nạp Ví dụ 6 dòng (Hiểu trong 30s)", use_container_width=True, key="empty_s6"):
            st.session_state["active_report_id"] = ensure_mini_6row_report(user_id)
            st.session_state["show_story6_banner"] = True
            st.session_state["nav_step"] = 1
            st.rerun()
    with sp2:
        if os.path.exists(DEFAULT_DATA) and st.button("Nạp Bộ mẫu Công ty SME (100 GD)", use_container_width=True, key="empty_s100"):
            d_tx = pd.read_excel(DEFAULT_DATA, sheet_name="Giao_Dich_Chi")
            d_b = pd.read_excel(DEFAULT_DATA, sheet_name="Ngan_Sach")
            rid = save_report(
                user_id, "Công ty mẫu SME (100 GD)", "chi_phi_mau.xlsx",
                float(d_tx["So_Tien"].sum()), float(d_b["Han_Muc_VND"].sum()),
                "Tạm tính", d_tx.to_dict("records"), d_b.to_dict("records"), {},
            )
            st.session_state["active_report_id"] = rid
            st.session_state["nav_step"] = 1
            st.rerun()
    with sp3:
        if os.path.exists(FNB_DATA) and st.button("Nạp Bộ mẫu Quán F&B (12 GD)", use_container_width=True, key="empty_sfnb"):
            with open(FNB_DATA, "rb") as f:
                d_tx, d_b = parse_excel_or_csv(f.read(), "chi_phi_thang_12_FNB.xlsx", DEFAULT_DATA)
            rid = save_report(
                user_id, "Quán F&B tháng 12 (12 GD)", "chi_phi_thang_12_FNB.xlsx",
                float(d_tx["So_Tien"].sum()), float(d_b["Han_Muc_VND"].sum()),
                "Tạm tính", d_tx.to_dict("records"), d_b.to_dict("records"), {},
            )
            st.session_state["active_report_id"] = rid
            st.session_state["nav_step"] = 1
            st.rerun()

    st.markdown(
        f'<div class="eg-footer-full"><div class="ft-grid">'
        f'<div><div class="ft-brand">ExpenseGuard</div>'
        f'<div class="ft-line">Trợ lý AI kiểm soát chi tiêu, bảo vệ tiền thuế và dự báo két tiền dễ dùng cho mọi doanh nghiệp SME.</div>'
        f'<div class="ft-line">Vận hành trực tuyến 24/7 trên Cloud · Động cơ {GEMINI_MODEL}</div></div>'
        f'<div><div class="ft-title">Tác giả phát triển</div>'
        f'<div class="ft-line"><b>{_html.escape(FOOTER_CONTACT["name"])}</b> – {_html.escape(FOOTER_CONTACT["role"])}</div>'
        f'<div class="ft-line">Điện thoại: <a href="tel:{FOOTER_CONTACT["phone"]}">{FOOTER_CONTACT["phone"]}</a></div>'
        f'<div class="ft-line">Email: <a href="mailto:{FOOTER_CONTACT["email"]}">{FOOTER_CONTACT["email"]}</a></div></div>'
        f'<div><div class="ft-title">Đơn vị công tác</div>'
        f'<div class="ft-line"><b>{_html.escape(FOOTER_CONTACT["org"])}</b></div>'
        f'<div class="ft-line">Chương trình R&amp;D năng lực Giảng viên CNTT</div>'
        f'<div class="ft-line">Lĩnh vực: Tài chính – Kế toán</div></div>'
        f'</div><div class="ft-bottom"><span>© 2026 ExpenseGuard · {_html.escape(FOOTER_CONTACT["org"])}</span>'
        f'<span>Thiết kế tối ưu trải nghiệm dễ hiểu cho người mới</span></div></div>',
        unsafe_allow_html=True,
    )
    st.stop()

df_tx = pd.DataFrame(json.loads(active_rep["tx_json"]))
df_budget_saved = pd.DataFrame(json.loads(active_rep["budget_json"]))
overrides = json.loads(active_rep.get("overrides_json") or "{}")
user_rules = get_user_rules(user_id)
source_id = f"rep_{active_rid}"


def budget_key(code: str) -> str:
    return f"bud_{source_id}_{code}"


for _, br in df_budget_saved.iterrows():
    k = budget_key(br["Ma_Nhom"])
    if k not in st.session_state:
        st.session_state[k] = int(br["Han_Muc_VND"] or 0)
current_budget = df_budget_saved.copy()
current_budget["Han_Muc_VND"] = [st.session_state[budget_key(c)] for c in current_budget["Ma_Nhom"]]

df_out, df_b = process_expenses(
    df_tx, current_budget,
    confidence_threshold=conf_thresh, high_value_threshold=high_val,
    gemini_api_key=API_KEY, custom_rules_override=user_rules,
)

if overrides:
    for idx, r in df_out.iterrows():
        gid = r["Ma_GD"]
        if gid in overrides:
            new_cat = overrides[gid]
            df_out.at[idx, "Ma_Nhom"] = new_cat
            df_out.at[idx, "Ten_Nhom"] = CATEGORIES.get(new_cat, {}).get("name", new_cat)
            df_out.at[idx, "Loai_Chi_Phi"] = CATEGORIES.get(new_cat, {}).get("type", "Biến phí")
            df_out.at[idx, "Can_Nguoi_Duyet"] = False
            df_out.at[idx, "Layer_Xu_Ly"] = "Đã duyệt (Kế toán)"
    act_ov = (
        df_out[~df_out["Is_Excluded"]].groupby("Ma_Nhom")["So_Tien"].sum().reset_index()
        .rename(columns={"So_Tien": "Thuc_Chi"})
    )
    df_b = df_b.drop(columns=["Thuc_Chi", "Chenh_Lech", "Ty_Le_%", "Canh_Bao"]).merge(act_ov, on="Ma_Nhom", how="left")
    df_b["Thuc_Chi"] = df_b["Thuc_Chi"].fillna(0.0)
    df_b["Chenh_Lech"] = df_b["Thuc_Chi"] - df_b["Han_Muc_VND"]
    df_b["Ty_Le_%"] = df_b.apply(lambda r: round(r["Thuc_Chi"] / r["Han_Muc_VND"] * 100, 1) if r["Han_Muc_VND"] > 0 else 0.0, axis=1)
    df_b["Canh_Bao"] = df_b.apply(
        lambda r: "Chưa đặt ngân sách" if r["Han_Muc_VND"] <= 0 else (
            "Đỏ (Vượt ngân sách)" if r["Ty_Le_%"] > 100 else ("Vàng (Sắp vượt)" if r["Ty_Le_%"] >= 80 else "Xanh (An toàn)")),
        axis=1,
    )

tax_info = analyze_tax_shield(df_out)
leak_info = detect_structuring_and_leaks(df_out, high_value_threshold=high_val)
structuring_alerts = leak_info["structuring_alerts"]

valid_df = df_out[~df_out["Is_Excluded"]]
total_actual = float(valid_df["So_Tien"].sum())
total_budget = float(df_b["Han_Muc_VND"].sum())
pct_total = (total_actual / total_budget * 100) if total_budget else 0
review_count = int(df_out["Can_Nguoi_Duyet"].sum())
anomaly_count = int(df_out["Anomaly"].sum())
excluded_count = int(df_out["Is_Excluded"].sum())
red_groups = df_b[df_b["Canh_Bao"].str.startswith("Đỏ")]
red_group_count = int(len(red_groups))
audit_flag_count = int(tax_info["missing_inv_count"]) + len(structuring_alerts)

subtitle_slot.markdown(
    f'<div class="eg-subtitle">Đang mở: <b>{_html.escape(active_rep["title"])}</b> ({len(df_tx)} dòng sao kê) · '
    f'Trạng thái sổ: <b>{"Đã chốt sổ chính thức" if review_count == 0 else f"Chờ bạn duyệt {review_count} khoản"}</b></div>',
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Phao cứu sinh #1: Bảng Ví dụ 6 dòng Trước & Sau (Bật/Tắt ngay đầu trang)
# ---------------------------------------------------------------------------
if st.session_state.get("show_story6_banner", False):
    st.markdown(render_6row_explainer_html(), unsafe_allow_html=True)
    s6_c1, s6_c2, s6_c3 = st.columns([1.4, 1.4, 1])
    with s6_c1:
        if active_rep.get("file_name") != "vi_du_6_dong.xlsx":
            if st.button("Nạp trực tiếp bộ 6 dòng này vào màn hình để bấm thử", type="primary", use_container_width=True):
                st.session_state["active_report_id"] = ensure_mini_6row_report(user_id)
                st.session_state["nav_step"] = 1
                st.rerun()
        else:
            st.success("Bạn đang thực hành trực tiếp trên chính 6 dòng ví dụ này!")
    with s6_c2:
        if active_rep.get("file_name") == "vi_du_6_dong.xlsx":
            flagship = next((r for r in reports_list if "100" in str(r.get("title", "")) or r.get("file_name") == "chi_phi_mau.xlsx"), None)
            if flagship and st.button("Chuyển sang xem Dữ liệu Công ty 100 dòng đầy đủ", use_container_width=True):
                st.session_state["active_report_id"] = flagship["id"]
                st.session_state["show_story6_banner"] = False
                st.session_state["nav_step"] = 1
                st.rerun()
    with s6_c3:
        if st.button("Đã hiểu! Thu gọn bảng giải thích này", use_container_width=True):
            st.session_state["show_story6_banner"] = False
            st.rerun()


# ---------------------------------------------------------------------------
# 4 Thẻ Con số Quan trọng nhất cho Chủ doanh nghiệp (Gọn, to, không ngợp)
# ---------------------------------------------------------------------------
def kpi_card(label, value, sub, tip_title, tip_text, accent, soft):
    return (
        f'<div class="kpi-card" style="--accent:{accent};--soft:{soft}">'
        f'<div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value}</div>'
        f'<div class="kpi-sub">{sub}</div>'
        f'<div class="kpi-hint">Rê chuột xem giải thích</div>'
        f'<div class="kpi-tip"><b>{tip_title}</b>{tip_text}</div>'
        f"</div>"
    )


pct_sub = f"Đã dùng {pct_total:.1f}% kế hoạch" if total_budget > 0 else f"Đã gạch bỏ {excluded_count} dòng nội bộ"
actual_accent = "#DC2626" if pct_total > 100 else ("#D97706" if pct_total >= 80 else "#2563EB")
cards4 = "".join([
    kpi_card(
        "1. Tiền thực sự đã tiêu",
        f"{total_actual/1e6:,.2f} tr đ" if total_actual < 100_000_000 else f"{total_actual/1e6:,.1f} tr đ",
        pct_sub,
        "Tiền tiêu thật (Đã lọc sạch nhiễu)",
        f"Tổng tiền công ty thực sự tiêu mất là {total_actual:,.0f} đ. Máy đã tự gạch bỏ {excluded_count} dòng chuyển tiền giữa các TK công ty & tạm ứng để không bị cộng nhầm.",
        actual_accent, "#EFF6FF" if actual_accent == "#2563EB" else "#FEF2F2",
    ),
    kpi_card(
        "2. Khoản chờ bạn duyệt",
        f"{review_count} khoản",
        "Đã chốt sổ xong!" if review_count == 0 else "Bấm Bước 2 để duyệt",
        "Khoản chi to hoặc ghi mập mờ",
        f"Những khoản trên {high_val/1e6:,.0f} triệu đồng hoặc nhân viên ghi tắt khó hiểu được máy giữ lại ở Bước 2 chờ bạn gật đầu xác nhận.",
        "#16A34A" if review_count == 0 else "#D97706", "#DCFCE7" if review_count == 0 else "#FEF3C7",
    ),
    kpi_card(
        "3. Tiền Thuế sắp mất oan",
        f"{tax_info['cit_loss_risk_vnd']:,.0f} đ" if tax_info["cit_loss_risk_vnd"] < 10_000_000 else f"{tax_info['cit_loss_risk_vnd']/1e6:,.2f} tr đ",
        f"{tax_info['missing_inv_count']} khoản quên lấy Hóa đơn",
        "Vì sao lại mất oan tiền Thuế?",
        f"Có {tax_info['total_risk_vnd']:,.0f} đ tiêu tiền thật nhưng thiếu Hóa đơn đỏ. Cơ quan Thuế sẽ gạch bỏ và phạt công ty đóng thêm 20% tiền thuế! Vào Bước 3 để đòi lại ngay.",
        "#DC2626" if tax_info["cit_loss_risk_vnd"] > 0 else "#16A34A", "#FEE2E2" if tax_info["cit_loss_risk_vnd"] > 0 else "#DCFCE7",
    ),
    kpi_card(
        "4. Tiêu lố & Lách luật",
        f"{red_group_count + len(structuring_alerts)} cảnh báo",
        f"{red_group_count} nhóm lố · {len(structuring_alerts)} vụ chẻ tiền",
        "Bộ phận tiêu quá tay & Chẻ nhỏ tiền",
        f"Có {red_group_count} khoản mục đã tiêu vượt trần cho phép (Bước 1) và {len(structuring_alerts)} trường hợp nhân viên chẻ nhỏ nhiều lần chuyển tiền liên tiếp để né xin chữ ký bạn (Bước 3).",
        "#DC2626" if (red_group_count + len(structuring_alerts)) > 0 else "#16A34A",
        "#FEE2E2" if (red_group_count + len(structuring_alerts)) > 0 else "#DCFCE7",
    ),
])
st.markdown(f'<div class="kpi-grid-4">{cards4}</div>', unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Thanh Điều hướng Dẫn tay 5 Bước (Bấm trực tiếp hoặc bấm Nút Đi Tiếp cuối mỗi trang)
# ---------------------------------------------------------------------------
cur_step = int(st.session_state.get("nav_step", 1))
nav_labels = [
    (1, "1. Tiêu lố ở đâu?"),
    (2, f"2. Duyệt khoản ({review_count})"),
    (3, f"3. Thuế & Lách luật ({audit_flag_count})"),
    (4, "4. Két tiền 6 tháng"),
    (5, "5. Tải Excel sạch"),
]
nav_cols = st.columns(5)
for i, (s_idx, s_lbl) in enumerate(nav_labels):
    with nav_cols[i]:
        if st.button(
            s_lbl,
            key=f"nav_btn_{s_idx}",
            type="primary" if cur_step == s_idx else "secondary",
            use_container_width=True,
        ):
            go_to_step(s_idx)

# ===========================================================================
# BƯỚC 1: THÁNG NÀY TIÊU LỐ Ở ĐÂU? (1 Trọng tâm duy nhất + Các bảng phụ thu gọn)
# ===========================================================================
if cur_step == 1:
    if total_budget <= 0:
        take1 = (
            f"<b>Tóm tắt cho bạn:</b> Kỳ này công ty đã tiêu thực tế <b>{total_actual:,.0f} đ</b> "
            f"(máy đã tự gạch bỏ {excluded_count} dòng chuyển nội bộ/tạm ứng). Bạn chưa đặt trần ngân sách — hãy bấm đặt nhanh ở khung bên dưới để máy bật đèn cảnh báo Đỏ/Vàng/Xanh!"
        )
        cls1 = "warn"
    elif red_group_count > 0:
        red_names = ", ".join(
            f"<b>{r['Ten_Nhom']}</b> (đã dùng {r['Ty_Le_%']:.0f}%, lố +{r['Chenh_Lech']/1e6:,.1f} tr)"
            for _, r in red_groups.iterrows()
        )
        take1 = (
            f"<b>Kết luận nhanh trên màn hình này:</b> Tổng tiêu thực tế là <b>{total_actual/1e6:,.2f} triệu</b> / trần <b>{total_budget/1e6:,.1f} triệu</b>. "
            f"Đáng chú ý nhất: có <b>{red_group_count} giỏ chi tiêu đã vượt trần màu Đỏ</b> là {red_names}!"
        )
        cls1 = "danger"
    else:
        take1 = (
            f"<b>Tin tốt cho bạn:</b> Tổng tiêu thực tế là <b>{total_actual/1e6:,.2f} triệu</b> / trần <b>{total_budget/1e6:,.1f} triệu</b>. "
            "Chưa có bộ phận nào tiêu vượt 100% kế hoạch tháng này!"
        )
        cls1 = "ok"

    ctx1 = (
        f"Tổng thực chi {total_actual:,.0f} đ / Trần ngân sách {total_budget:,.0f} đ. "
        f"Các nhóm vượt trần màu Đỏ: {red_groups[['Ten_Nhom','Thuc_Chi','Han_Muc_VND','Ty_Le_%']].to_dict('records')}. "
        f"Số khoản chi vọt cao đột biến: {anomaly_count} khoản. Số khoản chờ duyệt ở Bước 2: {review_count} khoản."
    )
    render_step_ai_lifeline(1, take1, cls1, ctx1, source_id)

    st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)
    tot_default_key = f"tot_{source_id}"
    if tot_default_key not in st.session_state:
        st.session_state[tot_default_key] = int(total_budget) if total_budget > 0 else 100_000_000

    with st.expander("Đặt hoặc sửa trần tiền cho phép tiêu mỗi tháng (Tự chia 1 chạm hoặc nhờ AI gợi ý)", expanded=(total_budget <= 0)):
        st.caption("Ví dụ dễ hiểu: Đầu tháng bạn quyết định 'Tháng này cả công ty tối đa chỉ được tiêu 300 triệu thôi!' -> Gõ 300 triệu vào ô dưới rồi bấm Tự chia, máy sẽ chia sẵn hạn mức cho từng phòng.")
        b1, b2, b3 = st.columns([1.35, 1, 1], vertical_alignment="top")
        with b1:
            total_input = st.number_input("Tổng tiền tối đa cho phép tiêu cả tháng (VNĐ)", min_value=0, step=10_000_000, key=tot_default_key)
            st.caption(f"Đang nhập: **{int(total_input):,.0f} đ** (= **{total_input/1e6:,.1f} triệu VNĐ**)")
        with b2:
            st.write("")
            do_alloc = st.button("Tự chia đều theo chuẩn công ty nhỏ", use_container_width=True, key=f"alloc_{source_id}")
        with b3:
            st.write("")
            do_ai = st.button("Nhờ AI gợi ý hạn mức hợp lý", use_container_width=True, key=f"ai_{source_id}")

        if do_alloc or do_ai:
            new_b = allocate_total_budget(total_input, current_budget) if do_alloc else suggest_budget_with_gemini(df_out, current_budget, API_KEY, model=GEMINI_MODEL)
            new_sum = int(new_b["Han_Muc_VND"].sum())
            st.session_state[tot_default_key] = new_sum
            for _, nr in new_b.iterrows():
                st.session_state[budget_key(nr["Ma_Nhom"])] = int(nr["Han_Muc_VND"])
            save_report(
                user_id, active_rep["title"], active_rep["file_name"],
                total_actual, float(new_sum),
                "Đã chốt" if review_count == 0 else "Tạm tính",
                df_tx.to_dict("records"), new_b.to_dict("records"), overrides, report_id=active_rid,
            )
            st.rerun()

        st.markdown("**Hoặc tự gõ trần tiền riêng cho từng giỏ chi tiêu:**")
        grid_cols = st.columns(2)
        for i, (_, br) in enumerate(current_budget.iterrows()):
            with grid_cols[i % 2]:
                val_g = st.number_input(f"{br['Ten_Nhom']}", min_value=0, step=1_000_000, key=budget_key(br["Ma_Nhom"]))
                st.caption(f"Trần: {val_g/1e6:,.1f} tr · Đã tiêu: {float(df_b.loc[df_b['Ma_Nhom']==br['Ma_Nhom'], 'Thuc_Chi'].iloc[0])/1e6:,.1f} tr")
        if st.button("Lưu trần chi tiêu", type="primary"):
            st.session_state[tot_default_key] = int(current_budget["Han_Muc_VND"].sum())
            save_report(
                user_id, active_rep["title"], active_rep["file_name"],
                total_actual, float(current_budget["Han_Muc_VND"].sum()),
                "Đã chốt" if review_count == 0 else "Tạm tính",
                df_tx.to_dict("records"), current_budget.to_dict("records"), overrides, report_id=active_rid,
            )
            st.rerun()

    # Biểu đồ chính duy nhất: Đèn giao thông dễ đọc nhất
    if total_budget <= 0:
        st.markdown('<div class="sec-h">Các khoản công ty đã chi tiêu thực tế</div>', unsafe_allow_html=True)
        act_df = df_b[df_b["Thuc_Chi"] > 0][["Ten_Nhom", "Thuc_Chi"]].copy()
        if not act_df.empty:
            act_df["Triệu VNĐ"] = act_df["Thuc_Chi"] / 1_000_000
            base = alt.Chart(act_df).encode(
                x=alt.X("Triệu VNĐ:Q", title="Số tiền đã tiêu (Triệu VNĐ)", axis=alt.Axis(labelFontSize=13)),
                y=alt.Y("Ten_Nhom:N", sort="-x", title=None, axis=alt.Axis(labelLimit=240, labelFontSize=13.5)),
            )
            bars = base.mark_bar(cornerRadiusEnd=6, height=30, color="#2563EB")
            txt = base.mark_text(align="left", dx=8, fontSize=12.5, fontWeight="bold", color="#0F172A").encode(
                text=alt.Text("Triệu VNĐ:Q", format=",.2f")
            )
            st.altair_chart((bars + txt).properties(height=360), use_container_width=True)
    else:
        st.markdown(
            '<div class="sec-h">Đèn giao thông theo dõi chi tiêu từng bộ phận</div>'
            '<div class="sec-sub">Nhìn màu biết ngay: <b style="color:#DC2626">Thanh Đỏ (&gt;100%)</b> = Đã tiêu lố trần cho phép · '
            '<b style="color:#D97706">Thanh Vàng (80–100%)</b> = Sắp cạn tiền, cần phanh lại · '
            '<b style="color:#16A34A">Thanh Xanh (&lt;80%)</b> = Đang an toàn.</div>',
            unsafe_allow_html=True,
        )
        prog_df = df_b[(df_b["Han_Muc_VND"] > 0) | (df_b["Thuc_Chi"] > 0)][["Ten_Nhom", "Ty_Le_%", "Canh_Bao", "Thuc_Chi", "Han_Muc_VND"]].copy()
        prog_df["Nhãn"] = prog_df.apply(
            lambda r: f"{r['Ty_Le_%']:.0f}% · {r['Thuc_Chi']/1e6:,.1f}/{r['Han_Muc_VND']/1e6:,.1f} tr"
            if r["Han_Muc_VND"] > 0 else f"Đã tiêu {r['Thuc_Chi']/1e6:,.2f} tr",
            axis=1,
        )
        color_scale = alt.Scale(
            domain=["Đỏ (Vượt ngân sách)", "Vàng (Sắp vượt)", "Xanh (An toàn)", "Chưa đặt ngân sách"],
            range=["#DC2626", "#F59E0B", "#16A34A", "#94A3B8"],
        )
        max_pct = float(prog_df["Ty_Le_%"].max()) if not prog_df.empty else 100.0
        base = alt.Chart(prog_df).encode(
            x=alt.X("Ty_Le_%:Q", title="Phần trăm hạn mức đã dùng (%)",
                    scale=alt.Scale(domain=[0, max(170, max_pct * 1.48)]),
                    axis=alt.Axis(labelFontSize=12.5, titleFontSize=13.5)),
            y=alt.Y("Ten_Nhom:N", sort="-x", title=None, axis=alt.Axis(labelLimit=230, labelFontSize=13.5)),
        )
        bars = base.mark_bar(cornerRadiusEnd=6, height=30).encode(
            color=alt.Color("Canh_Bao:N", scale=color_scale, legend=alt.Legend(title=None, orient="top", labelFontSize=12.5)),
            tooltip=[
                alt.Tooltip("Ten_Nhom:N", title="Giỏ chi tiêu"),
                alt.Tooltip("Han_Muc_VND:Q", title="Trần cho phép (đ)", format=",.0f"),
                alt.Tooltip("Thuc_Chi:Q", title="Đã tiêu (đ)", format=",.0f"),
                alt.Tooltip("Ty_Le_%:Q", title="Đã dùng (%)", format=".1f"),
            ],
        )
        txt = base.mark_text(align="left", dx=7, fontSize=12, fontWeight="bold", color="#0F172A").encode(text="Nhãn:N")
        r80 = alt.Chart(pd.DataFrame({"x": [80]})).mark_rule(color="#F59E0B", strokeDash=[6, 4], strokeWidth=2).encode(x="x:Q")
        r100 = alt.Chart(pd.DataFrame({"x": [100]})).mark_rule(color="#DC2626", strokeDash=[6, 4], strokeWidth=2).encode(x="x:Q")
        st.altair_chart((bars + txt + r80 + r100).properties(height=max(260, len(prog_df) * 44)), use_container_width=True)

    # Cảnh báo giao dịch vọt cao bất thường (tính riêng cho từng sổ báo cáo)
    anom = df_out[df_out["Anomaly"]][["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Nguoi_Chi", "Ly_Do_Anomaly"]]
    st.markdown('<div class="sec-h">Lần quẹt tiền cao vọt bất thường cần hỏi lại nhân viên</div>', unsafe_allow_html=True)
    st.caption(
        "Máy bỏ qua Lương & Thuê nhà cố định, chỉ soi các khoản chi linh hoạt (quảng cáo, thuê ngoài, tiếp khách...) theo 2 luật: "
        "(1) cao gấp từ 2,5 lần mức chi thường ngày của chính giỏ đó; hoặc (2) chỉ 1 lần chi đã ngốn từ 70% trần ngân sách cả tháng của giỏ."
    )
    if not anom.empty:
        render_table(anom, max_height=240)
    else:
        st.markdown(
            f'<div class="takeaway-box ok"><b>Sổ "{_html.escape(active_rep["title"])}" không có lần quẹt tiền nào bất thường.</b> '
            + ("Sổ này chưa đặt trần ngân sách nên máy mới chỉ so được theo luật (1); đặt trần ở khung phía trên để máy soi kỹ hơn."
               if total_budget <= 0 else "Tất cả các khoản chi linh hoạt đều nằm trong mức bình thường.")
            + "</div>",
            unsafe_allow_html=True,
        )

    # Thu gọn các bảng số liệu chi tiết dành cho kế toán để màn hình không bị rối
    with st.expander("Xem thêm bảng con số chi tiết của toàn bộ 10 giỏ chi tiêu (Dành cho Kế toán)", expanded=False):
        render_table(df_b[["Ten_Nhom", "Phong_Ban", "Han_Muc_VND", "Thuc_Chi", "Chenh_Lech", "Ty_Le_%", "Canh_Bao"]], max_height=460)

    # Nút dẫn tay sang Bước 2
    st.markdown("---")
    cta_l, cta_r = st.columns([1.8, 1.2], vertical_alignment="center")
    with cta_l:
        if review_count > 0:
            st.markdown(f"**Bước tiếp theo nên làm:** Máy đang giữ lại **{review_count} khoản tiền lớn hoặc ghi chú mập mờ** để hỏi ý kiến bạn trước khi chốt sổ.")
        else:
            st.markdown("**Sổ chi tiêu đã duyệt xong!** Giờ hãy sang kiểm tra xem có nhân viên nào quên lấy hóa đơn làm công ty mất tiền Thuế không.")
    with cta_r:
        if review_count > 0:
            if st.button(f"Sang Bước 2: Kiểm tra {review_count} khoản đáng ngờ ➔", type="primary", use_container_width=True):
                go_to_step(2)
        else:
            if st.button("Sang Bước 3: Đòi hóa đơn & Bắt lách luật ➔", type="primary", use_container_width=True):
                go_to_step(3)

# ===========================================================================
# BƯỚC 2: DUYỆT KHOẢN CHI LỚN / GHI MẬP MỜ & CHẺ KHOẢN CHI GỘP
# ===========================================================================
elif cur_step == 2:
    review_df = df_out[df_out["Can_Nguoi_Duyet"]].copy()
    cat_opts = list(CATEGORIES.keys())

    if review_count > 0:
        take2 = (
            f"<b>Việc bạn cần làm ở màn hình này:</b> Dưới đây là <b>{review_count} khoản</b> máy chưa dám tự chốt "
            f"(vì <b>số tiền lớn trên {high_val/1e6:,.0f} triệu</b> hoặc nhân viên <b>ghi tắt mập mờ</b>). "
            "Bạn liếc xem cột giỏ chi tiêu bên phải đã đúng ý chưa rồi bấm nút <b>Duyệt tất cả &amp; Chốt sổ</b> là xong!"
        )
        cls2 = "warn"
    else:
        take2 = (
            "<b>Đã hoàn tất Bước 2!</b> Toàn bộ các khoản chi trong kỳ đã được bạn xác nhận rõ ràng. "
            "Bấm nút màu xanh bên dưới để đi tiếp sang <b>Bước 3 (Cứu tiền phạt Thuế &amp; Bắt lách luật)</b>."
        )
        cls2 = "ok"

    ctx2 = (
        f"Số khoản chờ người dùng duyệt: {review_count} khoản. "
        f"Chi tiết các khoản đang chờ: {review_df[['Ma_GD','So_Tien','Noi_Dung_CK','Ten_Nhom','Confidence']].head(8).to_dict('records') if not review_df.empty else 'Đã duyệt hết 0 khoản'}."
    )
    render_step_ai_lifeline(2, take2, cls2, ctx2, source_id)
    st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)

    if review_df.empty:
        c_ok1, c_ok2 = st.columns([1.8, 1.2], vertical_alignment="center")
        with c_ok1:
            st.success("Sổ sách đã được chốt sạch sẽ, không còn giao dịch nào mập mờ!")
        with c_ok2:
            if st.button("Đi tiếp sang Bước 3: Đòi hóa đơn thiếu & Cứu tiền Thuế ➔", type="primary", use_container_width=True):
                go_to_step(3)
    else:
        with st.container(height=min(470, max(220, len(review_df) * 145))):
            for _, rv in review_df.iterrows():
                gid = rv["Ma_GD"]
                conf = float(rv["Confidence"])
                amt_rv = float(rv["So_Tien"])
                is_low_conf = conf < conf_thresh
                is_big_amt = amt_rv > high_val
                if is_low_conf and is_big_amt:
                    why_badge = f'<span class="pill pill-red">Hỏi bạn vì: Tiền lớn &gt; {high_val/1e6:,.0f} tr &amp; Ghi chú mập mờ</span>'
                elif is_low_conf:
                    why_badge = f'<span class="pill pill-yellow">Hỏi bạn vì: Nhân viên ghi tắt mập mờ (Máy chỉ chắc {conf:.0%})</span>'
                else:
                    why_badge = f'<span class="pill pill-blue">Hỏi bạn vì: Khoản tiền lớn (&gt; {high_val/1e6:,.0f} triệu đ) cần chủ duyệt</span>'

                with st.container(border=True):
                    ca, cb, cc = st.columns([0.38, 3.6, 2.2], vertical_alignment="center")
                    with ca:
                        st.checkbox("Chọn", value=True, key=f"chk_{source_id}_{gid}", label_visibility="collapsed")
                    with cb:
                        st.markdown(
                            f'<div class="rv-title">{_html.escape(gid)} · Ngày {_cell("Ngay", rv["Ngay"])} · '
                            f'<span class="rv-amt">{amt_rv:,.0f} đ</span></div>'
                            f'<div style="margin:4px 0">{why_badge}</div>'
                            f'<div class="rv-desc">Nội dung chuyển khoản: “{_html.escape(str(rv["Noi_Dung_CK"]))}”</div>'
                            f'<div class="rv-reason">Người chi: <b>{_html.escape(str(rv["Nguoi_Chi"]))}</b> ({_html.escape(str(rv["Phong_Ban"]))})</div>',
                            unsafe_allow_html=True,
                        )
                    with cc:
                        cur = rv["Ma_Nhom"] if rv["Ma_Nhom"] in cat_opts else cat_opts[0]
                        st.selectbox(
                            "Xếp vào giỏ chi tiêu", cat_opts, index=cat_opts.index(cur),
                            format_func=lambda k: CATEGORIES[k]["name"],
                            key=f"sel_{source_id}_{gid}",
                        )
        d1, d2 = st.columns(2)
        with d1:
            if st.button(f"Duyệt tất cả ({len(review_df)} khoản) & Chốt sổ ngay", type="primary", use_container_width=True):
                new_ov = dict(overrides)
                for gid in review_df["Ma_GD"]:
                    new_ov[gid] = st.session_state.get(f"sel_{source_id}_{gid}")
                save_report(
                    user_id, active_rep["title"], active_rep["file_name"],
                    total_actual, total_budget, "Đã chốt",
                    df_tx.to_dict("records"), current_budget.to_dict("records"), new_ov, report_id=active_rid,
                )
                st.rerun()
        with d2:
            if st.button("Chỉ duyệt những dòng đang tích chọn", use_container_width=True):
                new_ov = dict(overrides)
                for gid in review_df["Ma_GD"]:
                    if st.session_state.get(f"chk_{source_id}_{gid}", True):
                        new_ov[gid] = st.session_state.get(f"sel_{source_id}_{gid}")
                rem = len([g for g in review_df["Ma_GD"] if g not in new_ov])
                save_report(
                    user_id, active_rep["title"], active_rep["file_name"],
                    total_actual, total_budget, "Đã chốt" if rem == 0 else "Tạm tính",
                    df_tx.to_dict("records"), current_budget.to_dict("records"), new_ov, report_id=active_rid,
                )
                st.rerun()

    st.markdown("---")
    # Công cụ Tách khoản chi gộp + Phao cứu sinh #2 (? Ví dụ 10 giây)
    sp_hdr1, sp_hdr2 = st.columns([3.2, 1.0], vertical_alignment="center")
    with sp_hdr1:
        st.markdown('<div class="sec-h">Công cụ phụ trợ: Chẻ 1 lần chuyển khoản gộp thành 2 khoản riêng</div>', unsafe_allow_html=True)
    with sp_hdr2:
        with st.popover("? Xem ví dụ 10 giây", use_container_width=True):
            st.markdown("**Khi nào bạn cần dùng công cụ này?**")
            st.markdown(
                "- **Tình huống ngoài đời:** Nhân viên Hùng chuyển khoản 1 cục **`1.350.000 đ`** ghi là: *“Ck a Hung grab + an trua doi tac”*.\n"
                "- **Vấn đề:** Thực ra trong đó có **`350.000 đ`** tiền xe đi lại và **`1.000.000 đ`** tiền ăn tiếp khách.\n"
                "- **Cách làm:** Mở hộp bên dưới, gõ `350.000` vào Phần 1 ➔ Máy **tự trừ ra đúng `1.000.000`** cho Phần 2 để không bao giờ bị lệch tiền với ngân hàng!"
            )

    with st.expander("Mở công cụ Chẻ đôi khoản chuyển khoản gộp", expanded=False):
        splittable = df_out[(~df_out["Is_Excluded"]) & (df_out["So_Tien"] >= 100_000)].copy()
        if not splittable.empty:
            def _split_priority(r):
                d_raw = str(r["Noi_Dung_CK"])
                if "+" in d_raw:
                    return 0
                if r["Ma_Nhom"] in ("EXP-01", "EXP-02", "EXP-09", "EXP-10"):
                    return 3
                if r["Can_Nguoi_Duyet"]:
                    return 1
                return 2

            splittable["_prio"] = splittable.apply(_split_priority, axis=1)
            splittable = splittable.sort_values(["_prio", "So_Tien"], ascending=[True, True])
            split_gids = splittable["Ma_GD"].tolist()
            gid_map = {
                r["Ma_GD"]: (
                    f"{'[Đang chi gộp – Nên tách] ' if r['_prio'] == 0 else ''}"
                    f"{r['Ma_GD']} · {r['So_Tien']:,.0f} đ — “{r['Noi_Dung_CK']}”"
                )
                for _, r in splittable.iterrows()
            }
            chosen_gid = st.selectbox(
                "Chọn dòng chuyển khoản bị gộp",
                split_gids,
                format_func=lambda g: gid_map.get(g, g),
                key=f"split_pick_{source_id}",
            )
            orig_row = df_tx[df_tx["Ma_GD"].astype(str) == str(chosen_gid)].iloc[0]
            orig_amt = int(float(orig_row["So_Tien"]))
            orig_desc = str(orig_row["Noi_Dung_CK"])
            default_part1 = 350_000 if orig_amt == 1_350_000 else max(50_000, round((orig_amt * 0.35) / 10_000) * 10_000)
            if default_part1 >= orig_amt:
                default_part1 = orig_amt // 2

            sp_c1, sp_c2 = st.columns(2)
            with sp_c1:
                st.markdown(f"**Khoản thứ 1 (`{chosen_gid}-A`)**")
                amt_a = st.number_input(
                    "Số tiền Khoản 1 (VNĐ)",
                    min_value=10_000, max_value=max(10_000, orig_amt - 10_000),
                    value=int(default_part1), step=50_000,
                    key=f"sp_amt_{source_id}_{chosen_gid}",
                )
                desc_a = st.text_input("Ghi chú Khoản 1", value=f"{orig_desc} (Phần 1)", key=f"sp_da_{source_id}_{chosen_gid}")
                cat_a = st.selectbox(
                    "Xếp Khoản 1 vào giỏ", cat_opts,
                    index=cat_opts.index("EXP-07") if "EXP-07" in cat_opts else 0,
                    format_func=lambda k: CATEGORIES[k]["name"],
                    key=f"sp_ca_{source_id}_{chosen_gid}",
                )
            amt_b = orig_amt - int(amt_a)
            with sp_c2:
                st.markdown(f"**Khoản thứ 2 (`{chosen_gid}-B` · Máy tự trừ cân đối)**")
                st.text_input(
                    "Số tiền Khoản 2 còn lại",
                    value=f"{amt_b:,.0f} đ (Cộng lại đúng = {orig_amt:,.0f} đ)",
                    disabled=True, key=f"sp_amtb_{source_id}_{chosen_gid}_{amt_b}",
                )
                desc_b = st.text_input("Ghi chú Khoản 2", value=f"{orig_desc} (Phần 2)", key=f"sp_db_{source_id}_{chosen_gid}")
                cat_b = st.selectbox(
                    "Xếp Khoản 2 vào giỏ", cat_opts,
                    index=cat_opts.index("EXP-04") if "EXP-04" in cat_opts else 0,
                    format_func=lambda k: CATEGORIES[k]["name"],
                    key=f"sp_cb_{source_id}_{chosen_gid}",
                )

            if st.button("Chẻ thành 2 khoản riêng & Lưu lại", type="primary", key=f"do_split_{source_id}"):
                new_tx_list = []
                for rec in df_tx.to_dict("records"):
                    if str(rec.get("Ma_GD")) == str(chosen_gid):
                        rec_a, rec_b = dict(rec), dict(rec)
                        rec_a["Ma_GD"], rec_a["So_Tien"], rec_a["Noi_Dung_CK"] = f"{chosen_gid}-A", float(amt_a), desc_a.strip() or orig_desc
                        rec_b["Ma_GD"], rec_b["So_Tien"], rec_b["Noi_Dung_CK"] = f"{chosen_gid}-B", float(amt_b), desc_b.strip() or orig_desc
                        new_tx_list.extend([rec_a, rec_b])
                    else:
                        new_tx_list.append(rec)
                new_ov = dict(overrides)
                new_ov.pop(str(chosen_gid), None)
                new_ov[f"{chosen_gid}-A"], new_ov[f"{chosen_gid}-B"] = cat_a, cat_b
                save_report(
                    user_id, active_rep["title"], active_rep["file_name"],
                    total_actual, total_budget, "Tạm tính",
                    new_tx_list, current_budget.to_dict("records"), new_ov, report_id=active_rid,
                )
                st.rerun()

    with st.expander("Dạy máy nhớ từ viết tắt riêng của công ty bạn (VD: cứ gặp 'a tuan' là xếp vào Tiếp khách)"):
        with st.form("learn_rule_form"):
            r1, r2 = st.columns([1.2, 1])
            with r1:
                kw_input = st.text_input("Từ viết tắt hay gặp trong sao kê", placeholder="VD: a tuan, chi hoa, xuong in minh")
            with r2:
                cat_input = st.selectbox("Tự động bỏ vào giỏ", cat_opts, format_func=lambda k: CATEGORIES[k]["name"])
            if st.form_submit_button("Lưu lại cho các tháng sau", type="primary") and kw_input.strip():
                upsert_user_rule(user_id, strip_accents(kw_input.strip()), cat_input)
                st.success(f"Đã nhớ: Từ nay cứ gặp “{kw_input}” máy sẽ tự xếp vào {CATEGORIES[cat_input]['name']}!")
                st.rerun()

    if overrides:
        with st.expander(f"Xem lại {len(overrides)} khoản bạn đã duyệt (Có thể bấm Hoàn tác nếu muốn duyệt lại)"):
            render_table(df_out[df_out["Ma_GD"].isin(list(overrides.keys()))][["Ma_GD", "Ngay", "So_Tien", "Noi_Dung_CK", "Ma_Nhom"]], max_height=280)
            if st.button("Hủy duyệt để kiểm tra lại từ đầu"):
                save_report(
                    user_id, active_rep["title"], active_rep["file_name"],
                    total_actual, total_budget, "Tạm tính",
                    df_tx.to_dict("records"), current_budget.to_dict("records"), {}, report_id=active_rid,
                )
                st.rerun()

# ===========================================================================
# BƯỚC 3: ĐÒI HÓA ĐƠN THIẾU ĐỂ CỨU TIỀN THUẾ & BẮT NHÂN VIÊN CHẺ NHỎ TIỀN
# ===========================================================================
elif cur_step == 3:
    take3 = (
        f"<b>Vì sao màn hình này cứu tiền tươi thóc thật cho bạn?</b> Công ty đang có <b>{tax_info['missing_inv_count']} khoản tiêu tiền thật nhưng nhân viên quên lấy Hóa đơn đỏ</b> "
        f"(tổng {tax_info['recoverable_cost_vnd']:,.0f} đ). Nếu không đòi về kịp, cơ quan Thuế sẽ gạch bỏ và phạt công ty đóng thêm <b>{tax_info['cit_loss_risk_vnd']:,.0f} đ tiền thuế (20%)</b>! "
        f"Ngoài ra máy còn phát hiện <b>{len(structuring_alerts)} vụ nhân viên chẻ nhỏ tiền</b> để né xin chữ ký bạn."
    )
    ctx3 = (
        f"Điểm an toàn hóa đơn thuế: {tax_info['tax_score']}/100. "
        f"Tiền thuế 20% nguy cơ mất oan: {tax_info['cit_loss_risk_vnd']:,.0f} đ. "
        f"Tiền thuế cứu lại được ngay nếu đòi đủ {tax_info['missing_inv_count']} hóa đơn thiếu: {tax_info['recoverable_cit_vnd']:,.0f} đ. "
        f"Nhân sự nợ nhiều hóa đơn nhất: {[(c['Nguoi_Chi'], c['Tong_Tien_Thieu']) for c in tax_info['chasers'][:3]]}. "
        f"Các vụ chẻ nhỏ tiền lách hạn mức {high_val:,.0f} đ: {[(a['Nguoi_Chi'], a['So_Giao_Dich_Nho'], a['Tong_Cong_Don']) for a in structuring_alerts]}."
    )
    render_step_ai_lifeline(3, take3, "danger" if audit_flag_count > 0 else "ok", ctx3, source_id)
    st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)

    gauge_svg = render_tax_gauge_svg(tax_info["tax_score"], tax_info["score_label"])
    st.markdown(
        f'<div class="tax-hero">{gauge_svg}'
        f'<div class="tax-hero-right">'
        f"<h3>Bảng đo Sức khỏe Hóa đơn Thuế của Công ty</h3>"
        f'<div class="tax-hero-desc">'
        f"Phép tính cực dễ hiểu: Cứ mỗi <b>10 triệu</b> nhân viên đi mua đồ mà quên lấy Hóa đơn đỏ điện tử về cho công ty, cuối năm bạn bị cơ quan Thuế phạt đóng thêm <b>2 triệu (20%)</b> tiền thuế!"
        f"</div>"
        f'<div class="tax-stat-grid">'
        f'<div class="tax-stat-tile"><div class="tax-stat-lbl">Tiền Thuế sắp mất oan (20%)</div>'
        f'<div class="tax-stat-val" style="color:#FCA5A5 !important">{tax_info["cit_loss_risk_vnd"]:,.0f} đ</div>'
        f'<div class="tax-stat-sub">Tính trên {tax_info["total_risk_vnd"]:,.0f} đ thiếu HĐ / tiền phạt</div></div>'
        f'<div class="tax-stat-tile"><div class="tax-stat-lbl">Tiền Thuế cứu lại được ngay</div>'
        f'<div class="tax-stat-val" style="color:#6EE7B7 !important">{tax_info["recoverable_cit_vnd"]:,.0f} đ</div>'
        f'<div class="tax-stat-sub">Chỉ cần đòi đủ {tax_info["missing_inv_count"]} tờ hóa đơn bên dưới</div></div>'
        f'<div class="tax-stat-tile"><div class="tax-stat-lbl">Hóa đơn .xml đã ghép xong</div>'
        f'<div class="tax-stat-val">{tax_info["xml_matched_count"]} tờ</div>'
        f'<div class="tax-stat-sub">Đã an toàn 100% trước cơ quan Thuế</div></div>'
        f"</div></div></div>",
        unsafe_allow_html=True,
    )

    sub_t1, sub_t2, sub_t3 = st.tabs([
        f"Việc 1: Copy tin nhắn Zalo đòi hóa đơn ({tax_info['missing_inv_count']} khoản)",
        "Việc 2: Ghép file Hóa đơn gốc (.xml) nhà cung cấp gửi về",
        f"Việc 3: Xem ai đang chẻ nhỏ tiền né chữ ký Sếp ({len(structuring_alerts)} vụ)",
    ])

    with sub_t1:
        chasers = tax_info["chasers"]
        if not chasers:
            st.success("Tuyệt vời! Không có nhân viên nào đang nợ hóa đơn đỏ của công ty.")
        else:
            c_chase_l, c_chase_r = st.columns([1.15, 1.15])
            with c_chase_l:
                st.markdown('<div class="sec-h">1. Chọn nhân viên đang quên nộp Hóa đơn</div>', unsafe_allow_html=True)
                emp_labels = [
                    f"{c['Nguoi_Chi']} ({c['Phong_Ban']}) — Quên {c['So_Khoan_Thieu']} hóa đơn · Làm công ty sắp mất {c['Thue_Cuu_Duoc']:,.0f} đ thuế"
                    for c in chasers
                ]
                sel_emp_idx = st.selectbox(
                    "Danh sách người đang nợ hóa đơn (xếp từ cao xuống thấp)",
                    range(len(chasers)),
                    format_func=lambda i: emp_labels[i],
                    key=f"chase_emp_{source_id}",
                )
                chosen_chaser = chasers[sel_emp_idx]

                t_col1, t_col2 = st.columns(2)
                with t_col1:
                    tone_opt = st.selectbox(
                        "Chọn kiểu lời nhắn",
                        ["Nhắn Zalo nhẹ nhàng lịch sự", "Email nghiêm túc của Kế toán", "Nhắc khẩn cấp trước giờ chốt sổ"],
                        key=f"chase_tone_{source_id}",
                    )
                with t_col2:
                    dl_opt = st.text_input("Hạn chót bắt phải nộp", value="17h00 Thứ Sáu tuần này", key=f"chase_dl_{source_id}")

                msg_cache_key = f"chaser_msg_{source_id}_{chosen_chaser['Nguoi_Chi']}"
                current_msg = st.session_state.get(msg_cache_key, chosen_chaser["Tin_Nhan_Mau"])

                b_ai_c, b_dl_c = st.columns(2)
                with b_ai_c:
                    if st.button("Nhờ AI viết lại lời nhắn", use_container_width=True, key=f"ai_chase_{source_id}"):
                        with st.spinner("AI đang viết lại tin nhắn..."):
                            st.session_state[msg_cache_key] = polish_chaser_with_gemini(chosen_chaser, tone_opt, dl_opt, API_KEY, model=GEMINI_MODEL)
                            current_msg = st.session_state[msg_cache_key]
                with b_dl_c:
                    all_txt = ("\n" + "=" * 68 + "\n\n").join(c["Tin_Nhan_Mau"] for c in chasers)
                    st.download_button(
                        f"Tải lời nhắc tất cả ({len(chasers)} người)",
                        data=all_txt.encode("utf-8-sig"),
                        file_name="Tin_Nhan_Doi_Hoa_Don.txt",
                        mime="text/plain",
                        use_container_width=True,
                    )

            with c_chase_r:
                st.markdown('<div class="sec-h">2. Bấm nút Copy ở góc khung này rồi dán vào Zalo gửi luôn</div>', unsafe_allow_html=True)
                st.code(current_msg, language="text")

            with st.expander(f"Xem bảng liệt kê toàn bộ {tax_info['risk_count']} khoản thiếu hóa đơn & tiền nộp phạt"):
                render_table(tax_info["df_risks"][["Ma_GD", "Ngay", "Nguoi_Chi", "So_Tien", "Loai_Rui_Ro", "Thue_TNDN_Nguy_Co", "Noi_Dung_CK"]], max_height=340)

    with sub_t2:
        xh1, xh2 = st.columns([3.2, 1.0], vertical_alignment="center")
        with xh1:
            st.markdown('<div class="sec-h">Khi nhà cung cấp gửi file Hóa đơn điện tử (.xml) về, thả vào đây để máy tự gạch nợ</div>', unsafe_allow_html=True)
        with xh2:
            with st.popover("? File .xml là gì?", use_container_width=True):
                st.markdown(
                    "**Giải thích trong 10 giây:**\n"
                    "- Khi mua hàng ở Việt Nam hiện nay, người bán sẽ gửi qua email cho bạn 1 file hóa đơn gốc có đuôi **`.xml`**.\n"
                    "- Thay vì phải mở từng file lên dò mắt xem nó là của lần chuyển khoản nào, bạn chỉ cần thả cả cục vào đây ➔ Máy tự tìm đúng dòng đang nợ hóa đơn để ghép vào và cộng điểm an toàn Thuế ngay!"
                )

        x_col1, x_col2 = st.columns([1.7, 1.3], vertical_alignment="bottom")
        with x_col1:
            xml_files = st.file_uploader(
                "Chọn file Hóa đơn điện tử (.xml) từ máy tính",
                type=["xml"], accept_multiple_files=True, key=f"xml_up_{source_id}",
            )
        with x_col2:
            if st.button("Chưa có file .xml? Bấm thử ghép tự động với Bộ Hóa đơn Mẫu!", type="primary", use_container_width=True, key=f"sample_xml_btn_{source_id}"):
                st.session_state[f"use_sample_xml_{source_id}"] = True

        parsed_xmls = []
        if xml_files:
            st.session_state[f"use_sample_xml_{source_id}"] = False
            for xf in xml_files:
                p_inv = parse_einvoice_xml(xf.getvalue(), xf.name)
                if p_inv:
                    parsed_xmls.append(p_inv)
        elif st.session_state.get(f"use_sample_xml_{source_id}", False):
            parsed_xmls = generate_adaptive_sample_xmls(df_tx, XML_SAMPLE_DIR)

        if parsed_xmls:
            matched_list = match_xml_invoices_to_transactions(parsed_xmls, df_tx)
            df_xml_match = pd.DataFrame(matched_list)
            render_table(
                df_xml_match[["So_Hoa_Don", "Ngay_Lap", "Nha_Cung_Cap", "Tong_Thanh_Toan", "Ma_GD_Khop", "Do_Chinh_Xac_Khop", "Ket_Qua_Doi_Chieu"]],
                max_height=280,
            )
            valid_matches = [m for m in matched_list if m["Da_Khop"]]
            if valid_matches:
                saved_now = round(sum(float(m["Tong_Thanh_Toan"]) for m in valid_matches) * 0.20)
                if st.button(
                    f"Xác nhận ghép {len(valid_matches)} Hóa đơn này ➔ Cứu ngay {saved_now:,.0f} đ tiền Thuế!",
                    type="primary", use_container_width=True, key=f"apply_xml_{source_id}",
                ):
                    match_by_gid = {m["Ma_GD_Khop"]: m for m in valid_matches}
                    updated_tx = []
                    for rec in df_tx.to_dict("records"):
                        g = str(rec.get("Ma_GD", ""))
                        if g in match_by_gid:
                            rec = dict(rec)
                            rec["Co_Hoa_Don"] = f"Có (Đã khớp XML #{match_by_gid[g]['So_Hoa_Don']})"
                        updated_tx.append(rec)
                    save_report(
                        user_id, active_rep["title"], active_rep["file_name"],
                        total_actual, total_budget, active_rep["status"],
                        updated_tx, current_budget.to_dict("records"), overrides, report_id=active_rid,
                    )
                    st.session_state[f"use_sample_xml_{source_id}"] = False
                    st.rerun()

    with sub_t3:
        sh1, sh2 = st.columns([3.2, 1.0], vertical_alignment="center")
        with sh1:
            st.markdown(f'<div class="sec-h">Phát hiện nhân viên chẻ nhỏ nhiều lần chuyển tiền để né mức duyệt {high_val/1e6:,.0f} triệu của bạn</div>', unsafe_allow_html=True)
        with sh2:
            with st.popover("? Ví dụ mánh khóe này", use_container_width=True):
                st.markdown(
                    f"- Bạn đặt luật: **Trên {high_val/1e6:,.0f} triệu phải hỏi ý kiến Sếp**.\n"
                    "- Nhân viên muốn tiêu **14,5 triệu** nhưng sợ bạn không cho, bèn **tự chẻ làm 5 lần chuyển nhỏ (2–4 triệu/lần)** trong vài ngày liên tiếp.\n"
                    "- Phần mềm thường nhìn từng lệnh nhỏ tưởng hợp lệ, nhưng ExpenseGuard cộng ngầm 7 ngày liên tiếp và **bắt sống ngay bên dưới**!"
                )

        if not structuring_alerts:
            st.success(f"Không phát hiện ai có hành vi chẻ nhỏ tiền để né mức duyệt {high_val:,.0f} đ trong kỳ này.")
        else:
            for al in structuring_alerts:
                sev_cls = "" if al["Muc_Do"] == "Cao" else "med"
                pill_cls = "pill-red" if al["Muc_Do"] == "Cao" else "pill-yellow"
                st.markdown(
                    f'<div class="struct-card {sev_cls}">'
                    f'<div class="struct-top">'
                    f'<div class="struct-who">Nhân sự: {_html.escape(al["Nguoi_Chi"])} (Bộ phận {_html.escape(al["Phong_Ban"])}) '
                    f'<span class="pill pill-blue">{_html.escape(al["Ten_Nhom"])}</span></div>'
                    f'<span class="pill {pill_cls}">Đã vượt +{al["Vuot_Nguong_%"]:.0f}% trần tự quyết</span>'
                    f"</div>"
                    f'<div class="struct-metrics">'
                    f'<div><div class="sm-lbl">Tổng tiền chẻ ra</div><div class="sm-val" style="color:#B91C1C">{al["Tong_Cong_Don"]:,.0f} đ</div></div>'
                    f'<div><div class="sm-lbl">Số lần chẻ nhỏ</div><div class="sm-val">{al["So_Giao_Dich_Nho"]} lần liên tiếp</div></div>'
                    f'<div><div class="sm-lbl">Mỗi lần chỉ chuyển</div><div class="sm-val">~{al["Trung_Binh_Lenh"]:,.0f} đ (&lt; {high_val/1e6:.0f} tr)</div></div>'
                    f'<div><div class="sm-lbl">Diễn ra trong</div><div class="sm-val">{_html.escape(al["Khoang_Thoi_Gian"])}</div></div>'
                    f"</div></div>",
                    unsafe_allow_html=True,
                )
                with st.expander(f"Xem bằng chứng {al['So_Giao_Dich_Nho']} lần chuyển khoản của {al['Nguoi_Chi']} ({al['Danh_Sach_GD']})"):
                    render_table(pd.DataFrame(al["Chi_Tiet"]), max_height=230)

        saas = leak_info["saas_summary"]
        with st.expander(f"Xem thêm: Rà soát tiền mua Phần mềm hàng tháng ({saas.get('annualized_vnd', 0)/1e6:,.1f} triệu/năm) & Người hay quên lấy hóa đơn"):
            sc1, sc2 = st.columns(2)
            with sc1:
                st.markdown("**Các phần mềm trả phí định kỳ (nên tắt nếu nhân viên đã nghỉ):**")
                render_table(saas.get("df_saas"), max_height=240)
            with sc2:
                st.markdown("**Nhân sự quên lấy hóa đơn lặp lại từ 2 lần trở lên:**")
                render_table(leak_info.get("repeat_no_inv"), max_height=240)

    st.markdown("---")
    cta3_l, cta3_r = st.columns([1.8, 1.2], vertical_alignment="center")
    with cta3_l:
        st.markdown("**Bước tiếp theo:** Hãy thử tính xem với tốc độ tiêu tiền hiện tại, két tiền của công ty còn trụ vững được bao nhiêu tháng nữa!")
    with cta3_r:
        if st.button("Sang Bước 4: Xem két tiền còn trụ được mấy tháng ➔", type="primary", use_container_width=True):
            go_to_step(4)

# ===========================================================================
# BƯỚC 4: KÉT TIỀN CÒN TRỤ ĐƯỢC MẤY THÁNG? (GIẢ LẬP CẮT GIẢM CỰC DỄ)
# ===========================================================================
elif cur_step == 4:
    for c_code in ADJUSTABLE_CATS:
        st.session_state.setdefault(f"sim_adj_{source_id}_{c_code}", 0)
    st.session_state.setdefault(f"sim_rev_delta_{source_id}", 0)

    default_rev = max(30_000_000, round((total_actual * 0.80) / 5_000_000) * 5_000_000) if total_actual > 0 else 300_000_000
    default_cash = max(100_000_000, round((total_actual * 2.2) / 10_000_000) * 10_000_000) if total_actual > 0 else 800_000_000

    cash_val = float(st.session_state.get(f"sim_cash_{source_id}", default_cash))
    rev_val = float(st.session_state.get(f"sim_rev_{source_id}", default_rev))
    rev_d_val = float(st.session_state.get(f"sim_rev_delta_{source_id}", 0))
    cur_adjs = {c: float(st.session_state.get(f"sim_adj_{source_id}_{c}", 0)) for c in ADJUSTABLE_CATS}

    sim_preview = simulate_what_if_runway(df_out, cash_val, rev_val, rev_d_val, cur_adjs, months=6)

    take4 = (
        f"<b>Hiểu ngay trong 5 giây:</b> Nếu trong két đang có <b>{cash_val/1e6:,.0f} triệu</b>, mỗi tháng bán hàng thu vào <b>{rev_val/1e6:,.0f} triệu</b> "
        f"mà tiêu hết <b>{total_actual/1e6:,.1f} triệu</b>, công ty còn trụ được <b>{sim_preview['base_runway_label']}</b>. "
        "Hãy bấm thử 1 trong 3 nút kịch bản bên dưới để xem nếu tiết kiệm bớt thì giữ lại thêm được bao nhiêu tiền!"
    )
    ctx4 = (
        f"Tiền mặt trong két: {cash_val:,.0f} đ. Doanh thu tháng: {rev_val:,.0f} đ. Chi tiêu hiện tại: {total_actual:,.0f} đ/tháng. "
        f"Thời gian trụ vững nếu giữ nguyên: {sim_preview['base_runway_label']}. "
        f"Sau khi áp dụng mức điều chỉnh hiện tại: tiết kiệm {sim_preview['monthly_savings']:,.0f} đ/tháng, thời gian trụ vững mới: {sim_preview['opt_runway_label']}."
    )
    render_step_ai_lifeline(4, take4, "ok" if sim_preview["opt_net_cf"] >= 0 else "warn", ctx4, source_id)
    st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)

    st.markdown("**1. Bấm chọn thử 1 tình huống giả định (1 chạm):**")
    p1, p2, p3, p4 = st.columns(4)
    with p1:
        if st.button("Tiết kiệm nhẹ (-15% chi linh hoạt)", use_container_width=True, key=f"pre1_{source_id}"):
            for c_code in ADJUSTABLE_CATS:
                st.session_state[f"sim_adj_{source_id}_{c_code}"] = -15
            st.session_state[f"sim_rev_delta_{source_id}"] = 0
            st.rerun()
    with p2:
        if st.button("Thắt lưng buộc bụng (Giữ nguyên lương)", type="primary", use_container_width=True, key=f"pre2_{source_id}"):
            preset_map = {"EXP-03": -30, "EXP-04": -35, "EXP-05": -15, "EXP-06": -20, "EXP-07": -15, "EXP-08": -25}
            for c_code, v in preset_map.items():
                st.session_state[f"sim_adj_{source_id}_{c_code}"] = v
            st.session_state[f"sim_rev_delta_{source_id}"] = 0
            st.rerun()
    with p3:
        if st.button("Nếu buôn bán ế (Doanh thu sụt -20%)", use_container_width=True, key=f"pre3_{source_id}"):
            preset_map = {"EXP-03": -35, "EXP-04": -50, "EXP-05": -20, "EXP-06": -25, "EXP-07": -20, "EXP-08": -35}
            for c_code, v in preset_map.items():
                st.session_state[f"sim_adj_{source_id}_{c_code}"] = v
            st.session_state[f"sim_rev_delta_{source_id}"] = -20
            st.rerun()
    with p4:
        if st.button("Đặt lại như cũ (0%)", use_container_width=True, key=f"pre0_{source_id}"):
            for c_code in ADJUSTABLE_CATS:
                st.session_state[f"sim_adj_{source_id}_{c_code}"] = 0
            st.session_state[f"sim_rev_delta_{source_id}"] = 0
            st.rerun()

    in_c1, in_c2, in_c3 = st.columns([1.15, 1.15, 1.1])
    with in_c1:
        cash_on_hand = st.number_input("Tiền mặt hiện có trong két & ngân hàng (VNĐ)", min_value=0, value=int(default_cash), step=50_000_000, key=f"sim_cash_{source_id}")
        st.caption(f"= **{cash_on_hand/1e6:,.1f} triệu VNĐ**")
    with in_c2:
        monthly_rev = st.number_input("Tiền bán hàng thu vào trung bình mỗi tháng (VNĐ)", min_value=0, value=int(default_rev), step=20_000_000, key=f"sim_rev_{source_id}")
        st.caption(f"= **{monthly_rev/1e6:,.1f} triệu VNĐ / tháng**")
    with in_c3:
        rev_delta = st.slider("Giả sử tiền bán hàng tăng / giảm (%)", min_value=-40, max_value=40, step=5, key=f"sim_rev_delta_{source_id}")
        st.caption(f"Thu vào theo kịch bản: **{(monthly_rev * (1 + rev_delta/100))/1e6:,.1f} triệu/tháng**")

    with st.expander("Tự tay kéo thanh trượt cắt giảm riêng từng khoản chi (Lương nhân viên & Tiền thuê nhà luôn được giữ nguyên)", expanded=False):
        cat_actual_lookup = valid_df.groupby("Ma_Nhom")["So_Tien"].sum().to_dict() if not valid_df.empty else {}
        sl_cols = st.columns(3)
        for idx_c, c_code in enumerate(ADJUSTABLE_CATS):
            cur_c_spend = float(cat_actual_lookup.get(c_code, 0.0))
            with sl_cols[idx_c % 3]:
                st.slider(
                    f"{CATEGORIES[c_code]['name']} ({cur_c_spend/1e6:,.1f} tr)",
                    min_value=-60, max_value=30, step=5, key=f"sim_adj_{source_id}_{c_code}",
                )

    adjustments_pct = {c: float(st.session_state[f"sim_adj_{source_id}_{c}"]) for c in ADJUSTABLE_CATS}
    sim = simulate_what_if_runway(df_out, float(cash_on_hand), float(monthly_rev), float(rev_delta), adjustments_pct, months=6)

    sav_m = sim["monthly_savings"]
    end_diff = sim["ending_cash_opt"] - sim["ending_cash_base"]
    st.markdown(
        f'<div class="sim-kpi-grid">'
        f'<div class="sim-kpi" style="--c:#2563EB"><div class="sim-kpi-lbl">Tiền tiêu mỗi tháng sau khi chỉnh</div>'
        f'<div class="sim-kpi-val">{sim["optimized_cost"]/1e6:,.1f} tr đ</div>'
        f'<span class="sim-kpi-delta {"pill-green" if sav_m >= 0 else "pill-red"}">Giữ lại {sav_m/1e6:+,.1f} tr/tháng</span></div>'
        f'<div class="sim-kpi" style="--c:{"#10B981" if sim["opt_net_cf"] >= 0 else "#F59E0B"}"><div class="sim-kpi-lbl">Mỗi tháng Dư ra (+) hay Hụt đi (-)</div>'
        f'<div class="sim-kpi-val">{sim["opt_net_cf"]/1e6:+,.1f} tr đ</div>'
        f'<span class="sim-kpi-delta pill-grey">Cách tiêu cũ: {sim["base_net_cf"]/1e6:+,.1f} tr/tháng</span></div>'
        f'<div class="sim-kpi" style="--c:{"#10B981" if sim["opt_runway_num"] >= 12 else "#DC2626"}"><div class="sim-kpi-lbl">Két tiền đủ sức trụ được bao lâu?</div>'
        f'<div class="sim-kpi-val">{_html.escape(sim["opt_runway_label"])}</div>'
        f'<span class="sim-kpi-delta pill-blue">Cách tiêu cũ: {_html.escape(sim["base_runway_label"])}</span></div>'
        f'<div class="sim-kpi" style="--c:#1B365D"><div class="sim-kpi-lbl">Tiền còn trong két sau 6 tháng nữa</div>'
        f'<div class="sim-kpi-val">{sim["ending_cash_opt"]/1e6:,.1f} tr đ</div>'
        f'<span class="sim-kpi-delta {"pill-green" if end_diff >= 0 else "pill-red"}">Nhiều hơn cách cũ {end_diff/1e6:+,.1f} tr</span></div>'
        f"</div>",
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="sec-h">Biểu đồ Tiền trong két 6 tháng tới: Cách tiêu cũ (Nét đứt xám) vs. Sau khi tiết kiệm (Đường xanh)</div>'
        '<div class="sec-sub">Đường màu xanh càng nằm cao hơn đường xám tức là két tiền của công ty càng dày và an toàn!</div>',
        unsafe_allow_html=True,
    )
    tl_df = sim["df_timeline"]
    order_ky = ["Hiện tại"] + [f"Tháng +{m}" for m in range(1, 7)]
    line_base = alt.Chart(tl_df).encode(
        x=alt.X("Ky:N", sort=order_ky, title=None, axis=alt.Axis(labelAngle=0, labelFontSize=12.5)),
        y=alt.Y("Trieu_VND:Q", title="Tiền còn trong két (Triệu VNĐ)", axis=alt.Axis(labelFontSize=12.5, titleFontSize=13.5)),
        color=alt.Color(
            "Kich_Ban:N",
            scale=alt.Scale(domain=["Kịch bản giữ nguyên", "Kịch bản tối ưu CFO"], range=["#94A3B8", "#2563EB"]),
            legend=alt.Legend(title=None, orient="top", labelFontSize=13),
        ),
    )
    lines = line_base.mark_line(strokeWidth=3.6).encode(
        strokeDash=alt.condition(alt.datum.Kich_Ban == "Kịch bản giữ nguyên", alt.value([6, 4]), alt.value([1, 0]))
    )
    pts = line_base.mark_point(filled=True, size=95).encode(
        tooltip=[alt.Tooltip("Ky:N", title="Thời điểm"), alt.Tooltip("Kich_Ban:N"), alt.Tooltip("So_Du_Tien_Mat:Q", title="Tiền còn (đ)", format=",.0f")]
    )
    zero_rule = alt.Chart(pd.DataFrame({"y": [0]})).mark_rule(color="#DC2626", strokeDash=[5, 4], strokeWidth=2).encode(y="y:Q")
    st.altair_chart((lines + pts + zero_rule).properties(height=360), use_container_width=True)

    st.markdown("---")
    st.markdown('<div class="sec-h">Không biết nên cắt khoản nào? Nhờ AI gợi ý kế hoạch tiết kiệm hộ bạn</div>', unsafe_allow_html=True)
    adv_c1, adv_c2 = st.columns([1.2, 1], vertical_alignment="top")
    with adv_c1:
        target_cut = st.number_input(
            "Bạn muốn mỗi tháng giữ lại thêm được bao nhiêu tiền? (VNĐ)",
            min_value=1_000_000,
            value=max(3_000_000, min(35_000_000, int(round((total_actual * 0.1) / 1_000_000) * 1_000_000))) if total_actual > 0 else 10_000_000,
            step=2_000_000, key=f"target_cut_{source_id}",
        )
        st.caption(f"Mục tiêu giữ lại: **{target_cut/1e6:,.1f} triệu VNĐ / tháng**")
    with adv_c2:
        st.write("")
        if st.button("Nhờ AI chỉ rõ nên cắt giảm ở đâu", type="primary", use_container_width=True, key=f"btn_ai_cut_{source_id}"):
            with st.spinner("AI đang tìm chỗ tiêu lãng phí để lên kế hoạch cho bạn..."):
                st.session_state[f"ai_cut_plan_{source_id}"] = ai_recommend_cost_cuts(
                    float(target_cut), df_out, df_b, structuring_alerts, API_KEY, model=GEMINI_MODEL
                )
    if st.session_state.get(f"ai_cut_plan_{source_id}"):
        with st.container(border=True):
            st.markdown(st.session_state[f"ai_cut_plan_{source_id}"])

    st.markdown("---")
    cta4_l, cta4_r = st.columns([1.8, 1.2], vertical_alignment="center")
    with cta4_l:
        st.markdown("**Bước cuối cùng:** Tải toàn bộ sổ báo cáo Excel đã được kẻ bảng và tô màu sạch đẹp về máy tính!")
    with cta4_r:
        if st.button("Sang Bước 5: Tải file báo cáo Excel sạch về máy ➔", type="primary", use_container_width=True):
            go_to_step(5)

# ===========================================================================
# BƯỚC 5: TẢI FILE EXCEL SẠCH ĐẸP & XEM SỔ CHI TIẾT
# ===========================================================================
else:
    is_final = review_count == 0
    tag = "Chinh_Thuc" if is_final else "Tam_Tinh"
    take5 = (
        f"<b>Sẵn sàng tải về máy!</b> File Excel xuất ra đã được kẻ khung, tô màu tự động và chia sẵn thành <b>4 bảng riêng biệt</b>: "
        "(1) Tổng hợp chi tiêu các phòng, (2) Chi tiết từng giao dịch, (3) Danh sách quên hóa đơn Thuế và (4) Các vụ chẻ nhỏ tiền."
        + ("" if is_final else f" <i>(Lưu ý: Bạn vẫn còn {review_count} khoản chưa bấm Duyệt ở Bước 2 nên file hiện mang nhãn Tạm tính).</i>")
    )
    ctx5 = f"Tổng số dòng đã xử lý: {len(df_out)} dòng ({len(valid_df)} khoản chi thật, {excluded_count} dòng gạch bỏ). Trạng thái sổ: {'Chính thức' if is_final else 'Tạm tính'}."
    render_step_ai_lifeline(5, take5, "ok" if is_final else "warn", ctx5, source_id)
    st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)

    # Đặt 2 nút Tải File ngay đầu màn hình Bước 5 để khách hàng thấy ngay không phải cuộn
    e1, e2 = st.columns(2)
    with e1:
        st.download_button(
            f"Tải File Excel Quản trị 4 Bảng Đầy đủ ({'Bản Chốt sổ Chính thức' if is_final else 'Bản Tạm tính'})",
            data=export_formatted_excel(df_out, df_b, tax_info=tax_info, structuring_alerts=structuring_alerts),
            file_name=f"Bao_Cao_ExpenseGuard_{tag}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    with e2:
        st.download_button(
            "Tải File CSV (Mở bằng Excel / Google Sheets)",
            data=export_utf8_csv(df_out),
            file_name=f"Bao_Cao_ExpenseGuard_{tag}.csv",
            mime="text/csv",
            use_container_width=True,
        )

    st.markdown("---")
    st.markdown('<div class="sec-h">Bảng tra cứu toàn bộ các dòng giao dịch</div>', unsafe_allow_html=True)
    filter_opt = st.radio(
        "Lọc xem nhanh",
        [
            f"Xem tất cả ({len(df_out)})",
            f"Khoản tiêu thật ({len(valid_df)})",
            f"Đã gạch bỏ nội bộ/tạm ứng ({excluded_count})",
            f"Thiếu hóa đơn đỏ / Tiền phạt ({tax_info['risk_count']})",
            f"Quẹt tiền vọt cao ({anomaly_count})",
        ],
        horizontal=True,
        label_visibility="collapsed",
    )
    view = df_out.copy()
    if filter_opt.startswith("Khoản tiêu thật"):
        view = view[~view["Is_Excluded"]]
    elif filter_opt.startswith("Đã gạch bỏ"):
        view = view[view["Is_Excluded"]]
    elif filter_opt.startswith("Thiếu hóa đơn"):
        view = view[view["Hop_Le_Thue"].str.startswith("Không (")]
    elif filter_opt.startswith("Quẹt tiền"):
        view = view[view["Anomaly"]]

    render_table(view[["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Nguoi_Chi", "Ma_Nhom", "Hop_Le_Thue", "Layer_Xu_Ly", "Anomaly"]], max_height=500)

# ---------------------------------------------------------------------------
# Chatbot nổi góc dưới phải (Có sẵn 3 nút bấm hỏi nhanh 1 chạm – Không bắt phải gõ chữ!)
# ---------------------------------------------------------------------------
extra_ai_ctx = json.dumps(
    {
        "diem_an_toan_thue": tax_info["tax_score"],
        "thue_tndn_20_nguy_co_mat": tax_info["cit_loss_risk_vnd"],
        "nhan_su_no_hoa_don": [
            {"nguoi_chi": c["Nguoi_Chi"], "phong_ban": c["Phong_Ban"], "so_hd_thieu": c["So_Khoan_Thieu"], "tong_tien": c["Tong_Tien_Thieu"]}
            for c in tax_info["chasers"]
        ],
        "nghi_van_che_nho_tien": [
            {"nguoi_chi": a["Nguoi_Chi"], "nhom": a["Ten_Nhom"], "so_lan": a["So_Giao_Dich_Nho"], "tong_tien": a["Tong_Cong_Don"]}
            for a in structuring_alerts
        ],
    },
    ensure_ascii=False,
)

with st.container(key="fab_chat"):
    with st.popover("●  Hỏi Trợ lý AI"):
        st.markdown("**Hỏi bất cứ điều gì bằng tiếng Việt bình thường**")
        st.caption("Không cần tự gõ — bấm thử 1 trong 3 câu hỏi nhanh dưới đây:")

        quick_q = None
        if st.button("1. Tóm tắt 3 điều nguy hiểm nhất tháng này cho tôi?", use_container_width=True, key=f"qq1_{source_id}"):
            quick_q = "Tóm tắt thật dễ hiểu 3 điểm nguy hiểm nhất về tiền bạc trong báo cáo này và chỉ tôi cần làm gì ngay?"
        if st.button("2. Ai đang quên lấy hóa đơn làm mất tiền Thuế?", use_container_width=True, key=f"qq2_{source_id}"):
            quick_q = "Công ty sắp mất oan bao nhiêu tiền thuế 20% và những nhân viên nào đang nợ hóa đơn nhiều nhất?"
        if st.button("3. Có nhân viên nào lén chẻ nhỏ tiền né chữ ký tôi không?", use_container_width=True, key=f"qq3_{source_id}"):
            quick_q = "Có nhân sự nào đang chia nhỏ nhiều lần chuyển khoản liên tiếp để lách hạn mức duyệt không? Nêu rõ tên và số tiền."

        history = get_chat_messages(user_id, active_rid)
        chat_box = st.container(height=240)
        with st.form("chat_form", clear_on_submit=True):
            q = st.text_input("Hoặc tự gõ câu hỏi của bạn", placeholder="VD: Phòng Marketing tiêu những khoản gì mà lố tiền?", label_visibility="collapsed")
            sent = st.form_submit_button("Gửi câu hỏi", type="primary", use_container_width=True)

        final_q = quick_q or (q.strip() if sent and q.strip() else None)
        if final_q:
            append_chat_message(user_id, active_rid, "user", final_q)
            with chat_box:
                with st.spinner("Trợ lý đang xem sổ trả lời bạn..."):
                    ans = ask_cfo_copilot(final_q, df_out, df_b, API_KEY, model=GEMINI_MODEL, extra_context=extra_ai_ctx)
                    append_chat_message(user_id, active_rid, "assistant", ans)
            history = get_chat_messages(user_id, active_rid)

        with chat_box:
            if not history:
                st.chat_message("assistant").markdown("Chào bạn! Bạn cứ bấm 1 trong 3 nút câu hỏi ở ngay phía trên hoặc gõ câu hỏi bất kỳ nhé!")
            for role, msg in history:
                st.chat_message(role).markdown(msg)

# ---------------------------------------------------------------------------
# Full-bleed Footer
# ---------------------------------------------------------------------------
st.markdown(
    f'<div class="eg-footer-full"><div class="ft-grid">'
    f'<div><div class="ft-brand">ExpenseGuard</div>'
    f'<div class="ft-line">Trợ lý AI kiểm soát chi tiêu, bảo vệ tiền thuế và dự báo két tiền dễ dùng cho mọi doanh nghiệp SME.</div>'
    f'<div class="ft-line">Vận hành trực tuyến 24/7 trên Cloud · Động cơ {GEMINI_MODEL}</div></div>'
    f'<div><div class="ft-title">Tác giả phát triển</div>'
    f'<div class="ft-line"><b>{_html.escape(FOOTER_CONTACT["name"])}</b> – {_html.escape(FOOTER_CONTACT["role"])}</div>'
    f'<div class="ft-line">Điện thoại: <a href="tel:{FOOTER_CONTACT["phone"]}">{FOOTER_CONTACT["phone"]}</a></div>'
    f'<div class="ft-line">Email: <a href="mailto:{FOOTER_CONTACT["email"]}">{FOOTER_CONTACT["email"]}</a></div></div>'
    f'<div><div class="ft-title">Đơn vị công tác</div>'
    f'<div class="ft-line"><b>{_html.escape(FOOTER_CONTACT["org"])}</b></div>'
    f'<div class="ft-line">Chương trình R&amp;D năng lực Giảng viên CNTT</div>'
    f'<div class="ft-line">Lĩnh vực: Tài chính – Kế toán</div></div>'
    f'</div><div class="ft-bottom"><span>© 2026 ExpenseGuard · {_html.escape(FOOTER_CONTACT["org"])}</span>'
    f'<span>Thiết kế tối ưu trải nghiệm dễ hiểu cho người mới</span></div></div>',
    unsafe_allow_html=True,
)

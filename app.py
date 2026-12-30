import base64
import html as _html
import io
import json
import os
import time

import altair as alt
import pandas as pd
from PIL import Image
import streamlit as st
import streamlit.components.v1 as components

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
    clear_user_rules,
    delete_report,
    generate_otp,
    get_chat_messages,
    get_report,
    get_user_by_email,
    get_user_rules,
    init_db,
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
from exporter import export_formatted_excel, export_utf8_csv
from parsers import extract_receipt_with_gemini, parse_excel_or_csv, parse_pdf_transactions

ROLE_PRESETS = [
    "Giảng viên CNTT",
    "Kế toán viên",
    "Kế toán trưởng",
    "Giám đốc / CFO",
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


def build_excel_template_bytes() -> bytes:
    """Tạo file Excel mẫu chuẩn 2 sheet dễ hiểu để người dùng mới tải về điền số liệu."""
    buf = io.BytesIO()
    sample_tx = pd.DataFrame([
        {"Ngay": "2026-12-01", "Ma_GD": "GD001", "So_Tien": 22000000, "Noi_Dung_CK": "Thanh toán tiền thuê văn phòng tháng 12", "Nguoi_Chi": "Kế toán", "Phong_Ban": "Vận hành", "Co_Hoa_Don": "Có"},
        {"Ngay": "2026-12-03", "Ma_GD": "GD002", "So_Tien": 4500000, "Noi_Dung_CK": "Chạy quảng cáo Facebook Ads chiến dịch T12", "Nguoi_Chi": "LanMKT", "Phong_Ban": "Marketing", "Co_Hoa_Don": "Có"},
        {"Ngay": "2026-12-05", "Ma_GD": "GD003", "So_Tien": 1350000, "Noi_Dung_CK": "Ck a Hung grab + an trua doi tac", "Nguoi_Chi": "HùngKD", "Phong_Ban": "Kinh doanh", "Co_Hoa_Don": "Không"},
    ])
    sample_b = pd.DataFrame([
        {"Ma_Nhom": code, "Ten_Nhom": info["name"], "Phong_Ban": "Toàn công ty", "Han_Muc_VND": 20000000}
        for code, info in CATEGORIES.items()
    ])
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        sample_tx.to_excel(writer, sheet_name="Giao_Dich_Chi", index=False)
        sample_b.to_excel(writer, sheet_name="Ngan_Sach", index=False)
    return buf.getvalue()


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_DATA = os.path.join(BASE_DIR, "data", "chi_phi_mau.xlsx")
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
    page_title="ExpenseGuard – Phân tích Chi phí & Kiểm soát Ngân sách",
    layout="wide",
    initial_sidebar_state="expanded",
)

init_db()

# ---------------------------------------------------------------------------
# CSS toàn cục – Chuẩn B2B Fintech / Executive SaaS (Tương phản chuẩn & Chống vỡ nút)
# ---------------------------------------------------------------------------
st.markdown(
    """
<style>
.stApp { background-color: #F4F6FA !important; }
.stApp, .stMarkdown p, .stMarkdown li, label[data-testid="stWidgetLabel"] p { font-size: 15.5px; color: #1E293B; }
.block-container, [data-testid="stMainBlockContainer"], .stMainBlockContainer {
    max-width: 100% !important; width: 100% !important; padding: 2.6rem 2rem 0 2rem !important;
}
.stAppDeployButton, #MainMenu, footer { display: none !important; }
[data-testid="InputInstructions"] { display: none !important; }
[data-testid="stSidebar"] { background-color: #FFFFFF !important; border-right: 1px solid #E2E8F0; }

/* Nút Primary & Tab đang chọn: bắt buộc chữ TRẮNG tuyệt đối trên nền Xanh */
button[kind="primary"], [data-testid="stBaseButton-primary"],
[data-testid="stFormSubmitButton"] button[kind="primary"] {
    background-color: #2563EB !important; border-color: #2563EB !important; color: #FFFFFF !important;
}
button[kind="primary"] *, [data-testid="stBaseButton-primary"] *,
[data-testid="stFormSubmitButton"] button[kind="primary"] * {
    color: #FFFFFF !important; font-weight: 600 !important;
}
button[kind="primary"]:hover, [data-testid="stBaseButton-primary"]:hover {
    background-color: #1D4ED8 !important; border-color: #1D4ED8 !important;
}
button[kind="secondary"], [data-testid="stBaseButton-secondary"] {
    background-color: #FFFFFF !important; border: 1px solid #CBD5E1 !important; color: #1E293B !important;
}
button[kind="secondary"] *, [data-testid="stBaseButton-secondary"] * { color: #1E293B !important; font-weight: 600 !important; }
button[kind="secondary"]:hover, [data-testid="stBaseButton-secondary"]:hover {
    border-color: #2563EB !important; background-color: #EFF6FF !important;
}

[data-baseweb="tab-highlight"] { background-color: #2563EB !important; height: 3px !important; }
div[data-baseweb="slider"] div[role="slider"] { background-color: #2563EB !important; border-color: #2563EB !important; }

/* Header & Cụm nút công cụ chống gãy chữ dọc */
.eg-title { font-size: 1.82rem; font-weight: 800; color: #0F172A; letter-spacing: -0.4px; margin: 0; line-height: 1.2; }
.eg-subtitle { font-size: 0.91rem; color: #64748B; margin-top: 3px; }

.st-key-hdr_report button, .st-key-hdr_tour button, .st-key-hdr_gear button, .st-key-hdr_profile button {
    height: 42px; border-radius: 999px !important; padding: 0 12px !important;
    white-space: nowrap !important; min-width: 0 !important;
    box-shadow: 0 2px 6px rgba(15, 23, 42, 0.06); transition: all .15s ease;
}
.st-key-hdr_report button { background: #1B365D !important; border: 1px solid #1B365D !important; }
.st-key-hdr_report button * { color: #FFFFFF !important; font-weight: 600 !important; font-size: 0.9rem !important; white-space: nowrap !important; }
.st-key-hdr_report button:hover { background: #132847 !important; }

.st-key-hdr_tour button, .st-key-hdr_gear button {
    background: #FFFFFF !important; border: 1.5px solid #CBD5E1 !important;
}
.st-key-hdr_tour button *, .st-key-hdr_gear button * { color: #1B365D !important; font-weight: 600 !important; font-size: 0.9rem !important; white-space: nowrap !important; }
.st-key-hdr_tour button:hover, .st-key-hdr_gear button:hover { border-color: #2563EB !important; background: #EFF6FF !important; }

.st-key-hdr_profile button { background: #2563EB !important; border: 1px solid #2563EB !important; }
.st-key-hdr_profile button * { color: #FFFFFF !important; font-weight: 700 !important; font-size: 0.9rem !important; white-space: nowrap !important; }
.st-key-hdr_profile button:hover { background: #1D4ED8 !important; }

.eg-avatar-img { width: 64px; height: 64px; border-radius: 50%; object-fit: cover; border: 2.5px solid #2563EB; }
.eg-avatar-init {
    width: 64px; height: 64px; border-radius: 50%; background: #1B365D; color: #FFFFFF;
    display: flex; align-items: center; justify-content: center; font-size: 1.6rem; font-weight: 800;
}

/* Auth Screen */
.auth-brand { font-size: 1.95rem; font-weight: 800; color: #0F172A; text-align: center; letter-spacing: -0.5px; }
.auth-sub { font-size: 0.98rem; color: #475569; text-align: center; margin: 4px 0 14px 0; line-height: 1.45; }
.auth-vp-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px; margin-bottom: 16px; }
@media (max-width: 760px) { .auth-vp-grid { grid-template-columns: 1fr; } }
.auth-vp {
    background: #FFFFFF; border: 1px solid #DBEAFE; border-top: 3px solid #2563EB;
    border-radius: 10px; padding: 10px 12px; font-size: 0.84rem; color: #334155; line-height: 1.4;
}
.auth-vp b { display: block; color: #1B365D; font-size: 0.86rem; margin-bottom: 2px; }

/* Thanh dẫn đường 4 bước cho người mới (Onboarding Workflow Strip) */
.wf-strip {
    display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 12px;
    margin: 4px 0 14px 0;
}
@media (max-width: 1050px) { .wf-strip { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
.wf-step {
    background: #FFFFFF; border: 1px solid #E2E8F0; border-left: 4px solid #2563EB;
    border-radius: 10px; padding: 10px 13px; box-shadow: 0 1px 3px rgba(15,23,42,0.03);
}
.wf-step.done { border-left-color: #10B981; }
.wf-step.action { border-left-color: #D97706; background: #FFFDF7; }
.wf-num { font-size: 0.76rem; font-weight: 800; text-transform: uppercase; color: #2563EB; letter-spacing: 0.4px; }
.wf-step.done .wf-num { color: #059669; }
.wf-step.action .wf-num { color: #B45309; }
.wf-title { font-size: 0.93rem; font-weight: 700; color: #0F172A; margin: 2px 0; }
.wf-desc { font-size: 0.81rem; color: #64748B; line-height: 1.35; }

/* Hộp giải thích bình dân 1 dòng cho người không chuyên kế toán */
.plain-note {
    background: #F8FAFC; border: 1px solid #CBD5E1; border-left: 4px solid #2563EB;
    border-radius: 9px; padding: 10px 14px; margin-bottom: 14px;
    font-size: 0.9rem; color: #334155; line-height: 1.48;
}
.plain-note b { color: #0F172A; }

/* KPI Grid – 5 thẻ bằng nhau */
.kpi-grid { display: grid; grid-template-columns: repeat(5, minmax(0, 1fr)); gap: 14px; margin: 12px 0 14px 0; }
@media (max-width: 1180px) { .kpi-grid { grid-template-columns: repeat(3, minmax(0, 1fr)); } }
@media (max-width: 720px) { .kpi-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
.kpi-card {
    position: relative; overflow: hidden; height: 152px; background: #FFFFFF;
    border: 1px solid #E2E8F0; border-top: 4px solid var(--accent); border-radius: 12px;
    padding: 14px 16px; box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04); cursor: help;
    transition: transform .15s ease, box-shadow .15s ease;
}
.kpi-card:hover { transform: translateY(-2px); box-shadow: 0 8px 20px rgba(15, 23, 42, 0.08); }
.kpi-label { font-size: 0.82rem; font-weight: 700; color: #475569; text-transform: uppercase; letter-spacing: 0.4px; }
.kpi-value { font-size: 1.62rem; font-weight: 800; color: #0F172A; margin-top: 8px; line-height: 1.15; white-space: nowrap; }
.kpi-sub {
    display: inline-block; margin-top: 10px; padding: 3px 10px; border-radius: 6px;
    font-size: 0.81rem; font-weight: 600; background: var(--soft); color: var(--accent);
}
.kpi-hint { position: absolute; bottom: 8px; right: 13px; font-size: 0.75rem; color: #94A3B8; }
.kpi-tip {
    position: absolute; inset: 0; background: var(--accent); color: #FFFFFF !important;
    padding: 14px 16px; font-size: 0.88rem; line-height: 1.44; opacity: 0;
    transition: opacity .2s ease; display: flex; flex-direction: column; justify-content: center;
}
.kpi-tip, .kpi-tip * { color: #FFFFFF !important; }
.kpi-tip b { font-size: 0.94rem; margin-bottom: 4px; }
.kpi-card:hover .kpi-tip { opacity: 1; }

/* Status Banner */
.eg-banner {
    display: flex; justify-content: space-between; align-items: center;
    padding: 11px 18px; border-radius: 10px; margin-bottom: 14px;
    font-size: 0.93rem; border: 1px solid; flex-wrap: wrap; gap: 10px;
}
.eg-banner.warn { background: #FFFBEB; border-color: #FCD34D; color: #78350F; }
.eg-banner.ok { background: #ECFDF5; border-color: #6EE7B7; color: #065F46; }
.eg-dot { display: inline-block; width: 9px; height: 9px; border-radius: 50%; margin-right: 10px; }
.eg-banner.warn .eg-dot { background: #D97706; }
.eg-banner.ok .eg-dot { background: #10B981; }

/* Tabs (Đảm bảo chữ trắng rõ trên Tab đang chọn) */
.stTabs [data-baseweb="tab-list"] {
    gap: 4px; background: #FFFFFF; padding: 6px 8px 0 8px;
    border-radius: 12px 12px 0 0; border: 1px solid #E2E8F0; border-bottom: none; flex-wrap: wrap;
}
.stTabs [data-baseweb="tab"] { padding: 9px 15px; border-radius: 8px 8px 0 0; background: transparent; }
.stTabs [data-baseweb="tab"] * { font-size: 0.94rem !important; font-weight: 600 !important; color: #334155 !important; }
.stTabs [aria-selected="true"] { background: #1B365D !important; }
.stTabs [aria-selected="true"], .stTabs [aria-selected="true"] * { color: #FFFFFF !important; }
.stTabs [data-baseweb="tab-panel"] {
    background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 0 0 12px 12px;
    padding: 20px 24px 52px 24px; box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
}
.sec-h { font-size: 1.14rem; font-weight: 700; color: #0F172A; margin: 6px 0 2px 0; }
.sec-sub { font-size: 0.89rem; color: #64748B; margin-bottom: 12px; line-height: 1.45; }

/* Tables */
.eg-table-wrap { overflow: auto; border: 1px solid #E2E8F0; border-radius: 10px; margin-bottom: 14px; }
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
.eg-table td.txt { max-width: 350px; text-align: left; }
.pill { display: inline-block; padding: 3px 9px; border-radius: 6px; font-size: 0.81rem; font-weight: 600; white-space: nowrap; }
.pill-red { background: #FEE2E2; color: #B91C1C; }
.pill-yellow { background: #FEF3C7; color: #92400E; }
.pill-green { background: #DCFCE7; color: #166534; }
.pill-grey { background: #F1F5F9; color: #475569; }
.pill-blue { background: #DBEAFE; color: #1E40AF; }
.muted { color: #94A3B8; }

/* Review item */
.rv-title { font-weight: 700; color: #0F172A; font-size: 0.98rem; line-height: 1.5; }
.rv-amt { font-weight: 800; color: #1B365D; }
.rv-desc { color: #334155; margin: 4px 0; font-weight: 500; }
.rv-reason { color: #64748B; font-size: 0.86rem; }

/* Executive Hero – Lá chắn Thuế TNDN */
.tax-hero {
    background: linear-gradient(135deg, #0F172A 0%, #1B365D 55%, #1E40AF 100%);
    border-radius: 16px; padding: 22px 26px; color: #FFFFFF; margin-bottom: 18px;
    box-shadow: 0 12px 30px rgba(15, 23, 42, 0.14);
    display: grid; grid-template-columns: 225px 1fr; gap: 24px; align-items: center;
}
@media (max-width: 1050px) { .tax-hero { grid-template-columns: 1fr; } }
.tax-gauge-box {
    display: flex; flex-direction: column; align-items: center; justify-content: center;
    background: rgba(255,255,255,0.07); border: 1px solid rgba(255,255,255,0.16);
    border-radius: 14px; padding: 14px 12px; text-align: center;
}
.tax-gauge-tag {
    margin-top: 8px; padding: 3px 12px; border-radius: 999px; font-size: 0.8rem; font-weight: 700;
}
.tax-hero-right h3 { margin: 0 0 5px 0; font-size: 1.28rem; font-weight: 800; color: #FFFFFF !important; }
.tax-hero-desc { color: #DBEAFE !important; font-size: 0.9rem; margin-bottom: 14px; line-height: 1.5; }
.tax-stat-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 12px; }
@media (max-width: 1050px) { .tax-stat-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
.tax-stat-tile {
    background: rgba(255, 255, 255, 0.09); border: 1px solid rgba(255, 255, 255, 0.18);
    border-radius: 12px; padding: 12px 14px;
}
.tax-stat-lbl { font-size: 0.76rem; text-transform: uppercase; letter-spacing: 0.45px; color: #93C5FD !important; font-weight: 700; }
.tax-stat-val { font-size: 1.32rem; font-weight: 800; color: #FFFFFF !important; margin: 5px 0 3px 0; white-space: nowrap; }
.tax-stat-sub { font-size: 0.8rem; color: #E2E8F0 !important; }

/* Anti-Structuring Alert Cards */
.struct-card {
    background: #FFFFFF; border: 1px solid #E2E8F0; border-left: 5px solid #DC2626;
    border-radius: 12px; padding: 15px 18px; margin-bottom: 14px;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.04);
}
.struct-card.med { border-left-color: #D97706; }
.struct-top { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; margin-bottom: 8px; }
.struct-who { font-size: 1.02rem; font-weight: 800; color: #0F172A; }
.struct-metrics {
    display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px;
    background: #F8FAFC; border: 1px solid #EEF2F7; border-radius: 10px; padding: 10px 13px; margin: 10px 0;
}
@media (max-width: 960px) { .struct-metrics { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
.sm-lbl { font-size: 0.76rem; color: #64748B; text-transform: uppercase; font-weight: 700; }
.sm-val { font-size: 1.02rem; font-weight: 800; color: #0F172A; margin-top: 2px; }

/* CFO What-If Simulator Cards */
.sim-hero {
    background: linear-gradient(135deg, #0F172A 0%, #1E3A8A 100%);
    border-radius: 14px; padding: 18px 22px; color: #FFFFFF; margin-bottom: 16px;
    display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px;
}
.sim-hero h3 { margin: 0; font-size: 1.2rem; font-weight: 800; color: #FFFFFF !important; }
.sim-hero p { margin: 4px 0 0 0; font-size: 0.89rem; color: #DBEAFE !important; line-height: 1.45; }
.sim-kpi-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 14px; margin: 14px 0 18px 0; }
@media (max-width: 1050px) { .sim-kpi-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
.sim-kpi {
    background: #FFFFFF; border: 1px solid #E2E8F0; border-top: 4px solid var(--c);
    border-radius: 12px; padding: 14px 16px; box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
}
.sim-kpi-lbl { font-size: 0.79rem; font-weight: 700; text-transform: uppercase; color: #64748B; letter-spacing: 0.35px; }
.sim-kpi-val { font-size: 1.48rem; font-weight: 800; color: #0F172A; margin: 6px 0 5px 0; }
.sim-kpi-delta { display: inline-block; padding: 3px 9px; border-radius: 6px; font-size: 0.81rem; font-weight: 600; }

/* Floating Chatbot (Không che nút trang chính nhờ khoảng đệm đáy rộng) */
.st-key-fab_chat { position: fixed; right: 22px; bottom: 18px; z-index: 1000; width: auto !important; }
.st-key-fab_chat button {
    height: 48px; padding: 0 20px !important; border-radius: 999px !important;
    background: linear-gradient(135deg, #1B365D 0%, #2563EB 100%) !important;
    border: 1.5px solid #93C5FD !important;
    box-shadow: 0 10px 24px rgba(15, 23, 42, 0.32);
    white-space: nowrap !important;
}
.st-key-fab_chat button * { color: #FFFFFF !important; font-size: 0.94rem !important; font-weight: 700 !important; }
[data-testid="stPopoverBody"] { min-width: 360px; max-width: min(450px, 92vw); }

/* Full-bleed Footer (Chừa khoảng cách an toàn phía trên cho nút nổi Chatbot) */
.eg-footer-full {
    margin: 76px -2rem 0 -2rem;
    background: #0F172A;
    color: #CBD5E1;
    padding: 26px 3rem 72px 3rem;
    border-top: 3px solid #2563EB;
}
.ft-grid { display: grid; grid-template-columns: 1.5fr 1.1fr 1fr; gap: 28px; }
@media (max-width: 820px) { .ft-grid { grid-template-columns: 1fr; gap: 16px; } }
.ft-brand { font-size: 1.2rem; font-weight: 800; color: #FFFFFF; margin-bottom: 6px; }
.ft-title { font-size: 0.82rem; font-weight: 700; color: #94A3B8; text-transform: uppercase; letter-spacing: 0.8px; margin-bottom: 8px; }
.ft-line { margin: 4px 0; font-size: 0.91rem; color: #CBD5E1; }
.ft-line a { color: #93C5FD; text-decoration: none; }
.ft-bottom {
    border-top: 1px solid #1E293B; margin-top: 18px; padding-top: 10px;
    display: flex; justify-content: space-between; flex-wrap: wrap; gap: 8px; font-size: 0.83rem; color: #64748B;
}
</style>
""",
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Helpers: Bình dân hóa nhãn hiển thị, Bảng HTML & Spotlight Tour
# ---------------------------------------------------------------------------
LABELS = {
    "Ngay": "Ngày",
    "Ma_GD": "Mã GD",
    "So_Tien": "Số tiền (đ)",
    "Noi_Dung_CK": "Nội dung chuyển khoản",
    "Nguoi_Chi": "Người chi",
    "Ma_Nhom": "Nhóm hạch toán",
    "Ten_Nhom": "Tên nhóm chi phí",
    "Confidence": "Độ tự tin AI",
    "Layer_Xu_Ly": "Phương thức xử lý",
    "Hop_Le_Thue": "Trạng thái Thuế",
    "Anomaly": "Cảnh báo vọt",
    "Ly_Do_Anomaly": "Giải thích mức bất thường",
    "Phong_Ban": "Phòng ban",
    "Han_Muc_VND": "Ngân sách (đ)",
    "Thuc_Chi": "Thực chi (đ)",
    "Chenh_Lech": "Chênh lệch (đ)",
    "Ty_Le_%": "Đã dùng",
    "Canh_Bao": "Đèn cảnh báo",
    "Ly_Do": "Giải thích của AI",
    "Co_Hoa_Don": "Hóa đơn",
    # Tax Shield & XML & Structuring columns
    "Loai_Rui_Ro": "Nguyên nhân rủi ro",
    "Can_Cu_Phap_Ly": "Quy định áp dụng",
    "Thue_TNDN_Nguy_Co": "Tiền thuế mất thêm (20%)",
    "Kha_Nang_Khac_Phuc": "Cách xử lý",
    "So_Hoa_Don": "Số hóa đơn XML",
    "Ngay_Lap": "Ngày HĐ",
    "Nha_Cung_Cap": "Nhà cung cấp",
    "MST_NCC": "Mã số thuế",
    "Tien_Truoc_Thue": "Trước thuế (đ)",
    "Tien_Thue_GTGT": "Thuế GTGT (đ)",
    "Tong_Thanh_Toan": "Tổng thanh toán (đ)",
    "Ma_GD_Khop": "Khớp Mã GD",
    "Do_Chinh_Xac_Khop": "Độ khớp",
    "Ket_Qua_Doi_Chieu": "Kết quả đối chiếu",
    "So_Lan_Khong_HD": "Số lần thiếu HĐ",
    "Tong_Tien": "Tổng tiền (đ)",
    "Cac_Ma_GD": "Các mã GD",
    # What-If Breakdown columns
    "Loai_Chi_Phi": "Tính chất",
    "Chi_Hien_Tai": "Chi hiện tại (đ)",
    "Dieu_Chinh_%": "Mức điều chỉnh",
    "Chi_Kich_Ban_Moi": "Chi sau điều chỉnh (đ)",
    "Tiet_Kiem_Thang": "Tiết kiệm / tháng (đ)",
}
MONEY_COLS = {
    "So_Tien",
    "Han_Muc_VND",
    "Thuc_Chi",
    "Chenh_Lech",
    "Thue_TNDN_Nguy_Co",
    "Tien_Truoc_Thue",
    "Tien_Thue_GTGT",
    "Tong_Thanh_Toan",
    "Tong_Tien",
    "Chi_Hien_Tai",
    "Chi_Kich_Ban_Moi",
    "Tiet_Kiem_Thang",
}
TEXT_COLS = {
    "Noi_Dung_CK",
    "Ly_Do",
    "Ly_Do_Anomaly",
    "Kha_Nang_Khac_Phuc",
    "Can_Cu_Phap_Ly",
    "Ket_Qua_Doi_Chieu",
    "Nha_Cung_Cap",
}

FRIENDLY_EXCLUDED = {
    "EXCLUDED_INTERNAL": "Đã lọc: Chuyển nội bộ",
    "EXCLUDED_ADVANCE": "Đã lọc: Tạm ứng NV",
    "EXCLUDED_DUPLICATE": "Đã lọc: Trùng sao kê",
}


def _friendly_layer(val: str) -> str:
    s = str(val or "")
    if "Learned Rule" in s:
        return "Tự động (Quy tắc đã dạy)"
    if "Layer 1" in s:
        return "Tự động (Quy tắc chuẩn)"
    if "Fallback" in s:
        return "Chờ kế toán phân nhóm"
    if "Layer 2" in s:
        return "AI phân tích (Gemini)"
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
        return '<span class="pill pill-red">Chi vọt cao</span>' if bool(v) else '<span class="muted">Bình thường</span>'
    if col == "Canh_Bao":
        s = str(v)
        cls = "pill-red" if s.startswith("Đỏ") else "pill-yellow" if s.startswith("Vàng") else "pill-green" if s.startswith("Xanh") else "pill-grey"
        return f'<span class="pill {cls}">{_html.escape(s)}</span>'
    if col == "Hop_Le_Thue":
        s = str(v)
        cls = "pill-green" if s.startswith("Hợp lệ") else ("pill-red" if s.startswith("Không (") else "pill-grey")
        return f'<span class="pill {cls}">{_html.escape(s)}</span>'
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
        label = f"{s} · {cat_name}" if cat_name else s
        return f'<span class="pill pill-blue">{_html.escape(label)}</span>'
    if col == "Ma_GD_Khop":
        s = str(v)
        if s == "–":
            return '<span class="muted">–</span>'
        return f'<span class="pill pill-blue">{_html.escape(s)}</span>'
    if isinstance(v, pd.Timestamp):
        return v.strftime("%Y-%m-%d")
    return _html.escape(str(v))


def render_table(df: pd.DataFrame, max_height: int = 460):
    if df is None or df.empty:
        st.info("Không có dữ liệu trong mục này.")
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
    r = 50
    circ = 2 * 3.14159 * r
    dash = circ * (score / 100.0)
    return (
        f'<div class="tax-gauge-box">'
        f'<svg width="126" height="126" viewBox="0 0 126 126">'
        f'<circle cx="63" cy="63" r="{r}" fill="none" stroke="rgba(255,255,255,0.15)" stroke-width="11"/>'
        f'<circle cx="63" cy="63" r="{r}" fill="none" stroke="{color}" stroke-width="11" '
        f'stroke-linecap="round" stroke-dasharray="{dash:.1f} {circ:.1f}" transform="rotate(-90 63 63)"/>'
        f'<text x="63" y="60" text-anchor="middle" fill="#FFFFFF" font-size="26" font-weight="800">{score}</text>'
        f'<text x="63" y="80" text-anchor="middle" fill="#93C5FD" font-size="11" font-weight="600">/ 100 ĐIỂM</text>'
        f"</svg>"
        f'<div class="tax-gauge-tag" style="background:{tag_bg};color:{color};border:1px solid {color}66">{_html.escape(label)}</div>'
        f"</div>"
    )


def inject_spotlight_tour(trigger_id: int):
    js = f"""
    <script>
    (function() {{
        const doc = window.parent.document;
        const old = doc.getElementById('eg-tour-root');
        if (old) old.remove();

        const steps = [
            {{
                sel: '.wf-strip',
                title: 'Lộ trình 4 Bước Sử dụng (1/5)',
                desc: 'Thanh dẫn đường này luôn cho bạn biết mình đang ở bước nào: Nạp dữ liệu → Kiểm duyệt → Rà rủi ro Thuế → Giả lập dòng tiền & Xuất sổ.'
            }},
            {{
                sel: '.kpi-grid',
                title: '5 Thẻ Chỉ số Sức khỏe Tài chính (2/5)',
                desc: 'Tóm tắt Tổng thực chi, Ngân sách, Số khoản chờ duyệt, Tiền thuế TNDN 20% có nguy cơ mất và Cảnh báo kiểm soát. Rê chuột vào từng thẻ để đọc giải thích.'
            }},
            {{
                sel: '.stTabs [data-baseweb="tab-list"]',
                title: '5 Phân hệ Nghiệp vụ Chính (3/5)',
                desc: 'Đi lần lượt từ Tab 1 (Biểu đồ ngân sách) → Tab 2 (Duyệt & Tách giao dịch gộp) → Tab 3 (Lá chắn Thuế & Đòi hóa đơn Zalo) → Tab 4 (Giả lập dòng tiền 6 tháng) → Tab 5 (Xuất Excel 4 Sheet).'
            }},
            {{
                sel: '.st-key-hdr_report',
                title: 'Tóm tắt AI, Cẩm nang & Cài đặt (4/5)',
                desc: 'Bấm "Tóm tắt AI" để nhận 4 gạch đầu dòng báo cáo Giám đốc; "Cẩm nang" để tra cứu từ điển thuật ngữ dễ hiểu; "Cài đặt" để chỉnh ngưỡng kiểm duyệt.'
            }},
            {{
                sel: '.st-key-fab_chat',
                title: 'Trợ lý Chatbot Hỏi AI CFO (5/5)',
                desc: 'Hỏi đáp tiếng Việt tự nhiên ngay góc dưới phải (VD: "Ai đang nợ hóa đơn nhiều nhất?"). Toàn bộ cuộc trò chuyện được lưu riêng cho từng báo cáo.'
            }}
        ];

        const oldStyle = doc.getElementById('eg-tour-style');
        if (oldStyle) oldStyle.remove();
        const style = doc.createElement('style');
        style.id = 'eg-tour-style';
        style.textContent = `
            #eg-tour-root {{ position: fixed; inset: 0; z-index: 9999990; pointer-events: auto; font-family: system-ui, -apple-system, sans-serif; }}
            .eg-tour-ring {{
                position: fixed; border: 3px solid #3B82F6; border-radius: 12px;
                box-shadow: 0 0 0 9999px rgba(15, 23, 42, 0.56), 0 0 24px rgba(59, 130, 246, 0.7);
                pointer-events: none; transition: all .22s ease; z-index: 9999991;
            }}
            .eg-tour-pop {{
                position: fixed; width: 370px; max-width: 90vw; background: #FFFFFF; color: #0F172A;
                border-radius: 14px; padding: 18px 20px; box-shadow: 0 22px 50px rgba(15, 23, 42, 0.32);
                border: 1px solid #CBD5E1; z-index: 9999992; transition: all .22s ease;
            }}
            .eg-tour-pop h4 {{ margin: 0 0 8px 0; font-size: 16px; font-weight: 700; color: #1B365D; }}
            .eg-tour-pop p {{ margin: 0 0 16px 0; font-size: 14px; line-height: 1.55; color: #334155; }}
            .eg-tour-actions {{ display: flex; justify-content: space-between; align-items: center; gap: 8px; }}
            .eg-tour-btn {{
                padding: 7px 14px; border-radius: 8px; font-size: 13.5px; font-weight: 600; cursor: pointer;
                border: 1px solid #CBD5E1; background: #FFFFFF; color: #334155;
            }}
            .eg-tour-btn.primary {{ background: #1B365D; color: #FFFFFF; border-color: #1B365D; }}
            .eg-tour-btn.skip {{ border: none; color: #64748B; padding-left: 0; }}
        `;
        doc.head.appendChild(style);

        const root = doc.createElement('div');
        root.id = 'eg-tour-root';
        root.innerHTML = '<div class="eg-tour-ring" id="eg-ring"></div><div class="eg-tour-pop" id="eg-pop"></div>';
        doc.body.appendChild(root);

        let idx = 0;
        const ring = doc.getElementById('eg-ring');
        const pop = doc.getElementById('eg-pop');

        function closeTour() {{
            root.remove();
            const stEl = doc.getElementById('eg-tour-style');
            if (stEl) stEl.remove();
        }}

        function renderStep() {{
            const s = steps[idx];
            const el = doc.querySelector(s.sel);
            const vw = window.parent.innerWidth;
            const vh = window.parent.innerHeight;
            if (el) {{
                el.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
                setTimeout(() => {{
                    const r = el.getBoundingClientRect();
                    if (r.width < 10 || r.right < 10) {{
                        ring.style.width = '0px'; ring.style.height = '0px';
                        pop.style.top = '28%'; pop.style.left = Math.max(16, (vw - 370) / 2) + 'px';
                        return;
                    }}
                    const pad = 6;
                    ring.style.left = Math.max(4, r.left - pad) + 'px';
                    ring.style.top = Math.max(4, r.top - pad) + 'px';
                    ring.style.width = Math.min(vw - 8, r.width + pad * 2) + 'px';
                    ring.style.height = Math.min(vh - 8, r.height + pad * 2) + 'px';

                    const pw = Math.min(370, vw - 32), ph = 195;
                    let top = r.bottom + 14;
                    let left = Math.max(16, r.left);
                    if (top + ph > vh - 16) top = r.top - ph - 14;
                    if (top < 16) top = Math.max(16, Math.min(vh - ph - 16, 90));
                    if (left + pw > vw - 16) left = Math.max(16, vw - pw - 16);
                    pop.style.top = top + 'px';
                    pop.style.left = left + 'px';
                }}, 220);
            }} else {{
                ring.style.width = '0px'; ring.style.height = '0px';
                pop.style.top = '28%'; pop.style.left = Math.max(16, (vw - 370) / 2) + 'px';
            }}

            pop.innerHTML = `
                <h4>${{s.title}}</h4>
                <p>${{s.desc}}</p>
                <div class="eg-tour-actions">
                    <button class="eg-tour-btn skip" id="eg-skip">Đóng</button>
                    <div style="display:flex;gap:8px;">
                        ${{idx > 0 ? '<button class="eg-tour-btn" id="eg-prev">Trước</button>' : ''}}
                        <button class="eg-tour-btn primary" id="eg-next">${{idx < steps.length - 1 ? 'Tiếp theo' : 'Hoàn tất'}}</button>
                    </div>
                </div>
            `;
            doc.getElementById('eg-skip').onclick = closeTour;
            const prevBtn = doc.getElementById('eg-prev');
            if (prevBtn) prevBtn.onclick = () => {{ idx--; renderStep(); }};
            doc.getElementById('eg-next').onclick = () => {{
                if (idx < steps.length - 1) {{ idx++; renderStep(); }} else {{ closeTour(); }}
            }};
        }}

        renderStep();
    }})();
    </script>
    <!-- tour_seq:{trigger_id} -->
    """
    components.html(js, height=0, width=0)


# ---------------------------------------------------------------------------
# Màn hình Đăng nhập / Đăng ký (Tương phản cao, giới thiệu rõ giá trị trong 5 giây)
# ---------------------------------------------------------------------------
def render_auth_screen():
    st.markdown("<style>[data-testid='stSidebar'], [data-testid='collapsedControl'] { display: none !important; }</style>", unsafe_allow_html=True)
    _, mid, _ = st.columns([0.85, 1.65, 0.85])
    with mid:
        st.markdown(
            '<div class="auth-brand">ExpenseGuard</div>'
            '<div class="auth-sub">Trợ lý AI Phân tích Sao kê Chi phí, Kiểm soát Ngân sách &amp; Bảo vệ Lá chắn Thuế cho Doanh nghiệp SME</div>'
            '<div class="auth-vp-grid">'
            '<div class="auth-vp"><b>1. Đọc dữ liệu tự động</b>Nạp Excel, CSV, PDF hoặc ảnh chụp hóa đơn; tự lọc bỏ chuyển nội bộ &amp; tạm ứng.</div>'
            '<div class="auth-vp"><b>2. Bảo vệ Ngân sách &amp; Thuế</b>Cảnh báo chi vượt trần, tính tiền thuế TNDN 20% mất oan &amp; soạn tin Zalo đòi hóa đơn.</div>'
            '<div class="auth-vp"><b>3. Chống gian lận &amp; Dự báo</b>Bắt hành vi xé nhỏ lệnh chi lách duyệt &amp; mô phỏng tiền mặt 6 tháng tới.</div>'
            "</div>",
            unsafe_allow_html=True,
        )

        # Đặt nút Dùng thử nhanh ngay vị trí nổi bật đầu tiên để không bao giờ bị khuất màn hình
        if st.button("Trải nghiệm ngay với Dữ liệu Mẫu Doanh nghiệp (1 chạm – Không cần tạo tài khoản)", type="primary", use_container_width=True):
            success, _, demo_user = authenticate_user("laitrunglamjr@gmail.com", "123456")
            if success and demo_user:
                st.session_state["user"] = demo_user
                st.session_state["prefer_flagship_100"] = True
                st.rerun()

        st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)
        t_login, t_reg = st.tabs(["Đăng nhập tài khoản", "Đăng ký tài khoản mới (Xác thực OTP)"])
        with t_login:
            with st.form("login_form"):
                em = st.text_input("Email công việc", placeholder="ten.ban@doanhnghiep.vn")
                pw = st.text_input("Mật khẩu", type="password", placeholder="Nhập mật khẩu của bạn")
                ok = st.form_submit_button("Đăng nhập vào hệ thống", type="primary", use_container_width=True)
            if ok:
                success, msg, logged_u = authenticate_user(em, pw)
                if success and logged_u:
                    st.session_state["user"] = logged_u
                    st.rerun()
                else:
                    st.error(msg)

        with t_reg:
            pending = st.session_state.get("pending_reg")
            if not pending:
                rc1, rc2 = st.columns(2)
                with rc1:
                    r_name = st.text_input("Họ và tên", placeholder="Nguyễn Văn A", key="reg_name")
                    r_email = st.text_input("Email nhận mã OTP", placeholder="ten.ban@doanhnghiep.vn", key="reg_email")
                    r_pw = st.text_input("Mật khẩu (tối thiểu 6 ký tự)", type="password", key="reg_pw")
                with rc2:
                    r_org = select_with_custom("Đơn vị / Công ty", ORG_PRESETS, "Doanh nghiệp SME", "reg_org")
                    r_role = select_with_custom("Vai trò sử dụng", ROLE_PRESETS, "Giám đốc / CFO", "reg_role")
                    r_phone = st.text_input("Số điện thoại", placeholder="09xxxxxxxx", key="reg_phone")

                if st.button("Gửi mã OTP 6 số xác thực", type="primary", use_container_width=True):
                    em_clean = r_email.strip().lower()
                    if not r_name.strip():
                        st.error("Vui lòng nhập họ và tên.")
                    elif not em_clean or "@" not in em_clean:
                        st.error("Email không hợp lệ.")
                    elif len(r_pw) < 6:
                        st.error("Mật khẩu cần tối thiểu 6 ký tự.")
                    elif get_user_by_email(em_clean):
                        st.error("Email này đã tồn tại trong hệ thống. Vui lòng chuyển sang tab Đăng nhập.")
                    else:
                        otp = generate_otp()
                        ok_send, mode = send_otp_email(em_clean, otp)
                        if not ok_send:
                            st.error(mode)
                        else:
                            st.session_state["pending_reg"] = {
                                "name": r_name.strip(),
                                "email": em_clean,
                                "pw": r_pw,
                                "org": r_org.strip(),
                                "role": r_role.strip(),
                                "phone": r_phone.strip(),
                                "otp": otp,
                                "mode": mode,
                                "exp": time.time() + 300,
                            }
                            st.rerun()
            else:
                if pending["mode"] == "SENT_EMAIL":
                    st.info(f"Mã OTP 6 số đã được gửi tới email **{pending['email']}** (hiệu lực 5 phút).")
                else:
                    st.info(
                        f"Mã xác thực OTP 6 số dành cho **{pending['email']}** là: **{pending['otp']}**"
                    )
                otp_in = st.text_input("Nhập mã OTP 6 số", max_chars=6, placeholder="123456")
                c_v1, c_v2 = st.columns(2)
                with c_v1:
                    if st.button("Xác nhận kích hoạt tài khoản", type="primary", use_container_width=True):
                        if time.time() > pending["exp"]:
                            st.error("Mã OTP đã hết hạn. Vui lòng gửi lại.")
                        elif otp_in.strip() != pending["otp"]:
                            st.error("Mã OTP không chính xác.")
                        else:
                            ok_reg, msg_reg, _ = register_user(
                                pending["email"], pending["pw"], pending["name"],
                                pending["role"], pending["org"], pending["phone"],
                            )
                            if ok_reg:
                                st.session_state.pop("pending_reg", None)
                                st.session_state["reg_success_msg"] = (
                                    f"Kích hoạt thành công tài khoản {pending['email']}! "
                                    "Mời bạn chuyển sang tab Đăng nhập để bắt đầu."
                                )
                                st.rerun()
                            else:
                                st.error(msg_reg)
                with c_v2:
                    if st.button("Quay lại sửa thông tin", use_container_width=True):
                        st.session_state.pop("pending_reg", None)
                        st.rerun()

            if st.session_state.get("reg_success_msg"):
                st.success(st.session_state.pop("reg_success_msg"))


if "user" not in st.session_state or not st.session_state["user"]:
    render_auth_screen()
    st.stop()

user = st.session_state["user"]
user_id = int(user["id"])

# Đảm bảo người dùng mới luôn có sẵn bộ dữ liệu chuẩn 100 GD đầy đủ kịch bản
reports_list = list_user_reports(user_id)
if not reports_list and os.path.exists(DEFAULT_DATA):
    df_tx_init = pd.read_excel(DEFAULT_DATA, sheet_name="Giao_Dich_Chi")
    df_b_init = pd.read_excel(DEFAULT_DATA, sheet_name="Ngan_Sach")
    out_i, b_i = process_expenses(df_tx_init, df_b_init, gemini_api_key=API_KEY)
    tot_a = float(out_i[~out_i["Is_Excluded"]]["So_Tien"].sum())
    tot_b = float(b_i["Han_Muc_VND"].sum())
    new_rid = save_report(
        user_id=user_id,
        title="Dữ liệu mẫu T11 (100 GD)",
        file_name="chi_phi_mau.xlsx",
        total_actual=tot_a,
        total_budget=tot_b,
        status="Tạm tính",
        tx_records=df_tx_init.to_dict("records"),
        budget_records=df_b_init.to_dict("records"),
        overrides={},
    )
    st.session_state["active_report_id"] = new_rid
    reports_list = list_user_reports(user_id)

if st.session_state.pop("prefer_flagship_100", False) and reports_list:
    flagship = next((r for r in reports_list if "100" in str(r.get("title", "")) or r.get("file_name") == "chi_phi_mau.xlsx"), None)
    st.session_state["active_report_id"] = flagship["id"] if flagship else reports_list[0]["id"]

if "active_report_id" not in st.session_state or not any(r["id"] == st.session_state["active_report_id"] for r in reports_list):
    flagship = next((r for r in reports_list if "100" in str(r.get("title", "")) or r.get("file_name") == "chi_phi_mau.xlsx"), None)
    st.session_state["active_report_id"] = (flagship["id"] if flagship else reports_list[0]["id"]) if reports_list else None

st.session_state.setdefault("conf_thresh", 0.85)
st.session_state.setdefault("high_val", 10_000_000)

# ---------------------------------------------------------------------------
# Sidebar trái: Lịch sử kỳ báo cáo & Nút tạo phân tích mới
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### Kỳ báo cáo chi phí")
    st.caption("Chọn một kỳ bên dưới để xem hoặc tải lên file sao kê / hóa đơn mới.")
    if st.button("+ Phân tích file mới", type="primary", use_container_width=True):
        st.session_state["show_upload_panel"] = True

    st.markdown("---")
    if not reports_list:
        st.caption("Chưa có báo cáo nào được lưu.")
    else:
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
                if len(reports_list) > 1 and st.button("×", key=f"del_rep_{rep['id']}", help="Xóa kỳ báo cáo này"):
                    delete_report(rep["id"], user_id)
                    if st.session_state.get("active_report_id") == rep["id"]:
                        st.session_state["active_report_id"] = None
                    st.rerun()
            st.caption(f"{rep['status']} · {rep['updated_at'][:16]}")

# ---------------------------------------------------------------------------
# Header: Tiêu đề bên trái & Cụm 4 nút pill chống vỡ chữ bên phải
# ---------------------------------------------------------------------------
short_name = (user.get("full_name") or user.get("email") or "User").strip().split()[-1]
avatar_char = short_name[0].upper()
h_left, h_right = st.columns([1.85, 2.15], vertical_alignment="center")

with h_left:
    st.markdown('<div class="eg-title">ExpenseGuard</div>', unsafe_allow_html=True)
    subtitle_slot = st.empty()

with h_right:
    b_rep, b_guide, b_gear, b_prof = st.columns([1.15, 1.0, 1.0, 1.05], vertical_alignment="center")
    with b_rep:
        report_slot = st.empty()

    with b_guide:
        with st.container(key="hdr_tour"):
            with st.popover("Cẩm nang", use_container_width=True):
                st.markdown("#### Cẩm nang sử dụng trong 30 giây")
                st.markdown(
                    "1. **Nạp dữ liệu:** Bấm `+ Phân tích file mới` ở thanh trái (nhận Excel, CSV, PDF, Ảnh hóa đơn).\n"
                    "2. **Kiểm duyệt (Tab 2):** Xác nhận các khoản tiền lớn hoặc ghi tắt mơ hồ để **Chốt sổ**.\n"
                    "3. **Bảo vệ Thuế (Tab 3):** Xem số tiền thuế 20% có thể mất oan, khớp file `.xml` và copy tin Zalo đòi hóa đơn.\n"
                    "4. **Giả lập & Xuất sổ (Tab 4–5):** Kéo thử thanh trượt cắt giảm chi phí xem tiền mặt 6 tháng tới và tải Excel 4 Sheet."
                )
                st.markdown("---")
                st.markdown("**Giải nghĩa nhanh thuật ngữ tài chính:**")
                st.caption(
                    "• **Đã loại trừ:** Tiền chuyển qua lại giữa các TK của chính công ty hoặc tiền đưa tạm ứng — không phải chi phí tiêu mất.\n\n"
                    "• **Định phí / Biến phí:** Định phí cố định hàng tháng (lương, thuê nhà); Biến phí thay đổi theo hoạt động (quảng cáo, tiếp khách).\n\n"
                    "• **Mất oan 20% Thuế TNDN:** Chi tiền thật nhưng thiếu hóa đơn điện tử bị cơ quan Thuế gạch chi phí, làm công ty phải đóng thêm 20% thuế.\n\n"
                    "• **Đường băng tiền mặt (Runway):** Với đà thu – chi hiện tại, quỹ tiền mặt của công ty còn trụ được bao nhiêu tháng."
                )
                if st.button("Chạy Tour khoanh sáng chỉ dẫn từng vùng", type="primary", use_container_width=True, key="run_tour_btn"):
                    st.session_state["tour_seq"] = st.session_state.get("tour_seq", 0) + 1
                    st.session_state["tour_active"] = True
                    st.rerun()

    with b_gear:
        with st.container(key="hdr_gear"):
            with st.popover("Cài đặt ⚙", use_container_width=True):
                st.markdown("#### Cài đặt ngưỡng kiểm soát")
                if API_KEY:
                    st.success(f"Động cơ AI ({GEMINI_MODEL}) đang hoạt động")
                else:
                    st.error("Chưa cấu hình GEMINI_API_KEY")
                st.session_state["conf_thresh"] = st.slider(
                    "Độ tự tin tối thiểu để AI tự phân nhóm",
                    0.50, 0.95, float(st.session_state["conf_thresh"]), 0.05,
                    help="Nếu AI tự tin thấp hơn mức này, giao dịch sẽ được giữ lại ở Tab 2 để bạn kiểm tra.",
                )
                st.session_state["high_val"] = st.number_input(
                    "Ngưỡng khoản chi lớn bắt buộc duyệt (VNĐ)",
                    min_value=1_000_000,
                    value=int(st.session_state["high_val"]),
                    step=1_000_000,
                )
                st.caption(f"Đang đặt: **{int(st.session_state['high_val']):,.0f} đ** (= {int(st.session_state['high_val'])/1e6:,.1f} triệu VNĐ)")
                st.markdown("---")
                user_rules = get_user_rules(user_id)
                st.markdown(f"**Từ khóa riêng bạn đã dạy cho AI ({len(user_rules)})**")
                if user_rules:
                    st.json(user_rules)
                    if st.button("Xóa toàn bộ từ khóa đã dạy", use_container_width=True):
                        clear_user_rules(user_id)
                        st.rerun()
                else:
                    st.caption("Chưa có quy tắc riêng (bạn có thể dạy AI ở cuối Tab 2).")
                st.caption(f"Cơ sở dữ liệu: {'Supabase Cloud' if is_online_db() else 'SQLite Nội bộ'}")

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
                p_role = select_with_custom("Chức vụ", ROLE_PRESETS, user.get("role", ""), "prof_role")
                p_org = select_with_custom("Đơn vị", ORG_PRESETS, user.get("org", ""), "prof_org")
                p_phone = st.text_input("Số điện thoại", value=user.get("phone", ""), key="prof_phone")
                if st.button("Lưu cập nhật hồ sơ", type="primary", use_container_width=True, key="save_prof_btn"):
                    new_av = image_to_avatar_b64(av_upload.getvalue()) if av_upload is not None else None
                    updated_u = update_user_profile(user_id, p_name, p_role, p_org, p_phone, avatar_b64=new_av)
                    if updated_u:
                        st.session_state["user"] = updated_u
                        st.success("Đã cập nhật hồ sơ!")
                        st.rerun()
                st.markdown("---")
                if st.button("Đăng xuất tài khoản", use_container_width=True, key="logout_btn"):
                    for k in ["user", "active_report_id", "show_upload_panel", "cfo_summary"]:
                        st.session_state.pop(k, None)
                    st.rerun()

conf_thresh = float(st.session_state["conf_thresh"])
high_val = int(st.session_state["high_val"])

# ---------------------------------------------------------------------------
# Vùng Upload phân tích file mới (Trực quan, có File Excel mẫu & 3 nút thử nhanh)
# ---------------------------------------------------------------------------
if st.session_state.get("show_upload_panel", False):
    u_top1, u_top2 = st.columns([3, 1.1], vertical_alignment="center")
    with u_top1:
        st.markdown('<div class="sec-h">Tạo kỳ phân tích chi phí mới</div>', unsafe_allow_html=True)
    with u_top2:
        if st.button("← Quay lại báo cáo đang xem", use_container_width=True):
            st.session_state["show_upload_panel"] = False
            st.session_state.pop("preview_sample_img", None)
            st.rerun()

    st.markdown(
        '<div class="plain-note">'
        "<b>Hướng dẫn chuẩn bị dữ liệu rất đơn giản:</b> Bạn có thể tải lên <b>File Excel (.xlsx) / CSV</b> sao kê chi phí "
        "(chỉ cần tối thiểu 3 cột: <b>Ngay</b>, <b>So_Tien</b>, <b>Noi_Dung_CK</b>; có thêm <b>Nguoi_Chi</b>, <b>Phong_Ban</b>, <b>Co_Hoa_Don</b> càng chi tiết), "
        "hoặc tải trực tiếp <b>Bảng kê PDF</b> hay <b>Ảnh chụp hóa đơn bán lẻ (.png/.jpg)</b> để Gemini AI tự đọc chữ."
        "</div>",
        unsafe_allow_html=True,
    )

    dl_c, try1_c, try2_c, try3_c = st.columns(4)
    with dl_c:
        st.download_button(
            "Tải File Excel Mẫu (.xlsx)",
            data=build_excel_template_bytes(),
            file_name="Mau_Nhap_Chi_Phi_ExpenseGuard.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with try1_c:
        if os.path.exists(DEFAULT_DATA) and st.button("Nạp thử Bộ 100 GD Chuẩn", use_container_width=True):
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
            st.rerun()
    with try2_c:
        if os.path.exists(SAMPLE_PDF) and st.button("Nạp thử Bảng kê PDF (8 GD)", use_container_width=True):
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
            st.rerun()
    with try3_c:
        if os.path.exists(SAMPLE_IMG) and st.button("Thử AI đọc Ảnh Hóa đơn", use_container_width=True):
            st.session_state["preview_sample_img"] = True

    st.markdown("---")
    new_title = st.text_input("Đặt tên cho kỳ báo cáo mới", placeholder="VD: Chi phí vận hành Tháng 12/2026")
    up_file = st.file_uploader(
        "Chọn hoặc kéo-thả file từ máy tính của bạn (.xlsx, .csv, .pdf, .png, .jpg)",
        type=["xlsx", "csv", "pdf", "png", "jpg", "jpeg"],
    )

    # Xử lý khi người dùng bấm thử Ảnh hóa đơn mẫu hoặc tự tải file lên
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
            st.rerun()
        elif fname.endswith(".pdf"):
            d_tx, d_b = parse_pdf_transactions(raw, DEFAULT_DATA)
            if d_tx.empty:
                st.error("Không trích xuất được dòng giao dịch nào từ file PDF này.")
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
                st.rerun()
        else:
            active_img_bytes = raw
            active_img_name = up_file.name
    elif st.session_state.get("preview_sample_img") and os.path.exists(SAMPLE_IMG):
        with open(SAMPLE_IMG, "rb") as f:
            active_img_bytes = f.read()
        active_img_name = "hoa_don_tiep_khach_mau.png"

    if active_img_bytes is not None:
        title_use = new_title.strip() or f"Hóa đơn OCR – {active_img_name}"
        c_img, c_frm = st.columns([1, 1.2])
        with c_img:
            st.image(active_img_bytes, caption=f"Ảnh chứng từ: {active_img_name}", use_container_width=True)
        mime = "image/png" if active_img_name.lower().endswith(".png") else "image/jpeg"
        with st.spinner("Gemini Vision đang đọc chữ và số tiền trên ảnh hóa đơn..."):
            ocr = extract_receipt_with_gemini(active_img_bytes, mime, API_KEY, model=GEMINI_MODEL) if API_KEY else None
        with c_frm:
            st.markdown("**Kết quả AI đọc từ ảnh (bạn có thể kiểm tra trước khi lưu):**")
            with st.form("img_save_form"):
                r_date = st.text_input("Ngày chứng từ", value=str(ocr.get("ngay", "2026-12-04")) if ocr else "2026-12-04")
                r_amt = st.number_input("Tổng tiền thanh toán (VNĐ)", value=int(ocr.get("so_tien", 0) or 0) if ocr else 0, step=50_000)
                r_desc = st.text_input("Nội dung mua hàng / dịch vụ", value=str(ocr.get("noi_dung", "")) if ocr else "")
                r_inv = st.selectbox("Có phải Hóa đơn GTGT hợp lệ không?", ["Có", "Không"])
                if st.form_submit_button("Lưu chứng từ vào báo cáo mới", type="primary", use_container_width=True):
                    d_tx = pd.DataFrame([{"Ngay": r_date, "Ma_GD": "IMG001", "So_Tien": r_amt, "Noi_Dung_CK": r_desc, "Nguoi_Chi": user["full_name"], "Phong_Ban": "Kinh doanh", "Co_Hoa_Don": r_inv}])
                    d_b = pd.read_excel(DEFAULT_DATA, sheet_name="Ngan_Sach")
                    d_b["Han_Muc_VND"] = 0
                    rid = save_report(user_id, title_use, active_img_name, float(r_amt), 0.0, "Tạm tính", d_tx.to_dict("records"), d_b.to_dict("records"), {})
                    st.session_state["active_report_id"] = rid
                    st.session_state["show_upload_panel"] = False
                    st.session_state.pop("preview_sample_img", None)
                    st.rerun()
    st.stop()

# ---------------------------------------------------------------------------
# Tải báo cáo đang chọn từ Database & Chạy Engine Phân tích
# ---------------------------------------------------------------------------
active_rid = st.session_state.get("active_report_id")
active_rep = get_report(active_rid, user_id) if active_rid else None
if not active_rep:
    st.warning("Chưa có báo cáo nào. Bấm '+ Phân tích file mới' ở thanh bên trái để bắt đầu.")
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
audit_flag_count = int(tax_info["risk_count"]) + len(structuring_alerts)

subtitle_slot.markdown(
    f'<div class="eg-subtitle">Đang xem: <b>{_html.escape(active_rep["title"])}</b> · {len(df_tx)} dòng sao kê · '
    f'An toàn thuế: <b>{tax_info["tax_score"]}/100 điểm</b></div>',
    unsafe_allow_html=True,
)
with report_slot.container(key="hdr_report"):
    with st.popover("Tóm tắt AI", use_container_width=True):
        st.markdown("#### Bản tin Tóm tắt cho Giám đốc")
        st.caption("Gemini AI đọc toàn bộ báo cáo hiện tại và rút ra 4 gạch đầu dòng quan trọng nhất.")
        if st.button("Tạo bản tóm tắt ngay", type="primary", use_container_width=True, key="gen_rep_btn"):
            with st.spinner("Gemini AI đang tổng hợp số liệu..."):
                st.session_state["cfo_summary"] = generate_cfo_summary(df_out, df_b, API_KEY, model=GEMINI_MODEL)
        if st.session_state.get("cfo_summary"):
            with st.container(height=320):
                st.markdown(st.session_state["cfo_summary"])

# ---------------------------------------------------------------------------
# Thanh dẫn đường 4 bước sử dụng (Giúp người mới nhìn 3 giây biết dùng thế nào)
# ---------------------------------------------------------------------------
step2_cls = "done" if review_count == 0 else "action"
step2_txt = "Đã duyệt xong 100% giao dịch." if review_count == 0 else f"Mở Tab 2 để xác nhận {review_count} khoản tiền lớn / ghi tắt."
step3_cls = "done" if audit_flag_count == 0 else "action"
step3_txt = (
    "Hồ sơ hóa đơn & nội bộ an toàn."
    if audit_flag_count == 0
    else f"Mở Tab 3 xử lý {tax_info['missing_inv_count']} khoản thiếu HĐ & {len(structuring_alerts)} nghi vấn xé nhỏ."
)
st.markdown(
    f'<div class="wf-strip">'
    f'<div class="wf-step done"><div class="wf-num">Bước 1 · Đã nạp dữ liệu</div>'
    f'<div class="wf-title">Đọc &amp; Lọc nhiễu tự động</div>'
    f'<div class="wf-desc">Đã tách {len(valid_df)} khoản chi thực &amp; loại bỏ {excluded_count} dòng nội bộ/tạm ứng.</div></div>'
    f'<div class="wf-step {step2_cls}"><div class="wf-num">Bước 2 · {"Hoàn tất" if review_count == 0 else "Cần thao tác"}</div>'
    f'<div class="wf-title">Kiểm duyệt &amp; Chốt sổ (Tab 2)</div>'
    f'<div class="wf-desc">{_html.escape(step2_txt)}</div></div>'
    f'<div class="wf-step {step3_cls}"><div class="wf-num">Bước 3 · Bảo vệ tiền</div>'
    f'<div class="wf-title">Rà Thuế &amp; Nội bộ (Tab 3)</div>'
    f'<div class="wf-desc">{_html.escape(step3_txt)}</div></div>'
    f'<div class="wf-step"><div class="wf-num">Bước 4 · Ra quyết định</div>'
    f'<div class="wf-title">Giả lập &amp; Xuất Excel (Tab 4–5)</div>'
    f'<div class="wf-desc">Thử kịch bản cắt giảm chi phí 6 tháng &amp; tải báo cáo 4 Sheet.</div></div>'
    f"</div>",
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# 5 thẻ KPI bằng nhau (Hover giải thích bình dân)
# ---------------------------------------------------------------------------
def kpi_card(label, value, sub, tip_title, tip_text, accent, soft):
    return (
        f'<div class="kpi-card" style="--accent:{accent};--soft:{soft}">'
        f'<div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value}</div>'
        f'<div class="kpi-sub">{sub}</div>'
        f'<div class="kpi-hint">Chạm / rê chuột</div>'
        f'<div class="kpi-tip"><b>{tip_title}</b>{tip_text}</div>'
        f"</div>"
    )


pct_sub = f"Đã dùng {pct_total:.1f}% ngân sách" if total_budget > 0 else "Chưa đặt hạn mức"
actual_accent = "#DC2626" if pct_total > 100 else ("#D97706" if pct_total >= 80 else "#2563EB")
cards = "".join([
    kpi_card("Tổng thực chi", f"{total_actual/1e6:,.1f} tr đ", pct_sub, "Số tiền thực sự đã tiêu",
             f"Tổng các khoản chi thực tế ({total_actual:,.0f} đ). Hệ thống đã tự trừ ra {excluded_count} dòng chuyển tiền nội bộ, tạm ứng và trùng lặp để không bị cộng nhầm.",
             actual_accent, "#EFF6FF" if actual_accent == "#2563EB" else "#FEF2F2"),
    kpi_card("Trần ngân sách", f"{total_budget/1e6:,.1f} tr đ", "Kế hoạch chi cả kỳ", "Hạn mức ngân sách kỳ này",
             "Số tiền tối đa cho phép chi tiêu của cả 10 nhóm cộng lại. Bạn có thể chỉnh hoặc nhờ AI gợi ý ngay ở đầu Tab 1.",
             "#1B365D", "#E2E8F0"),
    kpi_card("Chờ người duyệt", f"{review_count} khoản", "Đã chốt sổ" if review_count == 0 else "Xem tại Tab 2",
             "Khoản cần con người gật đầu",
             f"Các khoản tiền lớn (trên {high_val/1e6:,.0f} triệu) hoặc ghi nội dung viết tắt mơ hồ được giữ lại ở Tab 2 để bạn kiểm tra trước khi chốt sổ.",
             "#16A34A" if review_count == 0 else "#D97706", "#DCFCE7" if review_count == 0 else "#FEF3C7"),
    kpi_card("Nguy cơ mất Thuế", f"{tax_info['cit_loss_risk_vnd']/1e6:,.2f} tr đ",
             f"Điểm hồ sơ: {tax_info['tax_score']}/100",
             "Tiền thuế TNDN (20%) mất oan",
             f"Do có {tax_info['total_risk_vnd']:,.0f} đ chi thiếu hóa đơn hoặc nộp phạt. Nếu bị Thuế loại ra, công ty phải đóng thêm 20% tiền thuế này. Mở Tab 3 để đòi lại hóa đơn!",
             "#DC2626" if tax_info["cit_loss_risk_vnd"] > 0 else "#16A34A",
             "#FEE2E2" if tax_info["cit_loss_risk_vnd"] > 0 else "#DCFCE7"),
    kpi_card("Cảnh báo bất thường", f"{anomaly_count + len(structuring_alerts)} điểm nóng",
             f"{anomaly_count} chi vọt · {len(structuring_alerts)} xé nhỏ",
             "Khoản chi vọt cao & Xé nhỏ lách duyệt",
             f"Phát hiện {anomaly_count} khoản biến phí cao gấp >=2,5 lần bình thường (Tab 1) và {len(structuring_alerts)} trường hợp chia nhỏ nhiều lệnh chi liên tiếp để né Sếp duyệt (Tab 3).",
             "#DC2626" if (anomaly_count + len(structuring_alerts)) > 0 else "#16A34A",
             "#FEE2E2" if (anomaly_count + len(structuring_alerts)) > 0 else "#DCFCE7"),
])
st.markdown(f'<div class="kpi-grid">{cards}</div>', unsafe_allow_html=True)

right_meta = (
    f"Đã tự lọc {excluded_count} dòng không phải chi phí · "
    f"Tiền thuế cứu lại được nếu thu đủ hóa đơn: <b>{tax_info['recoverable_cit_vnd']:,.0f} đ</b>"
)
if review_count > 0:
    st.markdown(
        f'<div class="eg-banner warn"><div><span class="eg-dot"></span><b>BÁO CÁO ĐANG Ở TRẠNG THÁI TẠM TÍNH</b> — '
        f'Mời bạn mở mục <b>2. Kiểm duyệt &amp; Tách gộp ({review_count})</b> bên dưới để xác nhận {review_count} khoản chờ duyệt và chốt sổ chính thức.</div>'
        f'<span style="font-size:0.86rem;opacity:.92">{right_meta}</span></div>',
        unsafe_allow_html=True,
    )
else:
    st.markdown(
        f'<div class="eg-banner ok"><div><span class="eg-dot"></span><b>ĐÃ CHỐT SỔ CHÍNH THỨC</b> — '
        f'100% giao dịch đã được kiểm duyệt, số liệu sẵn sàng xuất báo cáo tại mục 5.</div>'
        f'<span style="font-size:0.86rem;opacity:.92">{right_meta}</span></div>',
        unsafe_allow_html=True,
    )

# ---------------------------------------------------------------------------
# 5 Phân hệ làm việc chính
# ---------------------------------------------------------------------------
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "1. Tổng quan Ngân sách",
    f"2. Kiểm duyệt & Tách gộp ({review_count})",
    f"3. Lá chắn Thuế & Nội bộ ({audit_flag_count})",
    "4. Giả lập Dòng tiền 6T",
    "5. Sổ chi tiết & Xuất Excel",
])

# ===========================================================================
# TAB 1: DASHBOARD NGÂN SÁCH
# ===========================================================================
with tab1:
    tot_default_key = f"tot_{source_id}"
    if tot_default_key not in st.session_state:
        st.session_state[tot_default_key] = int(total_budget) if total_budget > 0 else 100_000_000

    with st.expander("Thiết lập hoặc Điều chỉnh Hạn mức Ngân sách (Tự chia 1 chạm hoặc nhờ AI gợi ý)", expanded=(total_budget <= 0)):
        st.caption("Bạn không cần tự tính từng dòng: chỉ cần nhập 1 con số tổng ngân sách tháng rồi bấm Phân bổ tự động, hoặc nhờ Gemini AI gợi ý từ mức chi thực tế.")
        b1, b2, b3 = st.columns([1.35, 1, 1], vertical_alignment="top")
        with b1:
            total_input = st.number_input("Tổng ngân sách toàn công ty / tháng (VNĐ)", min_value=0, step=10_000_000, key=tot_default_key)
            st.caption(f"Đang nhập: **{int(total_input):,.0f} đ** (= **{total_input/1e6:,.1f} triệu VNĐ**)")
        with b2:
            st.write("")
            do_alloc = st.button("Tự chia theo tỷ lệ chuẩn SME", use_container_width=True, key=f"alloc_{source_id}")
        with b3:
            st.write("")
            do_ai = st.button("Nhờ AI gợi ý từ thực chi", use_container_width=True, key=f"ai_{source_id}")

        if do_alloc or do_ai:
            if do_alloc:
                new_b = allocate_total_budget(total_input, current_budget)
            else:
                with st.spinner("Gemini AI đang cân đối hạn mức hợp lý..."):
                    new_b = suggest_budget_with_gemini(df_out, current_budget, API_KEY, model=GEMINI_MODEL)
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

        st.markdown("**Hoặc tinh chỉnh hạn mức riêng cho từng nhóm chi phí (VNĐ):**")
        grid_cols = st.columns(2)
        for i, (_, br) in enumerate(current_budget.iterrows()):
            with grid_cols[i % 2]:
                val_g = st.number_input(f"{br['Ma_Nhom']} · {br['Ten_Nhom']}", min_value=0, step=1_000_000, key=budget_key(br["Ma_Nhom"]))
                st.caption(f"= {val_g/1e6:,.1f} triệu đ (Đang chi: {float(df_b.loc[df_b['Ma_Nhom']==br['Ma_Nhom'], 'Thuc_Chi'].iloc[0])/1e6:,.1f} tr)")
        if st.button("Lưu định mức ngân sách", type="primary"):
            st.session_state[tot_default_key] = int(current_budget["Han_Muc_VND"].sum())
            save_report(
                user_id, active_rep["title"], active_rep["file_name"],
                total_actual, float(current_budget["Han_Muc_VND"].sum()),
                "Đã chốt" if review_count == 0 else "Tạm tính",
                df_tx.to_dict("records"), current_budget.to_dict("records"), overrides, report_id=active_rid,
            )
            st.success("Đã lưu hạn mức ngân sách!")
            st.rerun()

    if total_budget <= 0:
        st.markdown('<div class="sec-h">Cơ cấu chi tiêu thực tế theo 10 nhóm</div><div class="sec-sub">Kỳ này chưa đặt trần ngân sách; hãy bấm nút Phân bổ tự động ở khung trên để bật đèn cảnh báo Xanh – Vàng – Đỏ.</div>', unsafe_allow_html=True)
        act_df = df_b[df_b["Thuc_Chi"] > 0][["Ten_Nhom", "Thuc_Chi"]].copy()
        if not act_df.empty:
            act_df["Triệu VNĐ"] = act_df["Thuc_Chi"] / 1_000_000
            base = alt.Chart(act_df).encode(
                x=alt.X("Triệu VNĐ:Q", title="Thực chi (triệu VNĐ)", axis=alt.Axis(labelFontSize=13, titleFontSize=14)),
                y=alt.Y("Ten_Nhom:N", sort="-x", title=None, axis=alt.Axis(labelLimit=240, labelFontSize=13.5)),
            )
            bars = base.mark_bar(cornerRadiusEnd=6, height=30, color="#2563EB").encode(
                tooltip=[alt.Tooltip("Ten_Nhom:N", title="Nhóm"), alt.Tooltip("Thuc_Chi:Q", title="Thực chi (đ)", format=",.0f")]
            )
            txt = base.mark_text(align="left", dx=8, fontSize=12.5, fontWeight="bold", color="#0F172A").encode(
                text=alt.Text("Triệu VNĐ:Q", format=",.1f")
            )
            st.altair_chart((bars + txt).properties(height=420), use_container_width=True)
    else:
        st.markdown(
            '<div class="sec-h">Đèn giao thông theo dõi Ngân sách từng nhóm</div>'
            '<div class="sec-sub">Cách đọc nhanh: <b>Màu Đỏ (&gt;100%)</b> là đã tiêu lố kế hoạch · <b>Màu Vàng (80–100%)</b> là sắp cạn hạn mức, cần phanh lại · <b>Màu Xanh (&lt;80%)</b> là đang an toàn.</div>',
            unsafe_allow_html=True,
        )
        prog_df = df_b[["Ten_Nhom", "Ty_Le_%", "Canh_Bao", "Thuc_Chi", "Han_Muc_VND"]].copy()
        prog_df["Nhãn"] = prog_df.apply(
            lambda r: f"{r['Ty_Le_%']:.1f}% ({r['Thuc_Chi']/1e6:,.1f}/{r['Han_Muc_VND']/1e6:,.1f} tr)", axis=1
        )
        color_scale = alt.Scale(
            domain=["Đỏ (Vượt ngân sách)", "Vàng (Sắp vượt)", "Xanh (An toàn)", "Chưa đặt ngân sách"],
            range=["#DC2626", "#F59E0B", "#16A34A", "#94A3B8"],
        )
        base = alt.Chart(prog_df).encode(
            x=alt.X("Ty_Le_%:Q", title="Tỷ lệ ngân sách đã sử dụng (%)",
                    scale=alt.Scale(domain=[0, max(155, float(prog_df["Ty_Le_%"].max()) + 42)]),
                    axis=alt.Axis(labelFontSize=12.5, titleFontSize=13.5)),
            y=alt.Y("Ten_Nhom:N", sort="-x", title=None, axis=alt.Axis(labelLimit=230, labelFontSize=13.5)),
        )
        bars = base.mark_bar(cornerRadiusEnd=6, height=30).encode(
            color=alt.Color("Canh_Bao:N", scale=color_scale, legend=alt.Legend(title=None, orient="top", labelFontSize=12.5, symbolSize=160)),
            tooltip=[
                alt.Tooltip("Ten_Nhom:N", title="Nhóm"),
                alt.Tooltip("Han_Muc_VND:Q", title="Ngân sách (đ)", format=",.0f"),
                alt.Tooltip("Thuc_Chi:Q", title="Thực chi (đ)", format=",.0f"),
                alt.Tooltip("Ty_Le_%:Q", title="Đã dùng (%)", format=".1f"),
            ],
        )
        txt = base.mark_text(align="left", dx=7, fontSize=12, fontWeight="bold", color="#0F172A").encode(text="Nhãn:N")
        r80 = alt.Chart(pd.DataFrame({"x": [80]})).mark_rule(color="#F59E0B", strokeDash=[6, 4], strokeWidth=2).encode(x="x:Q")
        r100 = alt.Chart(pd.DataFrame({"x": [100]})).mark_rule(color="#DC2626", strokeDash=[6, 4], strokeWidth=2).encode(x="x:Q")
        st.altair_chart((bars + txt + r80 + r100).properties(height=450), use_container_width=True)

        st.markdown("---")
        st.markdown('<div class="sec-h">Đối chiếu Ngân sách giao và Thực tế đã chi của cả 10 nhóm (Triệu VNĐ)</div>', unsafe_allow_html=True)
        comp = df_b[["Ten_Nhom", "Han_Muc_VND", "Thuc_Chi"]].copy()
        comp["Ngân sách giao"] = comp["Han_Muc_VND"] / 1e6
        comp["Thực tế đã chi"] = comp["Thuc_Chi"] / 1e6
        comp_m = comp.melt(id_vars=["Ten_Nhom"], value_vars=["Ngân sách giao", "Thực tế đã chi"], var_name="Chỉ tiêu", value_name="Triệu VNĐ")
        comp_chart = (
            alt.Chart(comp_m)
            .mark_bar(cornerRadiusEnd=4, height=13)
            .encode(
                y=alt.Y("Ten_Nhom:N", title=None, sort=alt.EncodingSortField(field="Triệu VNĐ", op="max", order="descending"),
                        axis=alt.Axis(labelFontSize=13, labelLimit=230)),
                yOffset="Chỉ tiêu:N",
                x=alt.X("Triệu VNĐ:Q", title="Triệu VNĐ", axis=alt.Axis(labelFontSize=12.5, titleFontSize=13.5)),
                color=alt.Color("Chỉ tiêu:N", scale=alt.Scale(domain=["Ngân sách giao", "Thực tế đã chi"], range=["#CBD5E1", "#2563EB"]),
                                legend=alt.Legend(title=None, orient="top", labelFontSize=12.5, symbolSize=160)),
                tooltip=[alt.Tooltip("Ten_Nhom:N", title="Nhóm"), alt.Tooltip("Chỉ tiêu:N"),
                         alt.Tooltip("Triệu VNĐ:Q", title="Triệu đ", format=",.2f")],
            )
            .properties(height=440)
        )
        st.altair_chart(comp_chart, use_container_width=True)

    st.markdown("---")
    col_d, col_a = st.columns([1, 2])
    with col_d:
        st.markdown('<div class="sec-h">Tỷ trọng Chi cố định &amp; Chi linh hoạt</div>', unsafe_allow_html=True)
        st.caption("Định phí = Lương, thuê nhà cố định · Biến phí = Quảng cáo, tiếp khách, thuê ngoài.")
        type_df = valid_df.groupby("Loai_Chi_Phi")["So_Tien"].sum().reset_index() if not valid_df.empty else pd.DataFrame()
        if not type_df.empty and type_df["So_Tien"].sum() > 0:
            type_df["Tỷ trọng"] = type_df["So_Tien"] / type_df["So_Tien"].sum()
            donut = (
                alt.Chart(type_df)
                .mark_arc(innerRadius=64, outerRadius=116)
                .encode(
                    theta="So_Tien:Q",
                    color=alt.Color("Loai_Chi_Phi:N", scale=alt.Scale(range=["#1D4ED8", "#38BDF8"]),
                                    legend=alt.Legend(title=None, orient="bottom", labelFontSize=12.5)),
                    tooltip=[alt.Tooltip("Loai_Chi_Phi:N", title="Loại"), alt.Tooltip("So_Tien:Q", title="Tổng (đ)", format=",.0f"),
                             alt.Tooltip("Tỷ trọng:Q", format=".1%")],
                )
                .properties(height=285)
            )
            st.altair_chart(donut, use_container_width=True)
    with col_a:
        st.markdown('<div class="sec-h">Các khoản Biến phí vọt cao bất thường</div>', unsafe_allow_html=True)
        st.caption("Chỉ bắt các khoản chi linh hoạt cao gấp từ 2,5 lần mức bình thường của nhóm (không báo nhầm vào tiền Lương hay Thuê nhà cố định).")
        anom = df_out[df_out["Anomaly"]][["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Ma_Nhom", "Ly_Do_Anomaly"]]
        if anom.empty:
            st.success("Không phát hiện khoản chi linh hoạt nào tăng vọt bất thường trong kỳ này.")
        else:
            render_table(anom, max_height=285)

    st.markdown('<div class="sec-h">Bảng tổng hợp Ngân sách &amp; Thực chi 10 nhóm</div>', unsafe_allow_html=True)
    render_table(df_b[["Ma_Nhom", "Ten_Nhom", "Phong_Ban", "Han_Muc_VND", "Thuc_Chi", "Chenh_Lech", "Ty_Le_%", "Canh_Bao"]], max_height=520)

# ===========================================================================
# TAB 2: KIỂM DUYỆT CON NGƯỜI & TÁCH GIAO DỊCH CHI GỘP
# ===========================================================================
with tab2:
    st.markdown(
        '<div class="plain-note">'
        "<b>Tại sao cần bước Kiểm duyệt này?</b> Để tránh AI tự ý hạch toán sai tiền của doanh nghiệp, hệ thống chủ động giữ lại "
        f"các khoản <b>chi lớn (trên {high_val/1e6:,.0f} triệu đ)</b> hoặc <b>nội dung ghi tắt mơ hồ (AI tự tin dưới {conf_thresh:.0%})</b>. "
        "Bạn chỉ cần kiểm tra Nhóm chi phí ở cột phải (đổi lại nếu cần) rồi bấm <b>Duyệt</b> để chuyển báo cáo sang trạng thái <b>Đã chốt sổ chính thức</b>."
        "</div>",
        unsafe_allow_html=True,
    )

    review_df = df_out[df_out["Can_Nguoi_Duyet"]].copy()
    cat_opts = list(CATEGORIES.keys())
    if review_df.empty:
        st.markdown(
            '<div class="eg-banner ok"><div><span class="eg-dot"></span><b>Tuyệt vời! Không còn khoản chi nào chờ duyệt.</b> '
            "Toàn bộ số liệu của kỳ này đã được xác nhận và chốt sổ chính thức.</div></div>",
            unsafe_allow_html=True,
        )
    else:
        st.markdown(f'<div class="sec-h">Danh sách {len(review_df)} giao dịch chờ bạn xác nhận</div>', unsafe_allow_html=True)
        with st.container(height=490):
            for _, rv in review_df.iterrows():
                gid = rv["Ma_GD"]
                conf = float(rv["Confidence"])
                amt_rv = float(rv["So_Tien"])
                is_low_conf = conf < conf_thresh
                is_big_amt = amt_rv > high_val
                if is_low_conf and is_big_amt:
                    why_badge = f'<span class="pill pill-red">Giữ lại vì: Tiền lớn &gt; {high_val/1e6:,.0f} tr &amp; Nội dung mơ hồ</span>'
                elif is_low_conf:
                    why_badge = f'<span class="pill pill-yellow">Giữ lại vì: Nội dung viết tắt / mơ hồ (AI tự tin {conf:.0%})</span>'
                else:
                    why_badge = f'<span class="pill pill-blue">Giữ lại vì: Khoản chi lớn (&gt; {high_val/1e6:,.0f} triệu đ) cần kiểm chứng</span>'

                with st.container(border=True):
                    ca, cb, cc = st.columns([0.4, 3.6, 2.2], vertical_alignment="center")
                    with ca:
                        st.checkbox("Chọn", value=True, key=f"chk_{source_id}_{gid}", label_visibility="collapsed")
                    with cb:
                        st.markdown(
                            f'<div class="rv-title">{_html.escape(gid)} · {_cell("Ngay", rv["Ngay"])} · '
                            f'<span class="rv-amt">{amt_rv:,.0f} đ</span></div>'
                            f'<div style="margin:4px 0">{why_badge}</div>'
                            f'<div class="rv-desc">Nội dung sao kê: “{_html.escape(str(rv["Noi_Dung_CK"]))}”</div>'
                            f'<div class="rv-reason">Người chi: <b>{_html.escape(str(rv["Nguoi_Chi"]))}</b> ({_html.escape(str(rv["Phong_Ban"]))}) · Gợi ý AI: {_html.escape(str(rv["Ly_Do"]))}</div>',
                            unsafe_allow_html=True,
                        )
                    with cc:
                        cur = rv["Ma_Nhom"] if rv["Ma_Nhom"] in cat_opts else cat_opts[0]
                        st.selectbox(
                            "Xếp vào nhóm chi phí", cat_opts, index=cat_opts.index(cur),
                            format_func=lambda k: f"{k} · {CATEGORIES[k]['name']}",
                            key=f"sel_{source_id}_{gid}",
                        )
        d1, d2 = st.columns(2)
        with d1:
            if st.button("Xác nhận duyệt các dòng đã tích chọn", type="primary", use_container_width=True):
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
        with d2:
            if st.button(f"Duyệt nhanh toàn bộ ({len(review_df)} dòng) & Chốt sổ", use_container_width=True):
                new_ov = dict(overrides)
                for gid in review_df["Ma_GD"]:
                    new_ov[gid] = st.session_state.get(f"sel_{source_id}_{gid}")
                save_report(
                    user_id, active_rep["title"], active_rep["file_name"],
                    total_actual, total_budget, "Đã chốt",
                    df_tx.to_dict("records"), current_budget.to_dict("records"), new_ov, report_id=active_rid,
                )
                st.rerun()

    st.markdown("---")
    with st.expander("Tiện ích thực tế: Tách 1 lệnh chuyển khoản gộp thành 2 khoản chi riêng (Split Transaction)", expanded=False):
        st.caption(
            "Dùng khi nhân viên chuyển khoản 1 lần gộp cả 2 việc khác nhau (ví dụ: vừa trả tiền xe Grab vừa trả tiền ăn trưa tiếp khách). "
            "Bạn chỉ cần nhập số tiền Phần 1, máy sẽ tự động trừ ra số tiền còn lại cho Phần 2 để không bao giờ lệch sao kê ngân hàng."
        )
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
                    f"{'[Gợi ý tách gộp] ' if r['_prio'] == 0 else ''}"
                    f"{r['Ma_GD']} · {r['So_Tien']:,.0f} đ — “{r['Noi_Dung_CK']}”"
                )
                for _, r in splittable.iterrows()
            }
            chosen_gid = st.selectbox(
                "Chọn giao dịch muốn tách làm 2 khoản",
                split_gids,
                format_func=lambda g: gid_map.get(g, g),
                key=f"split_pick_{source_id}",
            )
            orig_row = df_tx[df_tx["Ma_GD"].astype(str) == str(chosen_gid)].iloc[0]
            orig_amt = int(float(orig_row["So_Tien"]))
            orig_desc = str(orig_row["Noi_Dung_CK"])
            default_part1 = max(50_000, round((orig_amt * 0.35) / 10_000) * 10_000)
            if default_part1 >= orig_amt:
                default_part1 = orig_amt // 2

            sp_c1, sp_c2 = st.columns(2)
            with sp_c1:
                st.markdown(f"**Phần thứ nhất (`{chosen_gid}-A`)**")
                amt_a = st.number_input(
                    "Số tiền Phần 1 (VNĐ)",
                    min_value=10_000,
                    max_value=max(10_000, orig_amt - 10_000),
                    value=int(default_part1),
                    step=50_000,
                    key=f"sp_amt_{source_id}_{chosen_gid}",
                )
                desc_a = st.text_input(
                    "Mô tả Phần 1",
                    value=f"{orig_desc} (Khoản 1)",
                    key=f"sp_da_{source_id}_{chosen_gid}",
                )
                cat_a = st.selectbox(
                    "Xếp Phần 1 vào nhóm",
                    cat_opts,
                    index=cat_opts.index("EXP-07") if "EXP-07" in cat_opts else 0,
                    format_func=lambda k: f"{k} · {CATEGORIES[k]['name']}",
                    key=f"sp_ca_{source_id}_{chosen_gid}",
                )
            amt_b = orig_amt - int(amt_a)
            with sp_c2:
                st.markdown(f"**Phần thứ hai (`{chosen_gid}-B` · Máy tự trừ cân đối)**")
                st.text_input(
                    "Số tiền Phần 2 còn lại (VNĐ)",
                    value=f"{amt_b:,.0f} đ (Tổng 2 phần = {orig_amt:,.0f} đ)",
                    disabled=True,
                    key=f"sp_amtb_{source_id}_{chosen_gid}_{amt_b}",
                )
                desc_b = st.text_input(
                    "Mô tả Phần 2",
                    value=f"{orig_desc} (Khoản 2)",
                    key=f"sp_db_{source_id}_{chosen_gid}",
                )
                cat_b = st.selectbox(
                    "Xếp Phần 2 vào nhóm",
                    cat_opts,
                    index=cat_opts.index("EXP-04") if "EXP-04" in cat_opts else 0,
                    format_func=lambda k: f"{k} · {CATEGORIES[k]['name']}",
                    key=f"sp_cb_{source_id}_{chosen_gid}",
                )

            if st.button("Tách thành 2 dòng hạch toán & Lưu ngay", type="primary", key=f"do_split_{source_id}"):
                new_tx_list = []
                for rec in df_tx.to_dict("records"):
                    if str(rec.get("Ma_GD")) == str(chosen_gid):
                        rec_a = dict(rec)
                        rec_a["Ma_GD"] = f"{chosen_gid}-A"
                        rec_a["So_Tien"] = float(amt_a)
                        rec_a["Noi_Dung_CK"] = desc_a.strip() or orig_desc
                        rec_b = dict(rec)
                        rec_b["Ma_GD"] = f"{chosen_gid}-B"
                        rec_b["So_Tien"] = float(amt_b)
                        rec_b["Noi_Dung_CK"] = desc_b.strip() or orig_desc
                        new_tx_list.extend([rec_a, rec_b])
                    else:
                        new_tx_list.append(rec)
                new_ov = dict(overrides)
                new_ov.pop(str(chosen_gid), None)
                new_ov[f"{chosen_gid}-A"] = cat_a
                new_ov[f"{chosen_gid}-B"] = cat_b
                save_report(
                    user_id, active_rep["title"], active_rep["file_name"],
                    total_actual, total_budget, "Tạm tính",
                    new_tx_list, current_budget.to_dict("records"), new_ov, report_id=active_rid,
                )
                st.success(f"Đã tách {chosen_gid} thành {chosen_gid}-A ({amt_a:,.0f} đ) và {chosen_gid}-B ({amt_b:,.0f} đ)!")
                st.rerun()

    if overrides:
        st.markdown("---")
        st.markdown(f'<div class="sec-h">Lịch sử đã xác nhận duyệt ({len(overrides)} dòng)</div>', unsafe_allow_html=True)
        render_table(
            df_out[df_out["Ma_GD"].isin(list(overrides.keys()))][["Ma_GD", "Ngay", "So_Tien", "Noi_Dung_CK", "Ma_Nhom", "Layer_Xu_Ly"]],
            max_height=320,
        )
        if st.button("Hoàn tác (Hủy duyệt để kiểm tra lại từ đầu)"):
            save_report(
                user_id, active_rep["title"], active_rep["file_name"],
                total_actual, total_budget, "Tạm tính",
                df_tx.to_dict("records"), current_budget.to_dict("records"), {}, report_id=active_rid,
            )
            st.rerun()

    st.markdown("---")
    with st.expander("Dạy thêm từ khóa viết tắt riêng của công ty bạn cho AI"):
        st.caption("Ví dụ: Công ty bạn hay chuyển khoản ghi 'a tuan' để trả tiền tiếp khách -> Hãy lưu từ khóa 'a tuan' vào nhóm Tiếp khách để lần sau máy tự hiểu 100%.")
        with st.form("learn_rule_form"):
            r1, r2 = st.columns([1.2, 1])
            with r1:
                kw_input = st.text_input("Từ khóa thường gặp trong sao kê", placeholder="VD: a tuan, chi hoa, xuong in minh tam")
            with r2:
                cat_input = st.selectbox("Tự động xếp vào nhóm", cat_opts, format_func=lambda k: f"{k} · {CATEGORIES[k]['name']}")
            if st.form_submit_button("Lưu quy tắc cho các kỳ sau", type="primary") and kw_input.strip():
                upsert_user_rule(user_id, strip_accents(kw_input.strip()), cat_input)
                st.success(f"Đã dạy AI: Cứ gặp “{kw_input}” sẽ tự động xếp vào {cat_input}!")
                st.rerun()

# ===========================================================================
# TAB 3: LÁ CHẮN THUẾ TNDN & KIỂM SOÁT NỘI BỘ (CHIA 3 NGĂN GỌN GÀNG, KHÔNG NGỢP)
# ===========================================================================
with tab3:
    gauge_svg = render_tax_gauge_svg(tax_info["tax_score"], tax_info["score_label"])
    hero_html = (
        f'<div class="tax-hero">'
        f"{gauge_svg}"
        f'<div class="tax-hero-right">'
        f"<h3>Lá chắn Bảo vệ Chi phí Thuế TNDN &amp; Kiểm soát Gian lận Nội bộ</h3>"
        f'<div class="tax-hero-desc">'
        f"<b>Hiểu đơn giản trong 10 giây:</b> Khi công ty chi tiền thật nhưng nhân viên quên lấy Hóa đơn đỏ điện tử, cơ quan Thuế sẽ gạch bỏ khoản chi đó "
        f"(theo Thông tư 96/2015/TT-BTC), làm công ty bị <b>mất oan thêm 20% tiền thuế TNDN</b>. Phân hệ này giúp bạn thu hồi kịp hóa đơn để cứu tiền thuế."
        f"</div>"
        f'<div class="tax-stat-grid">'
        f'<div class="tax-stat-tile"><div class="tax-stat-lbl">Chi phí thiếu HĐ / Phạt</div>'
        f'<div class="tax-stat-val">{tax_info["total_risk_vnd"]/1e6:,.2f} tr đ</div>'
        f'<div class="tax-stat-sub">{tax_info["risk_count"]} giao dịch cần chú ý</div></div>'
        f'<div class="tax-stat-tile"><div class="tax-stat-lbl">Tiền thuế 20% nguy cơ mất</div>'
        f'<div class="tax-stat-val" style="color:#FCA5A5 !important">{tax_info["cit_loss_risk_vnd"]:,.0f} đ</div>'
        f'<div class="tax-stat-sub">+ {tax_info["late_fee_90d_vnd"]:,.0f} đ lãi phạt nếu trễ 90 ngày</div></div>'
        f'<div class="tax-stat-tile"><div class="tax-stat-lbl">Tiền thuế cứu lại được ngay</div>'
        f'<div class="tax-stat-val" style="color:#6EE7B7 !important">{tax_info["recoverable_cit_vnd"]:,.0f} đ</div>'
        f'<div class="tax-stat-sub">Nếu đòi đủ {tax_info["missing_inv_count"]} hóa đơn đang nợ</div></div>'
        f'<div class="tax-stat-tile"><div class="tax-stat-lbl">Hóa đơn XML đã khớp</div>'
        f'<div class="tax-stat-val">{tax_info["xml_matched_count"]} hóa đơn</div>'
        f'<div class="tax-stat-sub">Bản gốc chuẩn Tổng cục Thuế</div></div>'
        f"</div></div></div>"
    )
    st.markdown(hero_html, unsafe_allow_html=True)

    # Chia làm 3 ngăn con rõ ràng để người dùng không bị ngợp khi cuộn trang
    sub_t1, sub_t2, sub_t3 = st.tabs([
        f"3.1 Đòi hóa đơn thiếu qua Zalo / Email ({tax_info['missing_inv_count']} khoản)",
        "3.2 Khớp Hóa đơn Điện tử XML tự động",
        f"3.3 Bắt 'Xé nhỏ lệnh chi' & Rò rỉ phần mềm ({len(structuring_alerts)} cụm)",
    ])

    with sub_t1:
        c_risk, c_chase = st.columns([1.22, 1])
        with c_risk:
            st.markdown('<div class="sec-h">Các khoản chi có nguy cơ bị Thuế loại bỏ</div>', unsafe_allow_html=True)
            st.markdown(
                '<div class="sec-sub">Máy tự phân biệt: <b>Thiếu hóa đơn</b> (cứu được nếu đòi nhà cung cấp xuất bổ sung) và <b>Tiền nộp phạt</b> (luật quy định không được tính chi phí).</div>',
                unsafe_allow_html=True,
            )
            if tax_info["df_risks"].empty:
                st.success("Tuyệt vời! 100% chi phí trong kỳ đều đã có hóa đơn chứng từ hợp lệ.")
            else:
                render_table(
                    tax_info["df_risks"][[
                        "Ma_GD", "Ngay", "Nguoi_Chi", "So_Tien",
                        "Loai_Rui_Ro", "Thue_TNDN_Nguy_Co", "Noi_Dung_CK",
                    ]],
                    max_height=430,
                )

        with c_chase:
            st.markdown('<div class="sec-h">Soạn tin nhắn nhắc Nhân sự nộp Hóa đơn (1 chạm)</div>', unsafe_allow_html=True)
            st.markdown('<div class="sec-sub">Chọn tên nhân viên đang nợ hóa đơn bên dưới -> Bấm nút Copy ở góc khung tin nhắn để gửi Zalo / Email ngay.</div>', unsafe_allow_html=True)
            chasers = tax_info["chasers"]
            if not chasers:
                st.success("Không còn nhân sự nào nợ hóa đơn trong kỳ này.")
            else:
                emp_labels = [
                    f"{c['Nguoi_Chi']} ({c['Phong_Ban']}) — Nợ {c['So_Khoan_Thieu']} HĐ · {c['Tong_Tien_Thieu']:,.0f} đ (Cứu {c['Thue_Cuu_Duoc']:,.0f} đ thuế)"
                    for c in chasers
                ]
                sel_emp_idx = st.selectbox(
                    "Chọn người cần nhắc bổ sung hóa đơn",
                    range(len(chasers)),
                    format_func=lambda i: emp_labels[i],
                    key=f"chase_emp_{source_id}",
                )
                chosen_chaser = chasers[sel_emp_idx]

                t_col1, t_col2 = st.columns([1.15, 1])
                with t_col1:
                    tone_opt = st.selectbox(
                        "Giọng điệu tin nhắn",
                        ["Nhắc lịch sự qua Zalo", "Email chuẩn Kế toán trưởng", "Nhắc khẩn trước ngày khóa sổ"],
                        key=f"chase_tone_{source_id}",
                    )
                with t_col2:
                    dl_opt = st.text_input("Hạn chót nộp", value="17h00 Thứ Sáu tuần này", key=f"chase_dl_{source_id}")

                msg_cache_key = f"chaser_msg_{source_id}_{chosen_chaser['Nguoi_Chi']}"
                current_msg = st.session_state.get(msg_cache_key, chosen_chaser["Tin_Nhan_Mau"])

                btn_ai_chase, btn_dl_all = st.columns(2)
                with btn_ai_chase:
                    if st.button("Nhờ AI viết lại theo giọng trên", use_container_width=True, key=f"ai_chase_{source_id}"):
                        with st.spinner("Gemini AI đang biên tập lời nhắn..."):
                            st.session_state[msg_cache_key] = polish_chaser_with_gemini(
                                chosen_chaser, tone_opt, dl_opt, API_KEY, model=GEMINI_MODEL
                            )
                            current_msg = st.session_state[msg_cache_key]
                with btn_dl_all:
                    all_txt = ("\n" + "=" * 68 + "\n\n").join(c["Tin_Nhan_Mau"] for c in chasers)
                    st.download_button(
                        f"Tải file nhắc tất cả ({len(chasers)} người)",
                        data=all_txt.encode("utf-8-sig"),
                        file_name="Danh_Sach_Nhac_Hoa_Don.txt",
                        mime="text/plain",
                        use_container_width=True,
                    )

                st.caption("Bấm biểu tượng Copy ở góc trên bên phải khung văn bản dưới đây để dán vào Zalo:")
                st.code(current_msg, language="text")

    with sub_t2:
        st.markdown(
            '<div class="plain-note">'
            "<b>File Hóa đơn XML là gì?</b> Ở Việt Nam hiện nay, hóa đơn điện tử hợp pháp gốc của Tổng cục Thuế là một file đuôi <b>.xml</b> "
            "(chứ không phải ảnh chụp hay PDF vì ảnh rất dễ bị sửa số tiền bằng Photoshop). Khi nhân viên hoặc nhà cung cấp gửi file <b>.xml</b> về, "
            "bạn thả vào đây — máy sẽ tự tìm đúng dòng chuyển khoản đang nợ hóa đơn để gạch nợ và tăng Điểm an toàn thuế!"
            "</div>",
            unsafe_allow_html=True,
        )
        x_col1, x_col2 = st.columns([1.8, 1.2], vertical_alignment="bottom")
        with x_col1:
            xml_files = st.file_uploader(
                "Tải lên một hoặc nhiều file Hóa đơn điện tử (.xml)",
                type=["xml"],
                accept_multiple_files=True,
                key=f"xml_up_{source_id}",
            )
        with x_col2:
            if st.button(
                "Dùng thử ngay: Nạp bộ Hóa đơn XML mẫu khớp tự động",
                type="primary",
                use_container_width=True,
                key=f"sample_xml_btn_{source_id}",
            ):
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
                df_xml_match[[
                    "So_Hoa_Don", "Ngay_Lap", "Nha_Cung_Cap", "MST_NCC",
                    "Tong_Thanh_Toan", "Ma_GD_Khop", "Do_Chinh_Xac_Khop", "Ket_Qua_Doi_Chieu",
                ]],
                max_height=300,
            )
            valid_matches = [m for m in matched_list if m["Da_Khop"]]
            if valid_matches:
                saved_now = round(sum(float(m["Tong_Thanh_Toan"]) for m in valid_matches) * 0.20)
                xm1, xm2 = st.columns([1.3, 1.7], vertical_alignment="center")
                with xm1:
                    if st.button(
                        f"Xác nhận khớp {len(valid_matches)} Hóa đơn XML & Cập nhật Điểm Thuế",
                        type="primary",
                        use_container_width=True,
                        key=f"apply_xml_{source_id}",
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
                with xm2:
                    st.info(
                        f"Bấm nút xác nhận bên cạnh để bổ sung chứng từ cho **{len(valid_matches)} giao dịch**, "
                        f"giúp công ty bảo vệ ngay **{saved_now:,.0f} đ** tiền thuế TNDN (20%)!"
                    )

    with sub_t3:
        st.markdown(
            '<div class="plain-note">'
            f"<b>Thế nào là 'Xé nhỏ lệnh chi lách hạn mức'?</b> Giả sử công ty quy định khoản chi từ <b>{high_val:,.0f} đ</b> trở lên phải trình Giám đốc ký duyệt. "
            "Nếu một nhân viên muốn tiêu số tiền lớn hơn nhưng tự ý <b>chia nhỏ thành nhiều lần chuyển khoản liên tiếp trong vòng 7 ngày</b> (mỗi lần đều nhỏ hơn hạn mức để tự duyệt), "
            "Radar dưới đây sẽ cộng dồn ngầm và báo động ngay cho Giám đốc!"
            "</div>",
            unsafe_allow_html=True,
        )
        if not structuring_alerts:
            st.success(f"Không phát hiện trường hợp nào chia nhỏ giao dịch để lách ngưỡng duyệt {high_val:,.0f} đ trong kỳ này.")
        else:
            for al in structuring_alerts:
                sev_cls = "" if al["Muc_Do"] == "Cao" else "med"
                pill_cls = "pill-red" if al["Muc_Do"] == "Cao" else "pill-yellow"
                st.markdown(
                    f'<div class="struct-card {sev_cls}">'
                    f'<div class="struct-top">'
                    f'<div class="struct-who">Người chi: {_html.escape(al["Nguoi_Chi"])} (Phòng {_html.escape(al["Phong_Ban"])}) '
                    f'<span class="pill pill-blue">{_html.escape(al["Ma_Nhom"])} · {_html.escape(al["Ten_Nhom"])}</span></div>'
                    f'<span class="pill {pill_cls}">Mức nghi vấn: {al["Muc_Do"]} · Vượt +{al["Vuot_Nguong_%"]:.1f}% trần tự duyệt</span>'
                    f"</div>"
                    f'<div class="struct-metrics">'
                    f'<div><div class="sm-lbl">Tổng tiền gộp 7 ngày</div><div class="sm-val" style="color:#B91C1C">{al["Tong_Cong_Don"]:,.0f} đ</div></div>'
                    f'<div><div class="sm-lbl">Số lần chẻ nhỏ</div><div class="sm-val">{al["So_Giao_Dich_Nho"]} lần chuyển liên tiếp</div></div>'
                    f'<div><div class="sm-lbl">Trung bình mỗi lần</div><div class="sm-val">{al["Trung_Binh_Lenh"]:,.0f} đ (&lt; {high_val/1e6:.0f} tr)</div></div>'
                    f'<div><div class="sm-lbl">Trong khoảng ngày</div><div class="sm-val">{_html.escape(al["Khoang_Thoi_Gian"])}</div></div>'
                    f"</div>"
                    f'<div style="font-size:0.88rem;color:#475569">Các mã giao dịch nằm trong cụm này: <b>{_html.escape(al["Danh_Sach_GD"])}</b></div>'
                    f"</div>",
                    unsafe_allow_html=True,
                )
                with st.expander(f"Bấm để xem chi tiết {al['So_Giao_Dich_Nho']} lần chuyển khoản của {al['Nguoi_Chi']}"):
                    render_table(pd.DataFrame(al["Chi_Tiet"]), max_height=240)

        st.markdown("---")
        s_col1, s_col2 = st.columns([1.2, 1])
        with s_col1:
            saas = leak_info["saas_summary"]
            st.markdown(
                f'<div class="sec-h">Rà soát Phần mềm &amp; Cloud trả phí hàng tháng (Ước tính năm: {saas.get("annualized_vnd", 0)/1e6:,.1f} tr đ/năm)</div>'
                f'<div class="sec-sub">Gom {saas.get("count", 0)} khoản mua phần mềm ({saas.get("monthly_vnd", 0):,.0f} đ/tháng) để tắt bớt các tài khoản nhân viên nghỉ việc không còn dùng.</div>',
                unsafe_allow_html=True,
            )
            if saas.get("df_saas") is not None and not saas["df_saas"].empty:
                render_table(saas["df_saas"], max_height=280)
            else:
                st.info("Kỳ này không phát sinh khoản thuê bao phần mềm/Cloud.")
        with s_col2:
            st.markdown(
                '<div class="sec-h">Nhân sự tái phạm chi không có hóa đơn</div>'
                '<div class="sec-sub">Những cá nhân có từ 2 lần trở lên chi tiêu quên lấy hóa đơn trong cùng một kỳ.</div>',
                unsafe_allow_html=True,
            )
            rep_no_inv = leak_info["repeat_no_inv"]
            if rep_no_inv is not None and not rep_no_inv.empty:
                render_table(rep_no_inv, max_height=280)
            else:
                st.success("Không có nhân sự nào quên lấy hóa đơn lặp lại từ 2 lần trở lên.")

# ===========================================================================
# TAB 4: PHÒNG GIẢ LẬP DÒNG TIỀN 6 THÁNG (BÌNH DÂN HÓA 100% THUẬT NGỮ)
# ===========================================================================
with tab4:
    st.markdown(
        '<div class="sim-hero">'
        "<div><h3>Phòng Giả lập Quyết định cho Chủ Doanh nghiệp — Nếu Cắt giảm Chi phí thì Công ty Sống khỏe thêm Bao lâu?</h3>"
        "<p>Bấm chọn nhanh 1 kịch bản mẫu bên dưới (hoặc tự kéo thanh trượt) để xem ngay số tiền tiết kiệm được và quỹ tiền mặt của công ty trong 6 tháng tới.</p></div>"
        '<span class="pill pill-blue" style="font-size:0.85rem;padding:6px 14px">Dự báo 6 Tháng tới</span>'
        "</div>",
        unsafe_allow_html=True,
    )

    for c_code in ADJUSTABLE_CATS:
        st.session_state.setdefault(f"sim_adj_{source_id}_{c_code}", 0)
    st.session_state.setdefault(f"sim_rev_delta_{source_id}", 0)

    p1, p2, p3, p4 = st.columns(4)
    with p1:
        if st.button("Thử kịch bản 1: Tiết kiệm nhẹ (-15%)", use_container_width=True, key=f"pre1_{source_id}"):
            for c_code in ADJUSTABLE_CATS:
                st.session_state[f"sim_adj_{source_id}_{c_code}"] = -15
            st.session_state[f"sim_rev_delta_{source_id}"] = 0
            st.rerun()
    with p2:
        if st.button("Thử kịch bản 2: Thắt lưng buộc bụng", use_container_width=True, key=f"pre2_{source_id}"):
            preset_map = {"EXP-03": -30, "EXP-04": -35, "EXP-05": -15, "EXP-06": -20, "EXP-07": -15, "EXP-08": -25}
            for c_code, v in preset_map.items():
                st.session_state[f"sim_adj_{source_id}_{c_code}"] = v
            st.session_state[f"sim_rev_delta_{source_id}"] = 0
            st.rerun()
    with p3:
        if st.button("Thử kịch bản 3: Doanh thu sụt -20%", use_container_width=True, key=f"pre3_{source_id}"):
            preset_map = {"EXP-03": -35, "EXP-04": -50, "EXP-05": -20, "EXP-06": -25, "EXP-07": -20, "EXP-08": -35}
            for c_code, v in preset_map.items():
                st.session_state[f"sim_adj_{source_id}_{c_code}"] = v
            st.session_state[f"sim_rev_delta_{source_id}"] = -20
            st.rerun()
    with p4:
        if st.button("Đặt lại như hiện tại (0%)", use_container_width=True, key=f"pre0_{source_id}"):
            for c_code in ADJUSTABLE_CATS:
                st.session_state[f"sim_adj_{source_id}_{c_code}"] = 0
            st.session_state[f"sim_rev_delta_{source_id}"] = 0
            st.rerun()

    default_rev = max(50_000_000, round((total_actual * 0.80) / 10_000_000) * 10_000_000) if total_actual > 0 else 300_000_000
    default_cash = max(200_000_000, round((total_actual * 2.2) / 50_000_000) * 50_000_000) if total_actual > 0 else 800_000_000

    in_c1, in_c2, in_c3 = st.columns([1.15, 1.15, 1.1])
    with in_c1:
        cash_on_hand = st.number_input(
            "Tiền mặt hiện còn trong két & ngân hàng (VNĐ)",
            min_value=0,
            value=int(default_cash),
            step=50_000_000,
            key=f"sim_cash_{source_id}",
        )
        st.caption(f"Đang nhập: **{int(cash_on_hand):,.0f} đ** (= **{cash_on_hand/1e6:,.1f} triệu VNĐ**)")
    with in_c2:
        monthly_rev = st.number_input(
            "Doanh thu bán hàng trung bình mỗi tháng (VNĐ)",
            min_value=0,
            value=int(default_rev),
            step=20_000_000,
            key=f"sim_rev_{source_id}",
        )
        st.caption(f"Đang nhập: **{int(monthly_rev):,.0f} đ** (= **{monthly_rev/1e6:,.1f} triệu VNĐ**)")
    with in_c3:
        rev_delta = st.slider(
            "Giả sử doanh thu tăng / giảm thêm (%)",
            min_value=-40,
            max_value=40,
            step=5,
            key=f"sim_rev_delta_{source_id}",
        )
        sim_rev_preview = monthly_rev * (1 + rev_delta / 100.0)
        st.caption(f"Doanh thu kịch bản: **{sim_rev_preview/1e6:,.1f} triệu VNĐ/tháng**")

    st.markdown('<div class="sec-h">Kéo thanh trượt để thử cắt giảm (-) hoặc tăng thêm (+) từng khoản chi linh hoạt</div>', unsafe_allow_html=True)
    st.caption("Lưu ý: Hệ thống giữ nguyên 100% Lương cứng nhân sự (EXP-01) và Tiền thuê mặt bằng cố định (EXP-02) để không ảnh hưởng bộ máy vận hành.")
    cat_actual_lookup = valid_df.groupby("Ma_Nhom")["So_Tien"].sum().to_dict() if not valid_df.empty else {}
    sl_cols = st.columns(3)
    adjustments_pct = {}
    for idx_c, c_code in enumerate(ADJUSTABLE_CATS):
        cur_c_spend = float(cat_actual_lookup.get(c_code, 0.0))
        with sl_cols[idx_c % 3]:
            adjustments_pct[c_code] = st.slider(
                f"{CATEGORIES[c_code]['name']} (Đang chi {cur_c_spend/1e6:,.1f} tr)",
                min_value=-60,
                max_value=30,
                step=5,
                key=f"sim_adj_{source_id}_{c_code}",
            )

    sim = simulate_what_if_runway(
        df_out=df_out,
        cash_on_hand=float(cash_on_hand),
        monthly_revenue=float(monthly_rev),
        revenue_delta_pct=float(rev_delta),
        cat_adjustments_pct=adjustments_pct,
        months=6,
    )

    sav_m = sim["monthly_savings"]
    sav_cls = "pill-green" if sav_m >= 0 else "pill-red"
    cf_cls = "pill-green" if sim["opt_net_cf"] >= 0 else "pill-yellow"
    end_diff = sim["ending_cash_opt"] - sim["ending_cash_base"]
    end_cls = "pill-green" if end_diff >= 0 else "pill-red"

    sim_cards_html = (
        f'<div class="sim-kpi-grid">'
        f'<div class="sim-kpi" style="--c:#2563EB">'
        f'<div class="sim-kpi-lbl">Tổng chi mỗi tháng (Kịch bản mới)</div>'
        f'<div class="sim-kpi-val">{sim["optimized_cost"]/1e6:,.1f} tr đ</div>'
        f'<span class="sim-kpi-delta {sav_cls}">Tiết kiệm {sav_m/1e6:+,.1f} tr/tháng (6T: {sim["six_month_savings"]/1e6:+,.1f} tr)</span>'
        f"</div>"
        f'<div class="sim-kpi" style="--c:{"#10B981" if sim["opt_net_cf"] >= 0 else "#F59E0B"}">'
        f'<div class="sim-kpi-lbl">Chênh lệch Thu − Chi mỗi tháng</div>'
        f'<div class="sim-kpi-val">{sim["opt_net_cf"]/1e6:+,.1f} tr đ</div>'
        f'<span class="sim-kpi-delta {cf_cls}">Nếu giữ nguyên như cũ: {sim["base_net_cf"]/1e6:+,.1f} tr/tháng</span>'
        f"</div>"
        f'<div class="sim-kpi" style="--c:{"#10B981" if sim["opt_runway_num"] >= 12 else "#DC2626"}">'
        f'<div class="sim-kpi-lbl">Thời gian công ty đủ tiền trụ vững</div>'
        f'<div class="sim-kpi-val">{_html.escape(sim["opt_runway_label"])}</div>'
        f'<span class="sim-kpi-delta pill-blue">Nếu không cắt giảm: {_html.escape(sim["base_runway_label"])}</span>'
        f"</div>"
        f'<div class="sim-kpi" style="--c:{"#1B365D" if sim["ending_cash_opt"] >= 0 else "#DC2626"}">'
        f'<div class="sim-kpi-lbl">Tiền còn trong két sau 6 tháng</div>'
        f'<div class="sim-kpi-val">{sim["ending_cash_opt"]/1e6:,.1f} tr đ</div>'
        f'<span class="sim-kpi-delta {end_cls}">Giữ lại thêm {end_diff/1e6:+,.1f} tr so với cách tiêu cũ</span>'
        f"</div></div>"
    )
    st.markdown(sim_cards_html, unsafe_allow_html=True)

    ch_left, ch_right = st.columns([1.35, 1])
    with ch_left:
        st.markdown(
            '<div class="sec-h">Biểu đồ Số dư Tiền mặt 6 tháng tới (Triệu VNĐ)</div>'
            '<div class="sec-sub">Đường màu xanh càng nằm cao hơn đường nét đứt màu xám thì công ty càng giữ lại được nhiều tiền mặt.</div>',
            unsafe_allow_html=True,
        )
        tl_df = sim["df_timeline"]
        order_ky = ["Hiện tại"] + [f"Tháng +{m}" for m in range(1, 7)]
        line_base = alt.Chart(tl_df).encode(
            x=alt.X("Ky:N", sort=order_ky, title=None, axis=alt.Axis(labelAngle=0, labelFontSize=12.5)),
            y=alt.Y("Trieu_VND:Q", title="Tiền mặt còn lại (Triệu VNĐ)", axis=alt.Axis(labelFontSize=12.5, titleFontSize=13.5)),
            color=alt.Color(
                "Kich_Ban:N",
                scale=alt.Scale(
                    domain=["Kịch bản giữ nguyên", "Kịch bản tối ưu CFO"],
                    range=["#94A3B8", "#2563EB"],
                ),
                legend=alt.Legend(title=None, orient="top", labelFontSize=12.5, symbolSize=180),
            ),
        )
        lines = line_base.mark_line(strokeWidth=3.5).encode(
            strokeDash=alt.condition(
                alt.datum.Kich_Ban == "Kịch bản giữ nguyên",
                alt.value([6, 4]),
                alt.value([1, 0]),
            )
        )
        pts = line_base.mark_point(filled=True, size=90).encode(
            tooltip=[
                alt.Tooltip("Ky:N", title="Thời điểm"),
                alt.Tooltip("Kich_Ban:N", title="Kịch bản"),
                alt.Tooltip("So_Du_Tien_Mat:Q", title="Tiền mặt còn lại (đ)", format=",.0f"),
            ]
        )
        zero_rule = alt.Chart(pd.DataFrame({"y": [0]})).mark_rule(color="#DC2626", strokeDash=[5, 4], strokeWidth=2).encode(y="y:Q")
        st.altair_chart((lines + pts + zero_rule).properties(height=380), use_container_width=True)

    with ch_right:
        st.markdown('<div class="sec-h">Mức chi Trước &amp; Sau điều chỉnh</div><div class="sec-sub">So sánh 6 nhóm chi phí linh hoạt (Triệu VNĐ/tháng).</div>', unsafe_allow_html=True)
        bd_adj = sim["df_breakdown"][sim["df_breakdown"]["Ma_Nhom"].isin(ADJUSTABLE_CATS)].copy()
        bd_adj["Đang chi"] = bd_adj["Chi_Hien_Tai"] / 1e6
        bd_adj["Sau cắt giảm"] = bd_adj["Chi_Kich_Ban_Moi"] / 1e6
        bd_m = bd_adj.melt(id_vars=["Ten_Nhom"], value_vars=["Đang chi", "Sau cắt giảm"], var_name="Trạng thái", value_name="Triệu VNĐ")
        bd_chart = (
            alt.Chart(bd_m)
            .mark_bar(cornerRadiusEnd=4, height=14)
            .encode(
                y=alt.Y("Ten_Nhom:N", title=None, axis=alt.Axis(labelLimit=170, labelFontSize=12)),
                yOffset="Trạng thái:N",
                x=alt.X("Triệu VNĐ:Q", title="Triệu VNĐ / tháng", axis=alt.Axis(labelFontSize=12)),
                color=alt.Color(
                    "Trạng thái:N",
                    scale=alt.Scale(domain=["Đang chi", "Sau cắt giảm"], range=["#CBD5E1", "#1D4ED8"]),
                    legend=alt.Legend(title=None, orient="top", labelFontSize=12.5),
                ),
                tooltip=[alt.Tooltip("Ten_Nhom:N", title="Nhóm"), alt.Tooltip("Trạng thái:N"), alt.Tooltip("Triệu VNĐ:Q", format=",.2f")],
            )
            .properties(height=380)
        )
        st.altair_chart(bd_chart, use_container_width=True)

    with st.expander("Xem bảng số liệu chi tiết cả 10 nhóm trước và sau điều chỉnh", expanded=False):
        render_table(
            sim["df_breakdown"][["Ma_Nhom", "Ten_Nhom", "Loai_Chi_Phi", "Chi_Hien_Tai", "Dieu_Chinh_%", "Chi_Kich_Ban_Moi", "Tiet_Kiem_Thang"]],
            max_height=400,
        )

    st.markdown("---")
    st.markdown('<div class="sec-h">Nhờ AI Giám đốc Tài chính lập Kế hoạch Cắt giảm Hộ bạn</div>', unsafe_allow_html=True)
    st.markdown('<div class="sec-sub">Không biết nên cắt khoản nào cho hợp lý? Hãy nhập số tiền bạn muốn tiết kiệm mỗi tháng, AI sẽ chỉ rõ cắt ở đâu mà không ảnh hưởng lương nhân viên.</div>', unsafe_allow_html=True)
    adv_c1, adv_c2 = st.columns([1.2, 1], vertical_alignment="top")
    with adv_c1:
        target_cut = st.number_input(
            "Số tiền bạn muốn tiết kiệm thêm mỗi tháng (VNĐ)",
            min_value=2_000_000,
            value=max(5_000_000, min(35_000_000, int(round((total_actual * 0.1) / 1_000_000) * 1_000_000))) if total_actual > 0 else 20_000_000,
            step=5_000_000,
            key=f"target_cut_{source_id}",
        )
        st.caption(f"Mục tiêu tiết kiệm: **{int(target_cut):,.0f} đ/tháng** (= **{target_cut/1e6:,.1f} triệu VNĐ/tháng**)")
    with adv_c2:
        st.write("")
        if st.button("Nhờ Gemini AI lập phương án cắt giảm cụ thể", type="primary", use_container_width=True, key=f"btn_ai_cut_{source_id}"):
            with st.spinner("Gemini AI đang phân tích các khoản chi lố để lập kế hoạch..."):
                st.session_state[f"ai_cut_plan_{source_id}"] = ai_recommend_cost_cuts(
                    float(target_cut), df_out, df_b, structuring_alerts, API_KEY, model=GEMINI_MODEL
                )
    if st.session_state.get(f"ai_cut_plan_{source_id}"):
        with st.container(border=True):
            st.markdown(st.session_state[f"ai_cut_plan_{source_id}"])

# ===========================================================================
# TAB 5: SỔ CHI TIẾT GIAO DỊCH & XUẤT BÁO CÁO EXCEL 4 SHEET
# ===========================================================================
with tab5:
    st.markdown('<div class="sec-h">Sổ chi tiết toàn bộ giao dịch đã phân loại</div>', unsafe_allow_html=True)
    filter_opt = st.radio(
        "Bộ lọc nhanh",
        [
            f"Tất cả ({len(df_out)})",
            f"Chi phí thực tế ({len(valid_df)})",
            f"Khoản chi vọt cao ({anomaly_count})",
            f"Đã lọc loại trừ ({excluded_count})",
            f"Thiếu hóa đơn / Tiền phạt ({tax_info['risk_count']})",
            f"Đã khớp XML ({tax_info['xml_matched_count']})",
        ],
        horizontal=True,
        label_visibility="collapsed",
    )
    view = df_out.copy()
    if filter_opt.startswith("Chi phí thực tế"):
        view = view[~view["Is_Excluded"]]
    elif filter_opt.startswith("Khoản chi vọt cao"):
        view = view[view["Anomaly"]]
    elif filter_opt.startswith("Đã lọc loại trừ"):
        view = view[view["Is_Excluded"]]
    elif filter_opt.startswith("Thiếu hóa đơn"):
        view = view[view["Hop_Le_Thue"].str.startswith("Không (")]
    elif filter_opt.startswith("Đã khớp XML"):
        view = view[view["Hop_Le_Thue"].str.contains("XML", na=False)]

    st.caption(f"Đang hiển thị {len(view)} / {len(df_out)} dòng dữ liệu (Tất cả mã kỹ thuật đã được chuyển sang nhãn tiếng Việt dễ đọc)")
    render_table(view[["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Nguoi_Chi", "Ma_Nhom", "Confidence", "Layer_Xu_Ly", "Hop_Le_Thue", "Anomaly"]], max_height=520)

    st.markdown('<div class="sec-h">Tải Hồ sơ Báo cáo Quản trị &amp; Thuế về máy</div>', unsafe_allow_html=True)
    st.caption(
        "File Excel tải về đã được kẻ bảng, tô màu cảnh báo tự động gồm tối đa 4 Sheet chuyên biệt: "
        "(1) Tổng hợp Ngân sách, (2) Chi tiết Phân loại, (3) Danh mục Rủi ro Thuế TNDN 20% và (4) Cảnh báo Xé nhỏ Giao dịch."
    )
    is_final = review_count == 0
    tag = "Chinh_Thuc" if is_final else "Tam_Tinh"
    e1, e2 = st.columns(2)
    with e1:
        st.download_button(
            f"Tải Báo cáo Excel Đầy đủ 4 Sheet ({'Bản chốt sổ chính thức' if is_final else 'Bản tạm tính'})",
            data=export_formatted_excel(df_out, df_b, tax_info=tax_info, structuring_alerts=structuring_alerts),
            file_name=f"ExpenseGuard_{tag}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    with e2:
        st.download_button(
            "Tải Dữ liệu thô CSV (Chuẩn tiếng Việt UTF-8)",
            data=export_utf8_csv(df_out),
            file_name=f"ExpenseGuard_{tag}.csv",
            mime="text/csv",
            use_container_width=True,
        )

# ---------------------------------------------------------------------------
# Chatbot AI CFO góc dưới phải (Gọn gàng, không bị cắt tiêu đề, không đè chữ tiếng Anh)
# ---------------------------------------------------------------------------
extra_ai_ctx = json.dumps(
    {
        "diem_an_toan_thue": tax_info["tax_score"],
        "tong_chi_phi_rui_ro_thue": tax_info["total_risk_vnd"],
        "thue_tndn_20_nguy_co_mat": tax_info["cit_loss_risk_vnd"],
        "thue_cuu_duoc_neu_doi_du_hd": tax_info["recoverable_cit_vnd"],
        "nhan_su_no_hoa_don": [
            {"nguoi_chi": c["Nguoi_Chi"], "phong_ban": c["Phong_Ban"], "so_hd_thieu": c["So_Khoan_Thieu"], "tong_tien": c["Tong_Tien_Thieu"]}
            for c in tax_info["chasers"]
        ],
        "nghi_van_xe_nho_lach_han_muc": [
            {"nguoi_chi": a["Nguoi_Chi"], "nhom": a["Ten_Nhom"], "so_lenh": a["So_Giao_Dich_Nho"], "tong_cong_don": a["Tong_Cong_Don"], "ma_gd": a["Danh_Sach_GD"]}
            for a in structuring_alerts
        ],
    },
    ensure_ascii=False,
)

with st.container(key="fab_chat"):
    with st.popover("●  Hỏi AI CFO"):
        st.markdown("**Trợ lý AI Giám đốc Tài chính**")
        st.caption(f"Đang trả lời theo số liệu của: {active_rep['title']}")
        history = get_chat_messages(user_id, active_rid)
        chat_box = st.container(height=265)
        with st.form("chat_form", clear_on_submit=True):
            q = st.text_input("Đặt câu hỏi", placeholder="Hỏi bất kỳ điều gì về chi phí, thuế, hóa đơn...", label_visibility="collapsed")
            sent = st.form_submit_button("Gửi câu hỏi cho AI", type="primary", use_container_width=True)
        if sent and q.strip():
            append_chat_message(user_id, active_rid, "user", q.strip())
            with chat_box:
                with st.spinner("Đang đối chiếu sổ sách..."):
                    ans = ask_cfo_copilot(
                        q.strip(), df_out, df_b, API_KEY, model=GEMINI_MODEL, extra_context=extra_ai_ctx
                    )
                    append_chat_message(user_id, active_rid, "assistant", ans)
            history = get_chat_messages(user_id, active_rid)
        with chat_box:
            if not history:
                st.chat_message("assistant").markdown(
                    "Xin chào! Bạn cứ hỏi tự nhiên bằng tiếng Việt nhé, ví dụ:\n"
                    "- *Nhóm nào đang tiêu vượt ngân sách?*\n"
                    "- *Công ty có nguy cơ mất bao nhiêu tiền thuế và ai đang nợ hóa đơn?*\n"
                    "- *Có ai đang chia nhỏ lệnh chuyển khoản để né duyệt không?*"
                )
            for role, msg in history:
                st.chat_message(role).markdown(msg)

# Chỉ bật Spotlight Tour khi người dùng chủ động bấm từ nút Cẩm nang (không ép tối màn hình khi mới vào)
if st.session_state.get("tour_active", False):
    inject_spotlight_tour(st.session_state.get("tour_seq", 1))
    st.session_state["tour_active"] = False

# ---------------------------------------------------------------------------
# Full-bleed Footer sát 2 mép màn hình
# ---------------------------------------------------------------------------
st.markdown(
    f'<div class="eg-footer-full"><div class="ft-grid">'
    f'<div><div class="ft-brand">ExpenseGuard</div>'
    f'<div class="ft-line">Hệ thống phân tích chi phí, lá chắn thuế TNDN và giả lập dòng tiền ứng dụng AI cho doanh nghiệp SME.</div>'
    f'<div class="ft-line">Phiên bản 2.1 UX Edition · Hybrid Rule Engine + {GEMINI_MODEL}</div></div>'
    f'<div><div class="ft-title">Thông tin tác giả R&amp;D</div>'
    f'<div class="ft-line"><b>{_html.escape(FOOTER_CONTACT["name"])}</b> – {_html.escape(FOOTER_CONTACT["role"])}</div>'
    f'<div class="ft-line">Điện thoại: <a href="tel:{FOOTER_CONTACT["phone"]}">{FOOTER_CONTACT["phone"]}</a></div>'
    f'<div class="ft-line">Email: <a href="mailto:{FOOTER_CONTACT["email"]}">{FOOTER_CONTACT["email"]}</a></div></div>'
    f'<div><div class="ft-title">Đơn vị công tác</div>'
    f'<div class="ft-line"><b>{_html.escape(FOOTER_CONTACT["org"])}</b></div>'
    f'<div class="ft-line">Chương trình R&amp;D năng lực Giảng viên CNTT</div>'
    f'<div class="ft-line">Lĩnh vực: Tài chính – Kế toán</div></div>'
    f'</div><div class="ft-bottom"><span>© 2026 ExpenseGuard · {_html.escape(FOOTER_CONTACT["org"])}</span>'
    f'<span>Dữ liệu mẫu phục vụ kiểm thử &amp; trình diễn sản phẩm</span></div></div>',
    unsafe_allow_html=True,
)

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
    "Rikkei Education",
    "Rikkeisoft",
    "Doanh nghiệp SME",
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

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_DATA = os.path.join(BASE_DIR, "data", "chi_phi_mau.xlsx")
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
# CSS toàn cục – Chuẩn B2B SaaS
# ---------------------------------------------------------------------------
st.markdown(
    """
<style>
.stApp { background-color: #F4F6FA !important; }
.stApp, .stApp p, .stApp li, .stApp label, .stApp span { font-size: 15.5px; color: #1E293B; }
.block-container { max-width: 100% !important; padding: 2.8rem 2rem 0 2rem !important; }
.stAppDeployButton, #MainMenu, footer { display: none !important; }
[data-testid="stSidebar"] { background-color: #FFFFFF !important; border-right: 1px solid #E2E8F0; }

/* Xóa sạch màu đỏ mặc định của Streamlit, đồng bộ Xanh Dương Doanh Nghiệp */
button[kind="primary"], [data-testid="stBaseButton-primary"] {
    background-color: #2563EB !important; border-color: #2563EB !important; color: #FFFFFF !important;
}
button[kind="primary"] p, [data-testid="stBaseButton-primary"] p { color: #FFFFFF !important; font-weight: 600 !important; }
button[kind="primary"]:hover, [data-testid="stBaseButton-primary"]:hover {
    background-color: #1D4ED8 !important; border-color: #1D4ED8 !important;
}
[data-baseweb="tab-highlight"] { background-color: #2563EB !important; height: 3px !important; }
.stTabs [aria-selected="true"], .stTabs [aria-selected="true"] * { color: #FFFFFF !important; }

/* Header */
.eg-title { font-size: 1.85rem; font-weight: 800; color: #0F172A; letter-spacing: -0.4px; margin: 0; line-height: 1.2; }
.eg-subtitle { font-size: 0.92rem; color: #64748B; margin-top: 3px; }

/* Header Pill Cluster (cao 44px, đồng đều, hiện đại) */
.st-key-hdr_report button, .st-key-hdr_tour button, .st-key-hdr_gear button, .st-key-hdr_profile button {
    height: 44px; border-radius: 999px !important; padding: 0 16px !important;
    box-shadow: 0 2px 6px rgba(15, 23, 42, 0.06); transition: all .15s ease;
}
.st-key-hdr_report button { background: #1B365D !important; border: 1px solid #1B365D !important; }
.st-key-hdr_report button p { color: #FFFFFF !important; font-weight: 600 !important; font-size: 0.94rem !important; }
.st-key-hdr_report button:hover { background: #132847 !important; }

.st-key-hdr_tour button, .st-key-hdr_gear button {
    background: #FFFFFF !important; border: 1.5px solid #CBD5E1 !important;
}
.st-key-hdr_tour button p, .st-key-hdr_gear button p { color: #1B365D !important; font-weight: 600 !important; font-size: 0.94rem !important; }
.st-key-hdr_tour button:hover, .st-key-hdr_gear button:hover { border-color: #2563EB !important; background: #EFF6FF !important; }

.st-key-hdr_profile button {
    background: #2563EB !important; border: 1px solid #2563EB !important;
}
.st-key-hdr_profile button p { color: #FFFFFF !important; font-weight: 700 !important; font-size: 0.94rem !important; }
.st-key-hdr_profile button:hover { background: #1D4ED8 !important; }

.eg-avatar-img { width: 64px; height: 64px; border-radius: 50%; object-fit: cover; border: 2.5px solid #2563EB; }
.eg-avatar-init {
    width: 64px; height: 64px; border-radius: 50%; background: #1B365D; color: #FFFFFF;
    display: flex; align-items: center; justify-content: center; font-size: 1.6rem; font-weight: 800;
}

/* Auth Card */
.auth-wrap { max-width: 460px; margin: 40px auto 20px auto; background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 16px; padding: 28px 32px; box-shadow: 0 10px 30px rgba(15,23,42,0.06); }
.auth-brand { font-size: 1.7rem; font-weight: 800; color: #0F172A; text-align: center; }
.auth-sub { font-size: 0.95rem; color: #64748B; text-align: center; margin-bottom: 18px; }

/* KPI Grid – 5 thẻ bằng nhau */
.kpi-grid { display: grid; grid-template-columns: repeat(5, minmax(0, 1fr)); gap: 15px; margin: 14px 0 16px 0; }
@media (max-width: 1180px) { .kpi-grid { grid-template-columns: repeat(3, minmax(0, 1fr)); } }
.kpi-card {
    position: relative; overflow: hidden; height: 154px; background: #FFFFFF;
    border: 1px solid #E2E8F0; border-top: 4px solid var(--accent); border-radius: 12px;
    padding: 15px 17px; box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04); cursor: help;
    transition: transform .15s ease, box-shadow .15s ease;
}
.kpi-card:hover { transform: translateY(-2px); box-shadow: 0 8px 20px rgba(15, 23, 42, 0.08); }
.kpi-label { font-size: 0.84rem; font-weight: 700; color: #475569; text-transform: uppercase; letter-spacing: 0.45px; }
.kpi-value { font-size: 1.7rem; font-weight: 800; color: #0F172A; margin-top: 8px; line-height: 1.15; white-space: nowrap; }
.kpi-sub {
    display: inline-block; margin-top: 10px; padding: 3px 10px; border-radius: 6px;
    font-size: 0.83rem; font-weight: 600; background: var(--soft); color: var(--accent);
}
.kpi-hint { position: absolute; bottom: 9px; right: 14px; font-size: 0.77rem; color: #94A3B8; }
.kpi-tip {
    position: absolute; inset: 0; background: var(--accent); color: #FFFFFF;
    padding: 15px 17px; font-size: 0.9rem; line-height: 1.45; opacity: 0;
    transition: opacity .2s ease; display: flex; flex-direction: column; justify-content: center;
}
.kpi-tip b { font-size: 0.95rem; margin-bottom: 5px; color: #FFFFFF; }
.kpi-card:hover .kpi-tip { opacity: 1; }

/* Status Banner */
.eg-banner {
    display: flex; justify-content: space-between; align-items: center;
    padding: 12px 18px; border-radius: 10px; margin-bottom: 16px;
    font-size: 0.95rem; border: 1px solid;
}
.eg-banner.warn { background: #FFFBEB; border-color: #FCD34D; color: #78350F; }
.eg-banner.ok { background: #ECFDF5; border-color: #6EE7B7; color: #065F46; }
.eg-dot { display: inline-block; width: 9px; height: 9px; border-radius: 50%; margin-right: 10px; }
.eg-banner.warn .eg-dot { background: #D97706; }
.eg-banner.ok .eg-dot { background: #10B981; }

/* Tabs */
.stTabs [data-baseweb="tab-list"] { gap: 4px; background: #FFFFFF; padding: 6px 8px 0 8px; border-radius: 12px 12px 0 0; border: 1px solid #E2E8F0; border-bottom: none; }
.stTabs [data-baseweb="tab"] { padding: 10px 20px; border-radius: 8px 8px 0 0; background: transparent; }
.stTabs [aria-selected="true"] { background: #1B365D !important; }
.stTabs [aria-selected="true"] p { color: #FFFFFF !important; }
.stTabs [data-baseweb="tab"] p { font-size: 0.98rem !important; font-weight: 600 !important; color: #334155 !important; }
.stTabs [data-baseweb="tab-panel"] {
    background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 0 0 12px 12px;
    padding: 20px 24px 24px 24px; box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
}
.sec-h { font-size: 1.16rem; font-weight: 700; color: #0F172A; margin: 6px 0 2px 0; }
.sec-sub { font-size: 0.9rem; color: #64748B; margin-bottom: 12px; }

/* Tables */
.eg-table-wrap { overflow: auto; border: 1px solid #E2E8F0; border-radius: 10px; margin-bottom: 14px; }
.eg-table { width: 100%; border-collapse: collapse; font-size: 0.93rem; }
.eg-table th {
    position: sticky; top: 0; z-index: 1; background: #1B365D; color: #FFFFFF;
    font-weight: 600; padding: 11px 12px; text-align: center; vertical-align: middle; white-space: nowrap;
}
.eg-table td {
    padding: 10px 12px; text-align: center; vertical-align: middle;
    border-bottom: 1px solid #EEF2F7; color: #1E293B;
}
.eg-table tr:nth-child(even) td { background: #F8FAFC; }
.eg-table tr:hover td { background: #EFF6FF; }
.eg-table td.txt { max-width: 380px; }
.pill { display: inline-block; padding: 3px 10px; border-radius: 6px; font-size: 0.82rem; font-weight: 600; white-space: nowrap; }
.pill-red { background: #FEE2E2; color: #B91C1C; }
.pill-yellow { background: #FEF3C7; color: #92400E; }
.pill-green { background: #DCFCE7; color: #166534; }
.pill-grey { background: #F1F5F9; color: #475569; }
.pill-blue { background: #DBEAFE; color: #1E40AF; }
.muted { color: #94A3B8; }

/* Review item */
.rv-title { font-weight: 700; color: #0F172A; font-size: 1rem; }
.rv-amt { font-weight: 800; color: #1B365D; }
.rv-desc { color: #334155; margin: 4px 0; }
.rv-reason { color: #64748B; font-size: 0.88rem; }

/* Floating Chatbot */
.st-key-fab_chat { position: fixed; right: 24px; bottom: 24px; z-index: 1000; width: auto !important; }
.st-key-fab_chat button {
    height: 50px; padding: 0 22px; border-radius: 999px;
    background: linear-gradient(135deg, #1B365D 0%, #2563EB 100%);
    color: #FFFFFF !important; border: none;
    box-shadow: 0 10px 26px rgba(27, 54, 93, 0.35);
}
.st-key-fab_chat button p { color: #FFFFFF !important; font-size: 0.96rem !important; font-weight: 700 !important; }
[data-testid="stPopoverBody"] { min-width: 400px; max-width: 460px; }

/* Full-bleed Footer */
.eg-footer-full {
    margin: 42px -2rem 0 -2rem;
    background: #0F172A;
    color: #CBD5E1;
    padding: 26px 3rem 16px 3rem;
    border-top: 3px solid #2563EB;
}
.ft-grid { display: grid; grid-template-columns: 1.5fr 1.1fr 1fr; gap: 28px; }
.ft-brand { font-size: 1.2rem; font-weight: 800; color: #FFFFFF; margin-bottom: 6px; }
.ft-title { font-size: 0.82rem; font-weight: 700; color: #94A3B8; text-transform: uppercase; letter-spacing: 0.8px; margin-bottom: 8px; }
.ft-line { margin: 4px 0; font-size: 0.92rem; color: #CBD5E1; }
.ft-line a { color: #93C5FD; text-decoration: none; }
.ft-bottom {
    border-top: 1px solid #1E293B; margin-top: 18px; padding-top: 10px;
    display: flex; justify-content: space-between; font-size: 0.83rem; color: #64748B;
}
</style>
""",
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Helpers: Bảng HTML căn giữa & Spotlight Tour
# ---------------------------------------------------------------------------
LABELS = {
    "Ngay": "Ngày", "Ma_GD": "Mã GD", "So_Tien": "Số tiền (đ)", "Noi_Dung_CK": "Nội dung chuyển khoản",
    "Ma_Nhom": "Mã nhóm", "Ten_Nhom": "Nhóm chi phí", "Confidence": "Độ tin cậy", "Layer_Xu_Ly": "Lớp xử lý",
    "Hop_Le_Thue": "Hợp lệ thuế", "Anomaly": "Bất thường", "Ly_Do_Anomaly": "Lý do bất thường",
    "Phong_Ban": "Phòng ban", "Han_Muc_VND": "Hạn mức (đ)", "Thuc_Chi": "Thực chi (đ)",
    "Chenh_Lech": "Chênh lệch (đ)", "Ty_Le_%": "Tỷ lệ dùng", "Canh_Bao": "Trạng thái", "Ly_Do": "Lý do AI",
}
MONEY_COLS = {"So_Tien", "Han_Muc_VND", "Thuc_Chi", "Chenh_Lech"}
TEXT_COLS = {"Noi_Dung_CK", "Ly_Do", "Ly_Do_Anomaly"}


def _cell(col, v):
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return '<span class="muted">–</span>'
    if col in MONEY_COLS:
        return f"{float(v):,.0f}"
    if col == "Ty_Le_%":
        return f"{float(v):.1f}%"
    if col == "Confidence":
        c = float(v)
        cls = "pill-green" if c >= 0.85 else ("pill-yellow" if c >= 0.6 else "pill-red")
        return f'<span class="pill {cls}">{c:.0%}</span>'
    if col == "Anomaly":
        return '<span class="pill pill-red">Bất thường</span>' if bool(v) else '<span class="muted">–</span>'
    if col == "Canh_Bao":
        s = str(v)
        cls = "pill-red" if s.startswith("Đỏ") else "pill-yellow" if s.startswith("Vàng") else "pill-green" if s.startswith("Xanh") else "pill-grey"
        return f'<span class="pill {cls}">{_html.escape(s)}</span>'
    if col == "Hop_Le_Thue":
        s = str(v)
        cls = "pill-green" if s == "Hợp lệ" else ("pill-red" if s.startswith("Không (") else "pill-grey")
        return f'<span class="pill {cls}">{_html.escape(s)}</span>'
    if col == "Ma_Nhom":
        s = str(v)
        cls = "pill-grey" if s.startswith("EXCLUDED") else "pill-blue"
        return f'<span class="pill {cls}">{_html.escape(s)}</span>'
    if isinstance(v, pd.Timestamp):
        return v.strftime("%Y-%m-%d")
    return _html.escape(str(v))


def render_table(df: pd.DataFrame, max_height: int = 460):
    if df is None or df.empty:
        st.info("Không có dữ liệu để hiển thị.")
        return
    head = "".join(f"<th>{_html.escape(LABELS.get(c, c))}</th>" for c in df.columns)
    rows_html = []
    for _, row in df.iterrows():
        tds = "".join(f'<td class="{"txt" if c in TEXT_COLS else ""}">{_cell(c, row[c])}</td>' for c in df.columns)
        rows_html.append(f"<tr>{tds}</tr>")
    tbl = f'<table class="eg-table"><thead><tr>{head}</tr></thead><tbody>{"".join(rows_html)}</tbody></table>'
    st.markdown(f'<div class="eg-table-wrap" style="max-height:{max_height}px">{tbl}</div>', unsafe_allow_html=True)


def inject_spotlight_tour(trigger_id: int):
    js = f"""
    <script>
    (function() {{
        const doc = window.parent.document;
        const old = doc.getElementById('eg-tour-root');
        if (old) old.remove();

        const steps = [
            {{
                sel: '[data-testid="stSidebar"]',
                title: 'Lịch sử báo cáo & Tạo phân tích mới (1/6)',
                desc: 'Quản lý toàn bộ các kỳ báo cáo đã lưu của tài khoản và bấm "+ Phân tích file mới" để tải lên Excel, CSV, PDF hoặc ảnh hóa đơn.'
            }},
            {{
                sel: '.kpi-grid',
                title: 'Chỉ số KPI tổng quan (2/6)',
                desc: 'Theo dõi Tổng thực chi, Tổng ngân sách, Giao dịch cần duyệt, Chi bất thường và Dòng đã loại trừ. Rê chuột vào từng thẻ để xem giải thích.'
            }},
            {{
                sel: '[data-testid="stExpander"]',
                title: 'Thiết lập & Phân bổ ngân sách (3/6)',
                desc: 'Nhập 1 con số tổng ngân sách để tự chia theo tỷ lệ SME, nhờ Gemini AI gợi ý hạn mức từ dữ liệu chi, hoặc chỉnh trực tiếp từng nhóm.'
            }},
            {{
                sel: '.stTabs [data-baseweb="tab-list"]',
                title: 'Không gian làm việc chính (4/6)',
                desc: 'Chuyển đổi giữa Dashboard biểu đồ, Kế toán kiểm duyệt (Human-in-the-loop) và Chi tiết / Xuất báo cáo Excel, CSV.'
            }},
            {{
                sel: '.st-key-hdr_gear',
                title: 'Cài đặt hệ thống & Hồ sơ tài khoản (5/6)',
                desc: 'Nút bánh răng dùng chỉnh ngưỡng kiểm soát AI và quy tắc đã học; nút Avatar bên cạnh dùng xem/cập nhật hồ sơ và đăng xuất.'
            }},
            {{
                sel: '.st-key-fab_chat',
                title: 'Trợ lý Chatbot AI CFO (6/6)',
                desc: 'Hỏi đáp tiếng Việt trực tiếp trên số liệu hiện tại. Mọi cuộc trò chuyện đều được lưu theo từng tài khoản và kỳ báo cáo.'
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
                position: fixed; width: 370px; max-width: 92vw; background: #FFFFFF; color: #0F172A;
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
            if (el) {{
                el.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
                setTimeout(() => {{
                    const r = el.getBoundingClientRect();
                    const vw = window.parent.innerWidth;
                    const vh = window.parent.innerHeight;
                    const pad = 6;
                    ring.style.left = Math.max(4, r.left - pad) + 'px';
                    ring.style.top = Math.max(4, r.top - pad) + 'px';
                    ring.style.width = Math.min(vw - 8, r.width + pad * 2) + 'px';
                    ring.style.height = Math.min(vh - 8, r.height + pad * 2) + 'px';

                    const pw = 370, ph = 190;
                    let top = r.bottom + 14;
                    let left = r.left;
                    // If element is tall (like sidebar), place popover to its right
                    if (r.height > vh * 0.65 && r.right + pw + 24 < vw) {{
                        left = r.right + 16;
                        top = Math.max(24, Math.min(vh - ph - 24, 120));
                    }} else {{
                        if (top + ph > vh - 16) top = r.top - ph - 14;
                        if (top < 16) top = Math.max(16, Math.min(vh - ph - 16, r.top));
                        if (left + pw > vw - 16) left = vw - pw - 18;
                        if (left < 16) left = 16;
                    }}
                    pop.style.top = top + 'px';
                    pop.style.left = left + 'px';
                }}, 200);
            }} else {{
                ring.style.width = '0px'; ring.style.height = '0px';
                pop.style.top = '30%'; pop.style.left = 'calc(50% - 185px)';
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
# Màn hình Đăng nhập / Đăng ký (khi chưa đăng nhập)
# ---------------------------------------------------------------------------
def render_auth_screen():
    st.markdown("<style>[data-testid='stSidebar'], [data-testid='collapsedControl'] { display: none !important; }</style>", unsafe_allow_html=True)
    _, mid, _ = st.columns([1, 1.25, 1])
    with mid:
        st.markdown(
            '<div class="auth-brand">ExpenseGuard</div>'
            '<div class="auth-sub">Hệ thống Phân tích Chi phí &amp; Kiểm soát Ngân sách Doanh nghiệp SME</div>',
            unsafe_allow_html=True,
        )
        db_mode = "Supabase PostgreSQL (Online)" if is_online_db() else "SQLite Local (sẵn sàng kết nối Supabase)"
        st.caption(f"Trạng thái lưu trữ: {db_mode}")

        t_login, t_reg = st.tabs(["Đăng nhập", "Đăng ký tài khoản"])
        with t_login:
            with st.form("login_form"):
                em = st.text_input("Email", placeholder="laitrunglamjr@gmail.com")
                pw = st.text_input("Mật khẩu", type="password", placeholder="Nhập mật khẩu")
                ok = st.form_submit_button("Đăng nhập", type="primary", use_container_width=True)
            if ok:
                success, msg, user = authenticate_user(em, pw)
                if success and user:
                    st.session_state["user"] = user
                    st.rerun()
                else:
                    st.error(msg)

            st.markdown("---")
            if st.button("Dùng thử nhanh (Tài khoản Demo – Lại Trung Lâm)", use_container_width=True):
                success, _, user = authenticate_user("laitrunglamjr@gmail.com", "123456")
                if success and user:
                    st.session_state["user"] = user
                    st.rerun()

        with t_reg:
            pending = st.session_state.get("pending_reg")
            if not pending:
                r_name = st.text_input("Họ và tên", placeholder="Nguyễn Văn A", key="reg_name")
                r_email = st.text_input("Email (dùng để nhận mã OTP)", placeholder="email@gmail.com", key="reg_email")
                r_pw = st.text_input("Mật khẩu (tối thiểu 6 ký tự)", type="password", key="reg_pw")
                r_org = select_with_custom("Đơn vị / Công ty", ORG_PRESETS, "Rikkei Education", "reg_org")
                r_role = select_with_custom("Chức vụ", ROLE_PRESETS, "Giảng viên CNTT", "reg_role")
                r_phone = st.text_input("Số điện thoại", placeholder="09xxxxxxxx", key="reg_phone")

                if st.button("Gửi mã OTP xác thực", type="primary", use_container_width=True):
                    em_clean = r_email.strip().lower()
                    if not r_name.strip():
                        st.error("Vui lòng nhập họ và tên.")
                    elif not em_clean or "@" not in em_clean:
                        st.error("Email không hợp lệ.")
                    elif len(r_pw) < 6:
                        st.error("Mật khẩu cần tối thiểu 6 ký tự.")
                    elif get_user_by_email(em_clean):
                        st.error("Email này đã tồn tại trong hệ thống. Vui lòng dùng email khác hoặc đăng nhập.")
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
                        f"Chế độ OTP mô phỏng (chưa cấu hình SMTP_EMAIL/SMTP_APP_PASSWORD trong .env): "
                        f"Mã OTP xác thực của **{pending['email']}** là **{pending['otp']}**"
                    )
                otp_in = st.text_input("Nhập mã OTP 6 số", max_chars=6, placeholder="123456")
                c_v1, c_v2 = st.columns(2)
                with c_v1:
                    if st.button("Xác nhận tạo tài khoản", type="primary", use_container_width=True):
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
                                    f"Đăng ký thành công tài khoản {pending['email']}! "
                                    "Vui lòng chuyển sang tab Đăng nhập để sử dụng."
                                )
                                st.rerun()
                            else:
                                st.error(msg_reg)
                with c_v2:
                    if st.button("Nhập lại thông tin", use_container_width=True):
                        st.session_state.pop("pending_reg", None)
                        st.rerun()

            if st.session_state.get("reg_success_msg"):
                st.success(st.session_state.pop("reg_success_msg"))


if "user" not in st.session_state or not st.session_state["user"]:
    render_auth_screen()
    st.stop()

user = st.session_state["user"]
user_id = int(user["id"])

# Ensure user has at least 1 starter sample report on first login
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

if "active_report_id" not in st.session_state or not any(r["id"] == st.session_state["active_report_id"] for r in reports_list):
    st.session_state["active_report_id"] = reports_list[0]["id"] if reports_list else None

# Settings defaults in session_state
st.session_state.setdefault("conf_thresh", 0.85)
st.session_state.setdefault("high_val", 10_000_000)

# ---------------------------------------------------------------------------
# Sidebar trái: Lịch sử báo cáo & Nút tạo phân tích mới
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### Lịch sử phân tích")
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
                if len(reports_list) > 1 and st.button("×", key=f"del_rep_{rep['id']}", help="Xóa báo cáo này"):
                    delete_report(rep["id"], user_id)
                    if st.session_state.get("active_report_id") == rep["id"]:
                        st.session_state["active_report_id"] = None
                    st.rerun()
            st.caption(f"{rep['status']} · {rep['updated_at'][:16]}")

    st.markdown("---")
    st.caption(f"Lưu trữ: {'Supabase Online' if is_online_db() else 'SQLite Local'}")

# ---------------------------------------------------------------------------
# Header góc trên phải: Cụm nút pill lớn (44px) – Báo cáo AI | Hướng dẫn | Cài đặt ⚙ | Hồ sơ
# ---------------------------------------------------------------------------
short_name = (user.get("full_name") or user.get("email") or "User").strip().split()[-1]
avatar_char = short_name[0].upper()
h_left, h_rep, h_tour, h_gear, h_prof = st.columns([3.3, 1.15, 0.95, 1.0, 1.05], vertical_alignment="center")

with h_left:
    st.markdown('<div class="eg-title">ExpenseGuard</div>', unsafe_allow_html=True)
    subtitle_slot = st.empty()

with h_rep:
    report_slot = st.empty()

with h_tour:
    if st.button("Hướng dẫn", key="hdr_tour", use_container_width=True):
        st.session_state["tour_seq"] = st.session_state.get("tour_seq", 0) + 1
        st.session_state["tour_active"] = True

with h_gear:
    with st.container(key="hdr_gear"):
        with st.popover("Cài đặt ⚙", use_container_width=True):
            st.markdown("#### Cài đặt hệ thống")
            if API_KEY:
                st.success(f"Gemini AI ({GEMINI_MODEL}) đã kết nối")
            else:
                st.error("Chưa có GEMINI_API_KEY")
            st.session_state["conf_thresh"] = st.slider(
                "Độ tin cậy tối thiểu để AI tự duyệt", 0.50, 0.95, float(st.session_state["conf_thresh"]), 0.05
            )
            st.session_state["high_val"] = st.number_input(
                "Giá trị lớn bắt buộc duyệt (VNĐ)", value=int(st.session_state["high_val"]), step=1_000_000
            )
            st.markdown("---")
            user_rules = get_user_rules(user_id)
            st.markdown(f"**Quy tắc AI đã học ({len(user_rules)})**")
            if user_rules:
                st.json(user_rules)
                if st.button("Xóa toàn bộ quy tắc đã học", use_container_width=True):
                    clear_user_rules(user_id)
                    st.rerun()
            else:
                st.caption("Chưa có quy tắc tùy chỉnh nào.")

with h_prof:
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

            av_upload = st.file_uploader("Chọn ảnh đại diện (.png, .jpg)", type=["png", "jpg", "jpeg"], key="av_up")
            p_name = st.text_input("Họ và tên", value=user.get("full_name", ""), key="prof_name")
            p_role = select_with_custom("Chức vụ", ROLE_PRESETS, user.get("role", ""), "prof_role")
            p_org = select_with_custom("Đơn vị", ORG_PRESETS, user.get("org", ""), "prof_org")
            p_phone = st.text_input("Số điện thoại", value=user.get("phone", ""), key="prof_phone")
            if st.button("Lưu hồ sơ", type="primary", use_container_width=True, key="save_prof_btn"):
                new_av = image_to_avatar_b64(av_upload.getvalue()) if av_upload is not None else None
                updated_u = update_user_profile(user_id, p_name, p_role, p_org, p_phone, avatar_b64=new_av)
                if updated_u:
                    st.session_state["user"] = updated_u
                    st.success("Đã cập nhật hồ sơ!")
                    st.rerun()
            st.markdown("---")
            if st.button("Đăng xuất", use_container_width=True, key="logout_btn"):
                for k in ["user", "active_report_id", "show_upload_panel", "cfo_summary", "tour_auto_init"]:
                    st.session_state.pop(k, None)
                st.rerun()

conf_thresh = float(st.session_state["conf_thresh"])
high_val = int(st.session_state["high_val"])

# ---------------------------------------------------------------------------
# Vùng Upload phân tích file mới (khi bấm "+ Phân tích file mới" ở Sidebar)
# ---------------------------------------------------------------------------
if st.session_state.get("show_upload_panel", False):
    st.markdown('<div class="sec-h">Tạo phân tích chi phí mới</div>', unsafe_allow_html=True)
    new_title = st.text_input("Tên kỳ báo cáo", placeholder="VD: Chi phí tháng 12/2026 – F&B")
    up_file = st.file_uploader(
        "Chọn file dữ liệu (Excel .xlsx, CSV, bảng kê PDF hoặc Ảnh chụp hóa đơn)",
        type=["xlsx", "csv", "pdf", "png", "jpg", "jpeg"],
    )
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
                st.error("Không trích xuất được giao dịch từ file PDF này.")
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
            c_img, c_frm = st.columns([1, 1.2])
            with c_img:
                st.image(raw, caption=up_file.name, use_container_width=True)
            mime = "image/png" if fname.endswith(".png") else "image/jpeg"
            with st.spinner("Gemini Vision đang đọc ảnh hóa đơn..."):
                ocr = extract_receipt_with_gemini(raw, mime, API_KEY, model=GEMINI_MODEL) if API_KEY else None
            with c_frm:
                with st.form("img_save_form"):
                    r_date = st.text_input("Ngày hóa đơn", value=str(ocr.get("ngay", "2026-12-04")) if ocr else "2026-12-04")
                    r_amt = st.number_input("Số tiền (VNĐ)", value=int(ocr.get("so_tien", 0) or 0) if ocr else 0, step=50_000)
                    r_desc = st.text_input("Nội dung chi", value=str(ocr.get("noi_dung", "")) if ocr else "")
                    r_inv = st.selectbox("Có hóa đơn hợp lệ?", ["Có", "Không"])
                    if st.form_submit_button("Lưu & Phân tích hóa đơn", type="primary"):
                        d_tx = pd.DataFrame([{"Ngay": r_date, "Ma_GD": "IMG001", "So_Tien": r_amt, "Noi_Dung_CK": r_desc, "Nguoi_Chi": user["full_name"], "Phong_Ban": "Kinh doanh", "Co_Hoa_Don": r_inv}])
                        d_b = pd.read_excel(DEFAULT_DATA, sheet_name="Ngan_Sach")
                        d_b["Han_Muc_VND"] = 0
                        rid = save_report(user_id, title_use, up_file.name, float(r_amt), 0.0, "Tạm tính", d_tx.to_dict("records"), d_b.to_dict("records"), {})
                        st.session_state["active_report_id"] = rid
                        st.session_state["show_upload_panel"] = False
                        st.rerun()
    if st.button("Hủy, quay lại báo cáo hiện tại"):
        st.session_state["show_upload_panel"] = False
        st.rerun()
    st.stop()

# ---------------------------------------------------------------------------
# Tải báo cáo đang chọn từ Database
# ---------------------------------------------------------------------------
active_rid = st.session_state.get("active_report_id")
active_rep = get_report(active_rid, user_id) if active_rid else None
if not active_rep:
    st.warning("Chưa có báo cáo nào. Bấm '+ Phân tích file mới' ở thanh bên trái.")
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

valid_df = df_out[~df_out["Is_Excluded"]]
total_actual = float(valid_df["So_Tien"].sum())
total_budget = float(df_b["Han_Muc_VND"].sum())
pct_total = (total_actual / total_budget * 100) if total_budget else 0
review_count = int(df_out["Can_Nguoi_Duyet"].sum())
anomaly_count = int(df_out["Anomaly"].sum())
excluded_count = int(df_out["Is_Excluded"].sum())

subtitle_slot.markdown(
    f'<div class="eg-subtitle">Báo cáo: <b>{_html.escape(active_rep["title"])}</b> · {len(df_tx)} giao dịch · {GEMINI_MODEL}</div>',
    unsafe_allow_html=True,
)
with report_slot.container(key="hdr_report"):
    with st.popover("Báo cáo nhanh AI", use_container_width=True):
        st.markdown("#### Nhận xét điều hành cho Giám đốc")
        st.caption("Gemini AI tổng hợp điểm nóng ngân sách, biến phí bất thường và rủi ro thuế.")
        if st.button("Tạo nhận xét ngay", type="primary", use_container_width=True, key="gen_rep_btn"):
            with st.spinner("Gemini AI đang phân tích..."):
                st.session_state["cfo_summary"] = generate_cfo_summary(df_out, df_b, API_KEY, model=GEMINI_MODEL)
        if st.session_state.get("cfo_summary"):
            with st.container(height=340):
                st.markdown(st.session_state["cfo_summary"])

# ---------------------------------------------------------------------------
# 5 thẻ KPI bằng nhau
# ---------------------------------------------------------------------------
def kpi_card(label, value, sub, tip_title, tip_text, accent, soft):
    return (
        f'<div class="kpi-card" style="--accent:{accent};--soft:{soft}">'
        f'<div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value}</div>'
        f'<div class="kpi-sub">{sub}</div>'
        f'<div class="kpi-hint">Rê chuột để xem</div>'
        f'<div class="kpi-tip"><b>{tip_title}</b>{tip_text}</div>'
        f"</div>"
    )


pct_sub = f"{pct_total:.1f}% ngân sách" if total_budget > 0 else "Chưa đặt ngân sách"
actual_accent = "#DC2626" if pct_total > 100 else ("#D97706" if pct_total >= 80 else "#2563EB")
cards = "".join([
    kpi_card("Tổng thực chi", f"{total_actual/1e6:,.1f} tr đ", pct_sub, "Tổng thực chi",
             "Tổng chi phí thực tế hợp lệ trong kỳ, đã loại bỏ chuyển khoản nội bộ, tạm ứng nhân viên và giao dịch trùng lặp.",
             actual_accent, "#EFF6FF" if actual_accent == "#2563EB" else "#FEF2F2"),
    kpi_card("Tổng ngân sách", f"{total_budget/1e6:,.1f} tr đ", "Hạn mức cả kỳ", "Tổng ngân sách",
             "Tổng hạn mức tối đa của 10 nhóm chi phí trong kỳ (từ file tải lên hoặc mục Thiết lập ngân sách).",
             "#1B365D", "#E2E8F0"),
    kpi_card("Cần duyệt", f"{review_count} giao dịch", "Đã chốt sổ" if review_count == 0 else "Chờ xác nhận",
             "Giao dịch cần duyệt",
             f"Giao dịch AI tin cậy dưới {conf_thresh:.0%} hoặc giá trị trên {high_val:,.0f} đ cần kế toán xác nhận ở Tab 2.",
             "#16A34A" if review_count == 0 else "#D97706", "#DCFCE7" if review_count == 0 else "#FEF3C7"),
    kpi_card("Chi bất thường", f"{anomaly_count} giao dịch", "Cần giải trình" if anomaly_count else "Ổn định",
             "Chi bất thường (Anomaly)",
             "Biến phí cao gấp từ 2,5 lần trung vị nhóm. Không áp dụng cho định phí cố định như lương, thuê văn phòng.",
             "#DC2626" if anomaly_count else "#16A34A", "#FEE2E2" if anomaly_count else "#DCFCE7"),
    kpi_card("Đã loại trừ", f"{excluded_count} giao dịch", "Không phải chi phí", "Giao dịch đã loại trừ",
             "Các dòng sao kê không phải chi phí thực: chuyển khoản nội bộ, tạm ứng nhân viên (TK 141) và giao dịch trùng lặp.",
             "#64748B", "#F1F5F9"),
])
st.markdown(f'<div class="kpi-grid">{cards}</div>', unsafe_allow_html=True)

if review_count > 0:
    st.markdown(
        f'<div class="eg-banner warn"><div><span class="eg-dot"></span><b>TRẠNG THÁI: TẠM TÍNH</b> — Còn '
        f'<b>{review_count} giao dịch</b> chờ kế toán xác nhận ở mục <b>Kế toán kiểm duyệt</b>.</div>'
        f'<span style="font-size:0.86rem;opacity:.85">Chưa chốt sổ</span></div>',
        unsafe_allow_html=True,
    )
else:
    st.markdown(
        '<div class="eg-banner ok"><div><span class="eg-dot"></span><b>TRẠNG THÁI: ĐÃ CHỐT SỔ CHÍNH THỨC</b> — '
        '100% giao dịch đã được xác nhận, sẵn sàng xuất báo cáo.</div>'
        '<span style="font-size:0.86rem;opacity:.85">Bản chính thức</span></div>',
        unsafe_allow_html=True,
    )

# ---------------------------------------------------------------------------
# 3 Tabs làm việc chính
# ---------------------------------------------------------------------------
tab1, tab2, tab3 = st.tabs([
    "1. Dashboard ngân sách",
    f"2. Kế toán kiểm duyệt ({review_count})",
    "3. Chi tiết & Xuất báo cáo",
])

with tab1:
    with st.expander("Thiết lập ngân sách (phân bổ 1 chạm hoặc AI gợi ý)", expanded=False):
        b1, b2, b3 = st.columns([1.3, 1, 1])
        with b1:
            total_input = st.number_input("Tổng ngân sách tháng (VNĐ)", min_value=0, value=100_000_000, step=10_000_000, key=f"tot_{source_id}")
        with b2:
            st.write("")
            st.write("")
            do_alloc = st.button("Phân bổ theo tỷ lệ SME", use_container_width=True, key=f"alloc_{source_id}")
        with b3:
            st.write("")
            st.write("")
            do_ai = st.button("AI gợi ý từ dữ liệu chi", use_container_width=True, key=f"ai_{source_id}")

        if do_alloc or do_ai:
            if do_alloc:
                new_b = allocate_total_budget(total_input, current_budget)
            else:
                with st.spinner("Gemini AI đang đề xuất hạn mức..."):
                    new_b = suggest_budget_with_gemini(df_out, current_budget, API_KEY, model=GEMINI_MODEL)
            for _, nr in new_b.iterrows():
                st.session_state[budget_key(nr["Ma_Nhom"])] = int(nr["Han_Muc_VND"])
            save_report(
                user_id, active_rep["title"], active_rep["file_name"],
                total_actual, float(new_b["Han_Muc_VND"].sum()),
                "Đã chốt" if review_count == 0 else "Tạm tính",
                df_tx.to_dict("records"), new_b.to_dict("records"), overrides, report_id=active_rid,
            )
            st.rerun()

        st.caption("Hoặc chỉnh trực tiếp hạn mức từng nhóm (VNĐ) rồi bấm Lưu:")
        grid_cols = st.columns(2)
        for i, (_, br) in enumerate(current_budget.iterrows()):
            with grid_cols[i % 2]:
                st.number_input(f"{br['Ma_Nhom']} · {br['Ten_Nhom']}", min_value=0, step=1_000_000, key=budget_key(br["Ma_Nhom"]))
        if st.button("Lưu định mức ngân sách", type="primary"):
            save_report(
                user_id, active_rep["title"], active_rep["file_name"],
                total_actual, float(current_budget["Han_Muc_VND"].sum()),
                "Đã chốt" if review_count == 0 else "Tạm tính",
                df_tx.to_dict("records"), current_budget.to_dict("records"), overrides, report_id=active_rid,
            )
            st.success("Đã lưu định mức ngân sách vào lịch sử!")
            st.rerun()

    if total_budget <= 0:
        st.markdown('<div class="sec-h">Cơ cấu chi tiêu thực tế theo nhóm</div><div class="sec-sub">Chưa đặt ngân sách; mở mục Thiết lập ngân sách ở trên để so sánh hạn mức.</div>', unsafe_allow_html=True)
        act_df = df_b[df_b["Thuc_Chi"] > 0][["Ten_Nhom", "Thuc_Chi"]].copy()
        act_df["Triệu VNĐ"] = act_df["Thuc_Chi"] / 1_000_000
        base = alt.Chart(act_df).encode(
            x=alt.X("Triệu VNĐ:Q", title="Thực chi (triệu VNĐ)", axis=alt.Axis(labelFontSize=13, titleFontSize=14)),
            y=alt.Y("Ten_Nhom:N", sort="-x", title=None, axis=alt.Axis(labelLimit=260, labelFontSize=14)),
        )
        bars = base.mark_bar(cornerRadiusEnd=6, height=32, color="#2563EB").encode(
            tooltip=[alt.Tooltip("Ten_Nhom:N", title="Nhóm"), alt.Tooltip("Thuc_Chi:Q", title="Thực chi (đ)", format=",.0f")]
        )
        txt = base.mark_text(align="left", dx=8, fontSize=13, fontWeight="bold", color="#0F172A").encode(
            text=alt.Text("Triệu VNĐ:Q", format=",.1f")
        )
        st.altair_chart((bars + txt).properties(height=440), use_container_width=True)
    else:
        st.markdown('<div class="sec-h">Tiến độ sử dụng ngân sách theo nhóm</div><div class="sec-sub">Vạch cam: ngưỡng cảnh báo 80% · Vạch đỏ: vượt trần 100%</div>', unsafe_allow_html=True)
        prog_df = df_b[["Ten_Nhom", "Ty_Le_%", "Canh_Bao", "Thuc_Chi", "Han_Muc_VND"]].copy()
        prog_df["Nhãn"] = prog_df.apply(
            lambda r: f"{r['Ty_Le_%']:.1f}%  ({r['Thuc_Chi']/1e6:,.1f} / {r['Han_Muc_VND']/1e6:,.1f} tr)", axis=1
        )
        color_scale = alt.Scale(
            domain=["Đỏ (Vượt ngân sách)", "Vàng (Sắp vượt)", "Xanh (An toàn)", "Chưa đặt ngân sách"],
            range=["#DC2626", "#F59E0B", "#16A34A", "#94A3B8"],
        )
        base = alt.Chart(prog_df).encode(
            x=alt.X("Ty_Le_%:Q", title="Tỷ lệ sử dụng ngân sách (%)",
                    scale=alt.Scale(domain=[0, max(150, float(prog_df["Ty_Le_%"].max()) + 35)]),
                    axis=alt.Axis(labelFontSize=13, titleFontSize=14)),
            y=alt.Y("Ten_Nhom:N", sort="-x", title=None, axis=alt.Axis(labelLimit=260, labelFontSize=14)),
        )
        bars = base.mark_bar(cornerRadiusEnd=6, height=32).encode(
            color=alt.Color("Canh_Bao:N", scale=color_scale, legend=alt.Legend(title=None, orient="top", labelFontSize=13, symbolSize=180)),
            tooltip=[
                alt.Tooltip("Ten_Nhom:N", title="Nhóm"),
                alt.Tooltip("Han_Muc_VND:Q", title="Hạn mức (đ)", format=",.0f"),
                alt.Tooltip("Thuc_Chi:Q", title="Thực chi (đ)", format=",.0f"),
                alt.Tooltip("Ty_Le_%:Q", title="Tỷ lệ (%)", format=".1f"),
            ],
        )
        txt = base.mark_text(align="left", dx=8, fontSize=13, fontWeight="bold", color="#0F172A").encode(text="Nhãn:N")
        r80 = alt.Chart(pd.DataFrame({"x": [80]})).mark_rule(color="#F59E0B", strokeDash=[6, 4], strokeWidth=2.2).encode(x="x:Q")
        r100 = alt.Chart(pd.DataFrame({"x": [100]})).mark_rule(color="#DC2626", strokeDash=[6, 4], strokeWidth=2.2).encode(x="x:Q")
        st.altair_chart((bars + txt + r80 + r100).properties(height=460), use_container_width=True)

        st.markdown("---")
        st.markdown('<div class="sec-h">So sánh hạn mức và thực chi (Triệu VNĐ)</div>', unsafe_allow_html=True)
        comp = df_b[["Ten_Nhom", "Han_Muc_VND", "Thuc_Chi"]].copy()
        comp["Hạn mức"] = comp["Han_Muc_VND"] / 1e6
        comp["Thực chi"] = comp["Thuc_Chi"] / 1e6
        comp_m = comp.melt(id_vars=["Ten_Nhom"], value_vars=["Hạn mức", "Thực chi"], var_name="Chỉ tiêu", value_name="Triệu VNĐ")
        comp_chart = (
            alt.Chart(comp_m)
            .mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5)
            .encode(
                x=alt.X("Ten_Nhom:N", title=None, sort=alt.EncodingSortField(field="Triệu VNĐ", op="max", order="descending"),
                        axis=alt.Axis(labelAngle=-20, labelFontSize=13, labelLimit=200)),
                xOffset="Chỉ tiêu:N",
                y=alt.Y("Triệu VNĐ:Q", title="Triệu VNĐ", axis=alt.Axis(labelFontSize=13, titleFontSize=14)),
                color=alt.Color("Chỉ tiêu:N", scale=alt.Scale(domain=["Hạn mức", "Thực chi"], range=["#CBD5E1", "#2563EB"]),
                                legend=alt.Legend(title=None, orient="top", labelFontSize=13, symbolSize=180)),
                tooltip=[alt.Tooltip("Ten_Nhom:N", title="Nhóm"), alt.Tooltip("Chỉ tiêu:N"),
                         alt.Tooltip("Triệu VNĐ:Q", title="Triệu đ", format=",.2f")],
            )
            .properties(height=440)
        )
        st.altair_chart(comp_chart, use_container_width=True)

    st.markdown("---")
    col_d, col_a = st.columns([1, 2])
    with col_d:
        st.markdown('<div class="sec-h">Cơ cấu Định phí &amp; Biến phí</div>', unsafe_allow_html=True)
        type_df = valid_df.groupby("Loai_Chi_Phi")["So_Tien"].sum().reset_index()
        type_df["Tỷ trọng"] = type_df["So_Tien"] / type_df["So_Tien"].sum()
        donut = (
            alt.Chart(type_df)
            .mark_arc(innerRadius=68, outerRadius=122)
            .encode(
                theta="So_Tien:Q",
                color=alt.Color("Loai_Chi_Phi:N", scale=alt.Scale(range=["#1D4ED8", "#38BDF8"]),
                                legend=alt.Legend(title=None, orient="bottom", labelFontSize=13)),
                tooltip=[alt.Tooltip("Loai_Chi_Phi:N", title="Loại"), alt.Tooltip("So_Tien:Q", title="Tổng (đ)", format=",.0f"),
                         alt.Tooltip("Tỷ trọng:Q", format=".1%")],
            )
            .properties(height=300)
        )
        st.altair_chart(donut, use_container_width=True)
    with col_a:
        st.markdown('<div class="sec-h">Giao dịch biến phí bất thường</div>', unsafe_allow_html=True)
        anom = df_out[df_out["Anomaly"]][["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Ma_Nhom", "Ly_Do_Anomaly"]]
        if anom.empty:
            st.success("Không phát hiện biến phí bất thường.")
        else:
            render_table(anom, max_height=300)

    st.markdown('<div class="sec-h">Bảng thực chi so với ngân sách</div>', unsafe_allow_html=True)
    render_table(df_b[["Ma_Nhom", "Ten_Nhom", "Phong_Ban", "Han_Muc_VND", "Thuc_Chi", "Chenh_Lech", "Ty_Le_%", "Canh_Bao"]], max_height=520)

with tab2:
    review_df = df_out[df_out["Can_Nguoi_Duyet"]].copy()
    if review_df.empty:
        st.markdown(
            '<div class="eg-banner ok"><div><span class="eg-dot"></span><b>Không còn giao dịch chờ duyệt.</b> '
            "Toàn bộ số liệu đã được kế toán xác nhận và lưu vào lịch sử.</div></div>",
            unsafe_allow_html=True,
        )
    else:
        st.markdown(f'<div class="sec-h">{len(review_df)} giao dịch cần kế toán xác nhận</div>', unsafe_allow_html=True)
        st.caption(f"Gồm giao dịch AI tin cậy dưới {conf_thresh:.0%} hoặc giá trị trên {high_val:,.0f} đ.")
        cat_opts = list(CATEGORIES.keys())
        with st.container(height=540):
            for _, rv in review_df.iterrows():
                gid = rv["Ma_GD"]
                with st.container(border=True):
                    ca, cb, cc = st.columns([0.45, 3.8, 2.1], vertical_alignment="center")
                    with ca:
                        st.checkbox("Chọn", value=True, key=f"chk_{source_id}_{gid}", label_visibility="collapsed")
                    with cb:
                        conf = float(rv["Confidence"])
                        cls = "pill-green" if conf >= 0.85 else ("pill-yellow" if conf >= 0.6 else "pill-red")
                        st.markdown(
                            f'<div class="rv-title">{_html.escape(gid)} · {_cell("Ngay", rv["Ngay"])} · '
                            f'<span class="rv-amt">{rv["So_Tien"]:,.0f} đ</span> '
                            f'<span class="pill {cls}">Tin cậy {conf:.0%}</span></div>'
                            f'<div class="rv-desc">“{_html.escape(str(rv["Noi_Dung_CK"]))}”</div>'
                            f'<div class="rv-reason">{_html.escape(str(rv["Ly_Do"]))}</div>',
                            unsafe_allow_html=True,
                        )
                    with cc:
                        cur = rv["Ma_Nhom"] if rv["Ma_Nhom"] in cat_opts else cat_opts[0]
                        st.selectbox(
                            "Nhóm chi phí", cat_opts, index=cat_opts.index(cur),
                            format_func=lambda k: f"{k} · {CATEGORIES[k]['name']}",
                            key=f"sel_{source_id}_{gid}",
                        )
        d1, d2 = st.columns(2)
        with d1:
            if st.button("Duyệt các giao dịch đã chọn", type="primary", use_container_width=True):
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
            if st.button("Duyệt tất cả", use_container_width=True):
                new_ov = dict(overrides)
                for gid in review_df["Ma_GD"]:
                    new_ov[gid] = st.session_state.get(f"sel_{source_id}_{gid}")
                save_report(
                    user_id, active_rep["title"], active_rep["file_name"],
                    total_actual, total_budget, "Đã chốt",
                    df_tx.to_dict("records"), current_budget.to_dict("records"), new_ov, report_id=active_rid,
                )
                st.rerun()

    if overrides:
        st.markdown("---")
        st.markdown(f'<div class="sec-h">Đã duyệt ({len(overrides)} giao dịch)</div>', unsafe_allow_html=True)
        render_table(
            df_out[df_out["Ma_GD"].isin(list(overrides.keys()))][["Ma_GD", "Ngay", "So_Tien", "Noi_Dung_CK", "Ma_Nhom", "Ten_Nhom", "Layer_Xu_Ly"]],
            max_height=340,
        )
        if st.button("Hoàn tác toàn bộ thao tác duyệt"):
            save_report(
                user_id, active_rep["title"], active_rep["file_name"],
                total_actual, total_budget, "Tạm tính",
                df_tx.to_dict("records"), current_budget.to_dict("records"), {}, report_id=active_rid,
            )
            st.rerun()

    st.markdown("---")
    with st.expander("Lưu quy tắc mới cho AI (gắn theo tài khoản của bạn)"):
        with st.form("learn_rule_form"):
            r1, r2 = st.columns([1.2, 1])
            with r1:
                kw_input = st.text_input("Từ khóa trong nội dung chuyển khoản", placeholder="VD: a tuan, chi hoa, anh long")
            with r2:
                cat_input = st.selectbox("Gán vào nhóm", list(CATEGORIES.keys()), format_func=lambda k: f"{k} · {CATEGORIES[k]['name']}")
            if st.form_submit_button("Lưu quy tắc", type="primary") and kw_input.strip():
                upsert_user_rule(user_id, strip_accents(kw_input.strip()), cat_input)
                st.success(f"Đã lưu quy tắc riêng cho tài khoản: “{kw_input}” → {cat_input}.")
                st.rerun()

with tab3:
    st.markdown('<div class="sec-h">Toàn bộ giao dịch đã xử lý</div>', unsafe_allow_html=True)
    filter_opt = st.radio(
        "Lọc nhanh",
        ["Tất cả", "Chi phí hợp lệ", "Biến phí bất thường", "Dòng bị loại trừ", "Thiếu hóa đơn / Tiền phạt"],
        horizontal=True,
        label_visibility="collapsed",
    )
    view = df_out.copy()
    if filter_opt == "Chi phí hợp lệ":
        view = view[~view["Is_Excluded"]]
    elif filter_opt == "Biến phí bất thường":
        view = view[view["Anomaly"]]
    elif filter_opt == "Dòng bị loại trừ":
        view = view[view["Is_Excluded"]]
    elif filter_opt == "Thiếu hóa đơn / Tiền phạt":
        view = view[view["Hop_Le_Thue"].str.startswith("Không (")]
    st.caption(f"Đang hiển thị {len(view)} / {len(df_out)} giao dịch")
    render_table(view[["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Ma_Nhom", "Confidence", "Layer_Xu_Ly", "Hop_Le_Thue", "Anomaly"]], max_height=540)

    st.markdown('<div class="sec-h">Xuất báo cáo định dạng chuẩn</div>', unsafe_allow_html=True)
    is_final = review_count == 0
    tag = "Chinh_Thuc" if is_final else "Tam_Tinh"
    e1, e2 = st.columns(2)
    with e1:
        st.download_button(
            f"Tải Excel đã định dạng ({'bản chính thức' if is_final else 'bản tạm tính'})",
            data=export_formatted_excel(df_out, df_b),
            file_name=f"ExpenseGuard_{tag}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    with e2:
        st.download_button(
            "Tải CSV (UTF-8 chuẩn tiếng Việt)",
            data=export_utf8_csv(df_out),
            file_name=f"ExpenseGuard_{tag}.csv",
            mime="text/csv",
            use_container_width=True,
        )

# ---------------------------------------------------------------------------
# Chatbot AI CFO góc dưới phải (lưu lịch sử theo tài khoản & báo cáo vào DB)
# ---------------------------------------------------------------------------
with st.container(key="fab_chat"):
    with st.popover("●  Hỏi AI CFO"):
        st.markdown("#### Trợ lý AI CFO")
        st.caption(f"Lịch sử chat được lưu tự động cho báo cáo: {active_rep['title']}")
        history = get_chat_messages(user_id, active_rid)
        chat_box = st.container(height=340)
        with st.form("chat_form", clear_on_submit=True):
            q = st.text_input("Câu hỏi", placeholder="VD: Nhóm nào vượt ngân sách nhiều nhất?", label_visibility="collapsed")
            sent = st.form_submit_button("Gửi câu hỏi", type="primary", use_container_width=True)
        if sent and q.strip():
            append_chat_message(user_id, active_rid, "user", q.strip())
            with chat_box:
                with st.spinner("Đang tra cứu số liệu..."):
                    ans = ask_cfo_copilot(q.strip(), df_out, df_b, API_KEY, model=GEMINI_MODEL)
                    append_chat_message(user_id, active_rid, "assistant", ans)
            history = get_chat_messages(user_id, active_rid)
        with chat_box:
            if not history:
                st.chat_message("assistant").markdown(
                    "Xin chào! Bạn có thể hỏi tôi bất kỳ câu hỏi nào về bộ số liệu hiện tại:\n\n"
                    "- Nhóm nào đang vượt ngân sách?\n- Có những khoản nào thiếu hóa đơn thuế?\n- Giao dịch nào đang bị gắn cờ bất thường?"
                )
            for role, msg in history:
                st.chat_message(role).markdown(msg)

# ---------------------------------------------------------------------------
# Kích hoạt Spotlight Tour
# ---------------------------------------------------------------------------
if "tour_auto_init" not in st.session_state:
    st.session_state["tour_auto_init"] = True
    st.session_state["tour_seq"] = 1
    st.session_state["tour_active"] = True

if st.session_state.get("tour_active", False):
    inject_spotlight_tour(st.session_state.get("tour_seq", 1))
    st.session_state["tour_active"] = False

# ---------------------------------------------------------------------------
# Full-bleed Footer sát 2 mép màn hình
# ---------------------------------------------------------------------------
st.markdown(
    f'<div class="eg-footer-full"><div class="ft-grid">'
    f'<div><div class="ft-brand">ExpenseGuard</div>'
    f'<div class="ft-line">Hệ thống phân tích chi phí và kiểm soát ngân sách ứng dụng AI cho doanh nghiệp SME.</div>'
    f'<div class="ft-line">Phiên bản PoC 1.0 · Kiến trúc Hybrid Rule Engine + {GEMINI_MODEL}</div></div>'
    f'<div><div class="ft-title">Thông tin liên hệ</div>'
    f'<div class="ft-line"><b>{_html.escape(FOOTER_CONTACT["name"])}</b> – {_html.escape(FOOTER_CONTACT["role"])}</div>'
    f'<div class="ft-line">Điện thoại: <a href="tel:{FOOTER_CONTACT["phone"]}">{FOOTER_CONTACT["phone"]}</a></div>'
    f'<div class="ft-line">Email: <a href="mailto:{FOOTER_CONTACT["email"]}">{FOOTER_CONTACT["email"]}</a></div></div>'
    f'<div><div class="ft-title">Đơn vị công tác</div>'
    f'<div class="ft-line"><b>{_html.escape(FOOTER_CONTACT["org"])}</b></div>'
    f'<div class="ft-line">Chương trình R&amp;D năng lực Giảng viên CNTT</div>'
    f'<div class="ft-line">Lĩnh vực: Tài chính – Kế toán</div></div>'
    f'</div><div class="ft-bottom"><span>© 2026 ExpenseGuard · {_html.escape(FOOTER_CONTACT["org"])}</span>'
    f'<span>Dữ liệu thử nghiệm đã được ẩn danh</span></div></div>',
    unsafe_allow_html=True,
)

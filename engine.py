import json
import os
import re
import unicodedata
import urllib.request
from typing import Dict, List, Optional, Tuple
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_ENV_PATH = os.path.join(BASE_DIR, ".env")
DEFAULT_CACHE_PATH = os.path.join(BASE_DIR, "data", "gemini_cache.json")

CATEGORIES: Dict[str, Dict[str, str]] = {
    "EXP-01": {"name": "Nhân sự & Phúc lợi", "type": "Định phí", "tk": "642 / 641 / 632"},
    "EXP-02": {"name": "Mặt bằng & Tiện ích", "type": "Định phí", "tk": "6422 / 642"},
    "EXP-03": {"name": "Marketing & Quảng cáo", "type": "Biến phí", "tk": "6421 / 641"},
    "EXP-04": {"name": "Tiếp khách & Công tác", "type": "Biến phí", "tk": "6421 / 6422"},
    "EXP-05": {"name": "Công cụ & Phần mềm", "type": "Định phí", "tk": "6422 / 242"},
    "EXP-06": {"name": "Giá vốn / Thuê ngoài", "type": "Biến phí", "tk": "154 / 632"},
    "EXP-07": {"name": "Logistics & Vận chuyển", "type": "Biến phí", "tk": "6421 / 641"},
    "EXP-08": {"name": "Dịch vụ chuyên môn", "type": "Biến phí", "tk": "6422 / 642"},
    "EXP-09": {"name": "Tài chính & Ngân hàng", "type": "Định phí", "tk": "635 / 6422"},
    "EXP-10": {"name": "Thuế, Phí & Khác", "type": "Định phí", "tk": "6425 / 811"},
}

INTERNAL_PATTERNS = [
    r"\bnoi bo\b",
    r"chuyen tien sang tk",
    r"dieu chuyen von",
    r"nop quy tien mat",
]

ADVANCE_PATTERNS = [
    r"\btam ung\b",
]

# Lớp 1: Từ khóa định danh chắc chắn (Deterministic Rule Engine)
HARD_RULES: List[Tuple[str, str, str]] = [
    (r"\b(luong|bhxh|bhyt|bhtn|thuong kpi|an trua van phong|sinh nhat nhan vien|teambuilding)\b", "EXP-01", "Khớp từ khóa nhân sự/lương/BHXH"),
    (r"\b(thue van phong|evn|tien dien|tien nuoc|vnpt|internet|cap quang|gui xe|ve sinh van phong)\b", "EXP-02", "Khớp từ khóa mặt bằng/điện/nước/internet"),
    (r"\b(facebook ads|google ads|tiktok|kol|standee|banner|quang cao|hoi thao)\b", "EXP-03", "Khớp từ khóa quảng cáo/marketing"),
    (r"\b(aws|cloud|misa|zoom|google workspace|chatgpt|van phong pham|man hinh|ban phim)\b", "EXP-05", "Khớp từ khóa phần mềm/SaaS/thiết bị VP"),
    (r"\b(freelancer|outsource|nhap hang hoa|vat tu trien khai)\b", "EXP-06", "Khớp từ khóa giá vốn/thuê ngoài dự án"),
    (r"\b(viettel post|giao hang nhanh|ghn|xe tai|buu pham|boc xep)\b", "EXP-07", "Khớp từ khóa logistics/vận chuyển"),
    (r"\b(tu van phap ly|tuyen dung|topcv|vietnamworks|dao tao|kiem toan)\b", "EXP-08", "Khớp từ khóa dịch vụ chuyên môn"),
    (r"\b(phi chuyen khoan|sms banking|duy tri tai khoan|lai vay|phi thuong nien)\b", "EXP-09", "Khớp từ khóa phí/lãi ngân hàng"),
    (r"\b(mon bai|phat cham nop|cong chung)\b", "EXP-10", "Khớp từ khóa thuế/lệ phí/phạt"),
]


def load_env_config() -> Tuple[str, str]:
    """Load GEMINI_API_KEY and GEMINI_MODEL from env, Streamlit secrets, or .env."""
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    model = os.environ.get("GEMINI_MODEL", "gemini-2.5-flash").strip()
    try:
        import streamlit as st
        if not api_key and "GEMINI_API_KEY" in st.secrets:
            api_key = str(st.secrets["GEMINI_API_KEY"]).strip()
        if "GEMINI_MODEL" in st.secrets:
            model = str(st.secrets["GEMINI_MODEL"]).strip()
    except Exception:
        pass
    if os.path.exists(DEFAULT_ENV_PATH):
        with open(DEFAULT_ENV_PATH, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                k, v = k.strip(), v.strip().strip('"').strip("'")
                if k == "GEMINI_API_KEY" and v and not api_key:
                    api_key = v
                elif k == "GEMINI_MODEL" and v:
                    model = v
    return api_key, model


def strip_accents(text: str) -> str:
    if not isinstance(text, str):
        return ""
    text = text.replace("đ", "d").replace("Đ", "D")
    nfkd = unicodedata.normalize("NFKD", text)
    clean = "".join(c for c in nfkd if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", clean.lower()).strip()


def load_json_dict(path: str) -> Dict:
    if path and os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_custom_rule(rules_path: str, keyword: str, category_code: str):
    rules = load_json_dict(rules_path)
    rules[strip_accents(keyword)] = category_code
    with open(rules_path, "w", encoding="utf-8") as f:
        json.dump(rules, f, ensure_ascii=False, indent=2)


def _call_gemini(prompt: str, api_key: str, model: str = "gemini-2.5-flash", timeout: int = 45, json_mode: bool = False) -> Optional[str]:
    if not api_key:
        return None
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    gen_cfg = {"thinkingConfig": {"thinkingBudget": 0}}
    if json_mode:
        gen_cfg["responseMimeType"] = "application/json"
    payload = json.dumps({
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": gen_cfg,
    }).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=payload,
        headers={"Content-Type": "application/json", "x-goog-api-key": api_key},
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            return data["candidates"][0]["content"]["parts"][0]["text"]
    except Exception:
        return None


def batch_classify_with_gemini(items: List[Tuple[str, str]], api_key: str, model: str) -> Dict[str, Tuple[str, float, str]]:
    """
    Classify all unmatched transactions in ONE batch Gemini API call (and cache results).
    items: list of (ma_gd, desc)
    Returns: {ma_gd: (ma_nhom, confidence, ly_do)}
    """
    cache = load_json_dict(DEFAULT_CACHE_PATH)
    out: Dict[str, Tuple[str, float, str]] = {}
    to_query: List[Tuple[str, str]] = []

    for ma_gd, desc in items:
        key = strip_accents(desc)
        if key in cache:
            c = cache[key]
            out[ma_gd] = (c["ma_nhom"], float(c["confidence"]), c["ly_do"])
        else:
            to_query.append((ma_gd, desc))

    if not to_query or not api_key:
        return out

    cat_list = "\n".join([f"- {k}: {v['name']}" for k, v in CATEGORIES.items()])
    lines_txt = "\n".join([f"{ma_gd} | {desc}" for ma_gd, desc in to_query])
    prompt = (
        "Bạn là chuyên gia kế toán doanh nghiệp Việt Nam. Hãy phân loại từng giao dịch chi phí dưới đây vào ĐÚNG 1 mã nhóm trong danh sách:\n"
        f"{cat_list}\n\n"
        "Quy tắc chấm điểm confidence (0.0 đến 1.0):\n"
        "- Nếu nội dung rõ ràng (có tên dịch vụ/hàng hóa cụ thể): confidence 0.86 - 0.95.\n"
        "- Nếu nội dung viết tắt, đa nghĩa hoặc mơ hồ (VD: 'Ck a Hung grab + an trua doi tac', 'xu ly viec', 'chi ho'): confidence 0.45 - 0.78.\n\n"
        f"Danh sách giao dịch (Ma_GD | Noi_Dung):\n{lines_txt}\n\n"
        'Trả về JSON array duy nhất, mỗi phần tử có dạng: {"ma_gd": "...", "ma_nhom": "EXP-XX", "confidence": 0.88, "ly_do": "ngắn gọn tiếng Việt"}'
    )

    raw = _call_gemini(prompt, api_key, model=model, timeout=45, json_mode=True)
    if raw:
        m = re.search(r"\[.*\]", raw, re.DOTALL)
        if m:
            try:
                parsed_list = json.loads(m.group(0))
                desc_by_id = dict(to_query)
                for item in parsed_list:
                    gid = str(item.get("ma_gd", ""))
                    code = str(item.get("ma_nhom", "EXP-10"))
                    if code not in CATEGORIES:
                        code = "EXP-10"
                    conf = round(float(item.get("confidence", 0.75)), 2)
                    reason = f"[Gemini AI] {item.get('ly_do', '')}"
                    out[gid] = (code, conf, reason)
                    if gid in desc_by_id:
                        cache[strip_accents(desc_by_id[gid])] = {
                            "ma_nhom": code,
                            "confidence": conf,
                            "ly_do": reason,
                        }
                os.makedirs(os.path.dirname(DEFAULT_CACHE_PATH), exist_ok=True)
                with open(DEFAULT_CACHE_PATH, "w", encoding="utf-8") as f:
                    json.dump(cache, f, ensure_ascii=False, indent=2)
            except Exception:
                pass
    return out


def generate_cfo_summary(df_out: pd.DataFrame, df_b: pd.DataFrame, api_key: str, model: str = "gemini-2.5-flash") -> str:
    """Use Gemini AI to write an executive CFO summary of budget status, anomalies, and tax risks."""
    valid_df = df_out[~df_out["Is_Excluded"]]
    total_actual = valid_df["So_Tien"].sum()
    total_budget = df_b["Han_Muc_VND"].sum()
    red_rows = df_b[df_b["Canh_Bao"].str.startswith("Đỏ")][["Ten_Nhom", "Ty_Le_%", "Chenh_Lech"]].to_dict("records")
    yellow_rows = df_b[df_b["Canh_Bao"].str.startswith("Vàng")][["Ten_Nhom", "Ty_Le_%"]].to_dict("records")
    anom_rows = df_out[df_out["Anomaly"]][["Ma_GD", "So_Tien", "Noi_Dung_CK", "Ly_Do_Anomaly"]].to_dict("records")
    no_inv_count = int(df_out["Hop_Le_Thue"].str.startswith("Không (").sum())
    no_inv_sum = df_out[df_out["Hop_Le_Thue"].str.startswith("Không (")]["So_Tien"].sum()
    cit_risk = round(no_inv_sum * 0.20)

    prompt = (
        "Bạn là Trợ lý Tài chính (AI CFO Copilot). Dựa trên số liệu thực tế dưới đây, hãy viết 4 gạch đầu dòng súc tích (tiếng Việt, chuyên nghiệp, đi thẳng vào con số) báo cáo cho Giám đốc:\n"
        f"- Tổng thực chi: {total_actual:,.0f} đ / Ngân sách: {total_budget:,.0f} đ\n"
        f"- Các nhóm Vượt ngân sách (Đỏ): {red_rows}\n"
        f"- Các nhóm Sắp vượt (Vàng): {yellow_rows}\n"
        f"- Biến phí bất thường (Anomaly): {anom_rows}\n"
        f"- Khoản chi rủi ro xuất toán thuế TNDN (Thiếu HĐ/Tiền phạt): {no_inv_count} dòng (tổng {no_inv_sum:,.0f} đ, nguy cơ mất thêm {cit_risk:,.0f} đ thuế TNDN 20%)\n"
        "Hãy nêu rõ điểm nóng cần xử lý ngay và 1 khuyến nghị hành động cụ thể."
    )
    res = _call_gemini(prompt, api_key, model=model, timeout=20)
    return res if res else "Không thể kết nối Gemini API để tạo tóm tắt."


def ask_cfo_copilot(
    question: str,
    df_out: pd.DataFrame,
    df_b: pd.DataFrame,
    api_key: str,
    model: str = "gemini-2.5-flash",
    extra_context: str = "",
) -> str:
    """Answer user's Vietnamese natural-language questions grounded strictly in df_out and df_b."""
    budget_ctx = df_b[["Ma_Nhom", "Ten_Nhom", "Phong_Ban", "Han_Muc_VND", "Thuc_Chi", "Ty_Le_%", "Canh_Bao"]].to_dict("records")
    # Provide top/notable transactions & non-deductible & anomalies so context stays compact and accurate
    anom_ctx = df_out[df_out["Anomaly"]][["Ma_GD", "Ngay", "So_Tien", "Noi_Dung_CK", "Ma_Nhom"]].to_dict("records")
    no_inv_ctx = df_out[df_out["Hop_Le_Thue"].str.startswith("Không (")][["Ma_GD", "Nguoi_Chi", "Phong_Ban", "So_Tien", "Noi_Dung_CK", "Ma_Nhom", "Hop_Le_Thue"]].to_dict("records")
    top_tx = df_out[~df_out["Is_Excluded"]].sort_values("So_Tien", ascending=False).head(15)[["Ma_GD", "Ngay", "So_Tien", "Noi_Dung_CK", "Ma_Nhom", "Phong_Ban"]].to_dict("records")

    prompt = (
        "Bạn là Trợ lý AI CFO. Chỉ trả lời dựa trên dữ liệu thực tế bên dưới, tuyệt đối không bịa số.\n"
        f"1. Bảng Ngân sách:\n{json.dumps(budget_ctx, ensure_ascii=False)}\n"
        f"2. Biến phí bất thường (Anomaly):\n{json.dumps(anom_ctx, ensure_ascii=False)}\n"
        f"3. Khoản không hợp lệ thuế (Thiếu HĐ/Phạt – thuế suất TNDN 20%):\n{json.dumps(no_inv_ctx, ensure_ascii=False)}\n"
        f"4. Top 15 giao dịch lớn nhất:\n{json.dumps(top_tx, ensure_ascii=False)}\n"
        + (f"5. Phân tích nâng cao (Lá chắn thuế & Nghi vấn xé nhỏ lách hạn mức):\n{extra_context}\n\n" if extra_context else "\n")
        + f"Câu hỏi của người dùng: {question}\n"
        "Trả lời rõ ràng, ngắn gọn bằng tiếng Việt kèm số liệu cụ thể."
    )
    res = _call_gemini(prompt, api_key, model=model, timeout=20)
    return res if res else "Không thể kết nối Gemini API để trả lời câu hỏi."


def explain_screen_for_beginner(
    step_num: int,
    context_summary: str,
    api_key: str,
    model: str = "gemini-2.5-flash",
) -> str:
    """Giải thích màn hình hiện tại trong 3 câu cực kỳ đời thường cho người không biết kế toán."""
    step_names = {
        1: "Màn hình 1: Kiểm tra xem tháng này tiêu mất bao nhiêu tiền thật và bộ phận nào đang tiêu lố kế hoạch",
        2: "Màn hình 2: Kiểm tra lại các khoản tiền lớn hoặc ghi nội dung mập mờ trước khi chốt sổ",
        3: "Màn hình 3: Đòi lại hóa đơn bị thiếu để không mất oan 20% tiền thuế và bắt nhân viên chẻ nhỏ tiền né chữ ký Sếp",
        4: "Màn hình 4: Tính xem két tiền công ty còn sống được mấy tháng và thử cắt giảm chi tiêu",
        5: "Màn hình 5: Xem bảng sạch sẽ cuối cùng và tải file Excel về máy",
    }
    prompt = (
        "Bạn là một người trợ lý thân thiện đang đứng cạnh chỉ tay vào màn hình cho ông chủ doanh nghiệp nhỏ (người KHÔNG biết gì về kế toán hay công nghệ).\n"
        f"Người dùng đang đứng ở: {step_names.get(step_num, 'Màn hình chính')}.\n"
        f"Số liệu thực tế đang hiển thị trên màn hình này:\n{context_summary}\n\n"
        "Hãy nói đúng 3 gạch đầu dòng ngắn gọn, dùng ngôn ngữ đời thường dễ hiểu nhất (tuyệt đối KHÔNG dùng từ chuyên môn như 'xuất toán', 'Structuring', 'FP&A', 'Anomaly', 'Human-in-the-loop'):\n"
        "- Con số trên màn hình này đang báo tin vui hay tin nguy hiểm gì cho túi tiền của họ?\n"
        "- Điểm nóng nhất họ cần chú ý ngay là ai / khoản nào (nêu rõ số tiền)?\n"
        "- Việc tiếp theo họ nên bấm nút nào trên màn hình này?"
    )
    res = _call_gemini(prompt, api_key, model=model, timeout=20)
    return res if res else "Hệ thống tạm thời chưa kết nối được AI để đọc màn hình; bạn có thể xem hộp Tóm tắt nhanh ngay bên trên nhé!"


def process_expenses(
    df_tx: pd.DataFrame,
    df_budget: pd.DataFrame,
    confidence_threshold: float = 0.85,
    high_value_threshold: float = 10_000_000,
    rules_path: str = "",
    gemini_api_key: str = "",
    custom_rules_override: Optional[Dict[str, str]] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    env_key, env_model = load_env_config()
    active_key = gemini_api_key.strip() or env_key

    custom_rules = custom_rules_override if custom_rules_override is not None else (load_json_dict(rules_path) if rules_path else {})
    seen_keys = set()
    pre_results = []
    gemini_queue: List[Tuple[str, str]] = []

    for idx, row in df_tx.iterrows():
        ngay = str(row.get("Ngay", ""))
        ma_gd = str(row.get("Ma_GD", f"GD{idx+1:03d}"))
        so_tien = float(row.get("So_Tien", 0))
        desc = str(row.get("Noi_Dung_CK", ""))
        nguoi_chi = str(row.get("Nguoi_Chi", ""))
        phong_ban = str(row.get("Phong_Ban", ""))
        co_hd = str(row.get("Co_Hoa_Don", "Có"))

        norm = strip_accents(desc)
        tx_key = (ngay, so_tien, norm)

        code, conf, reason, layer = None, 0.0, "", ""

        # Layer 1A: Internal transfer filter
        if any(re.search(pat, norm) for pat in INTERNAL_PATTERNS):
            code, conf, reason, layer = "EXCLUDED_INTERNAL", 0.99, "Lọc tự động: Chuyển khoản nội bộ (không tính chi phí)", "Layer 1 (Rule)"
        # Layer 1B: Advance filter (TK 141)
        elif any(re.search(pat, norm) for pat in ADVANCE_PATTERNS):
            code, conf, reason, layer = "EXCLUDED_ADVANCE", 0.99, "Lọc tự động: Tạm ứng nhân viên (TK 141, chờ hoàn ứng)", "Layer 1 (Rule)"
        # Layer 1C: Duplicate filter
        elif tx_key in seen_keys:
            code, conf, reason, layer = "EXCLUDED_DUPLICATE", 0.99, "Lọc tự động: Trùng Ngày + Số tiền + Nội dung", "Layer 1 (Rule)"
        else:
            seen_keys.add(tx_key)
            # Layer 1D: User-taught custom rules
            for kw, cat in custom_rules.items():
                if kw and kw in norm and cat in CATEGORIES:
                    code, conf, reason, layer = cat, 0.98, f"Áp dụng quy tắc kế toán đã lưu ('{kw}')", "Layer 1 (Learned Rule)"
                    break
            # Layer 1E: Deterministic keyword rules
            if not code:
                for pat, cat, r_txt in HARD_RULES:
                    if re.search(pat, norm):
                        code, conf, reason, layer = cat, 0.96, r_txt, "Layer 1 (Rule)"
                        break

        if not code:
            gemini_queue.append((ma_gd, desc))

        pre_results.append({
            "Ngay": ngay,
            "Ma_GD": ma_gd,
            "So_Tien": so_tien,
            "Noi_Dung_CK": desc,
            "Nguoi_Chi": nguoi_chi,
            "Phong_Ban": phong_ban,
            "Co_Hoa_Don": co_hd,
            "code": code,
            "conf": conf,
            "reason": reason,
            "layer": layer,
        })

    # Layer 2: Batch Gemini AI call for all unmatched transactions
    gemini_map = batch_classify_with_gemini(gemini_queue, active_key, env_model) if gemini_queue else {}

    results = []
    for item in pre_results:
        code = item["code"]
        conf = item["conf"]
        reason = item["reason"]
        layer = item["layer"]

        if not code:
            if item["Ma_GD"] in gemini_map:
                code, conf, reason = gemini_map[item["Ma_GD"]]
                layer = f"Layer 2 ({env_model})"
            else:
                code, conf, reason, layer = "EXP-10", 0.45, "Chưa phân loại được (cần kế toán duyệt)", "Layer 2 (Fallback)"

        is_excluded = code.startswith("EXCLUDED_")
        cat_info = CATEGORIES.get(code, {})
        ten_nhom = cat_info.get("name", code)
        loai_cp = cat_info.get("type", "Loại trừ")
        tk_kt = cat_info.get("tk", "-")

        needs_review = (not is_excluded) and (conf < confidence_threshold or item["So_Tien"] > high_value_threshold)

        if is_excluded:
            hop_le_thue = "Không áp dụng"
        elif (code == "EXP-10" and "phat" in strip_accents(item["Noi_Dung_CK"])) or ("tien phat" in strip_accents(item["Noi_Dung_CK"])):
            hop_le_thue = "Không (Tiền phạt)"
        elif not strip_accents(item["Co_Hoa_Don"]).startswith("co"):
            hop_le_thue = "Không (Thiếu HĐ)"
        elif "xml" in strip_accents(item["Co_Hoa_Don"]):
            hop_le_thue = "Hợp lệ (Khớp XML)"
        else:
            hop_le_thue = "Hợp lệ"

        results.append({
            "Ngay": item["Ngay"],
            "Ma_GD": item["Ma_GD"],
            "So_Tien": item["So_Tien"],
            "Noi_Dung_CK": item["Noi_Dung_CK"],
            "Nguoi_Chi": item["Nguoi_Chi"],
            "Phong_Ban": item["Phong_Ban"],
            "Co_Hoa_Don": item["Co_Hoa_Don"],
            "Ma_Nhom": code,
            "Ten_Nhom": ten_nhom,
            "Loai_Chi_Phi": loai_cp,
            "TK_Tham_Chieu": tk_kt,
            "Confidence": conf,
            "Ly_Do": reason,
            "Layer_Xu_Ly": layer,
            "Can_Nguoi_Duyet": needs_review,
            "Hop_Le_Thue": hop_le_thue,
            "Is_Excluded": is_excluded,
        })

    df_out = pd.DataFrame(results)

    # Layer 3A: Anomaly Detection – 2 luật bổ trợ nhau để chạy đúng cho cả file lớn lẫn file nhỏ
    #   Luật 1 (đủ lịch sử): Biến phí >= 2.5x trung vị của chính giỏ đó (giỏ có >= 3 giao dịch hợp lệ)
    #   Luật 2 (file ít dòng): 1 lần chi biến phí >= 70% trần ngân sách cả tháng của giỏ đó (và >= 5 triệu)
    valid_mask = ~df_out["Is_Excluded"]
    cat_stats = df_out[valid_mask].groupby("Ma_Nhom")["So_Tien"].agg(["median", "count"])
    budget_map: Dict[str, float] = {}
    if df_budget is not None and not df_budget.empty and "Ma_Nhom" in df_budget.columns:
        for _, br in df_budget.iterrows():
            try:
                budget_map[str(br["Ma_Nhom"])] = float(br.get("Han_Muc_VND", 0) or 0)
            except (TypeError, ValueError):
                budget_map[str(br["Ma_Nhom"])] = 0.0
    anomalies = []
    anomaly_reasons = []
    for _, r in df_out.iterrows():
        if r["Is_Excluded"] or r["Loai_Chi_Phi"] != "Biến phí":
            anomalies.append(False)
            anomaly_reasons.append("")
            continue
        c = r["Ma_Nhom"]
        amt = float(r["So_Tien"])
        if c in cat_stats.index and cat_stats.loc[c, "count"] >= 3:
            med = cat_stats.loc[c, "median"]
            if med > 0 and amt >= 2.5 * med:
                anomalies.append(True)
                ratio = f"{amt / med:.1f}".replace(".", ",")
                anomaly_reasons.append(
                    f"Cao gấp {ratio} lần mức chi thường ngày của giỏ này (thường chỉ {f'{med:,.0f}'.replace(',', '.')} đ/lần)"
                )
                continue
        cap = budget_map.get(str(c), 0.0)
        if cap > 0 and amt >= 5_000_000 and amt >= 0.7 * cap:
            anomalies.append(True)
            anomaly_reasons.append(
                f"1 lần chi đã ngốn {amt / cap * 100:.0f}% trần ngân sách cả tháng của giỏ này ({cap:,.0f} đ)".replace(",", ".")
            )
            continue
        anomalies.append(False)
        anomaly_reasons.append("")

    df_out["Anomaly"] = anomalies
    df_out["Ly_Do_Anomaly"] = anomaly_reasons

    # Layer 3B: Budget vs. Actual
    actual_by_cat = (
        df_out[valid_mask]
        .groupby("Ma_Nhom")["So_Tien"]
        .sum()
        .reset_index()
        .rename(columns={"So_Tien": "Thuc_Chi"})
    )

    df_b = df_budget.merge(actual_by_cat, on="Ma_Nhom", how="left")
    df_b["Thuc_Chi"] = df_b["Thuc_Chi"].fillna(0.0)
    df_b["Han_Muc_VND"] = df_b["Han_Muc_VND"].fillna(0.0).astype(float)
    df_b["Chenh_Lech"] = df_b["Thuc_Chi"] - df_b["Han_Muc_VND"]
    df_b["Ty_Le_%"] = df_b.apply(
        lambda r: round(r["Thuc_Chi"] / r["Han_Muc_VND"] * 100, 1) if r["Han_Muc_VND"] > 0 else 0.0,
        axis=1,
    )

    def alert_level(row) -> str:
        if row["Han_Muc_VND"] <= 0:
            return "Chưa đặt ngân sách"
        pct = row["Ty_Le_%"]
        if pct > 100:
            return "Đỏ (Vượt ngân sách)"
        if pct >= 80:
            return "Vàng (Sắp vượt)"
        return "Xanh (An toàn)"

    df_b["Canh_Bao"] = df_b.apply(alert_level, axis=1)
    return df_out, df_b


SME_BUDGET_WEIGHTS: Dict[str, float] = {
    "EXP-01": 0.37,
    "EXP-02": 0.10,
    "EXP-03": 0.13,
    "EXP-04": 0.05,
    "EXP-05": 0.06,
    "EXP-06": 0.16,
    "EXP-07": 0.04,
    "EXP-08": 0.06,
    "EXP-09": 0.01,
    "EXP-10": 0.02,
}


def allocate_total_budget(total_vnd: float, df_budget: pd.DataFrame) -> pd.DataFrame:
    """Distribute a single total monthly budget across 10 categories using SME ratios."""
    df_new = df_budget.copy()
    for idx, row in df_new.iterrows():
        w = SME_BUDGET_WEIGHTS.get(str(row["Ma_Nhom"]), 0.05)
        df_new.at[idx, "Han_Muc_VND"] = round((total_vnd * w) / 100_000) * 100_000
    return df_new


def suggest_budget_with_gemini(
    df_out: pd.DataFrame, df_budget: pd.DataFrame, api_key: str, model: str = "gemini-2.5-flash"
) -> pd.DataFrame:
    """Use Gemini AI to propose realistic category budgets based on actual spend in df_out."""
    df_new = df_budget.copy()
    valid_df = df_out[~df_out["Is_Excluded"]]
    actual_map = valid_df.groupby("Ma_Nhom")["So_Tien"].sum().to_dict()
    summary_lines = [
        f"{row['Ma_Nhom']} ({row['Ten_Nhom']}): Thực chi hiện tại = {actual_map.get(row['Ma_Nhom'], 0):,.0f} đ"
        for _, row in df_new.iterrows()
    ]
    prompt = (
        "Bạn là Giám đốc Tài chính (CFO). Dựa trên số liệu thực chi hiện tại của doanh nghiệp dưới đây, "
        "hãy đề xuất Hạn mức Ngân sách tháng (VNĐ, làm tròn đến 500,000 đ) hợp lý cho từng nhóm "
        "(với nhóm đang chi bất thường thì siết chặt hợp lý, nhóm bình thường cộng biên độ dự phòng ~10-15%, nhóm đang 0 đ có thể gợi ý mức tối thiểu SME):\n"
        + "\n".join(summary_lines)
        + '\n\nTrả về JSON object duy nhất dạng: {"EXP-01": 100000000, "EXP-02": 30000000, ...}'
    )
    raw = _call_gemini(prompt, api_key, model=model, timeout=25, json_mode=True)
    if raw:
        m = re.search(r"\{.*\}", raw, re.DOTALL)
        if m:
            try:
                parsed = json.loads(m.group(0))
                for idx, row in df_new.iterrows():
                    code = str(row["Ma_Nhom"])
                    if code in parsed and float(parsed[code]) >= 0:
                        df_new.at[idx, "Han_Muc_VND"] = float(parsed[code])
                return df_new
            except Exception:
                pass
    return df_new

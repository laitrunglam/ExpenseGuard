import base64
import io
import json
import re
import urllib.request
from typing import Optional, Tuple
import pandas as pd
import pdfplumber


def _zero_budget_from_template(default_budget_path: str) -> pd.DataFrame:
    df_b = pd.read_excel(default_budget_path, sheet_name="Ngan_Sach")
    df_b["Han_Muc_VND"] = 0
    return df_b


def parse_excel_or_csv(file_bytes: bytes, filename: str, default_budget_path: str) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Parse .xlsx (2 sheets or 1 sheet) or .csv into (df_tx, df_budget)."""
    if filename.lower().endswith(".csv"):
        df_tx = pd.read_csv(io.BytesIO(file_bytes))
        return _normalize_tx_columns(df_tx), _zero_budget_from_template(default_budget_path)

    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    sheet_tx = "Giao_Dich_Chi" if "Giao_Dich_Chi" in xl.sheet_names else xl.sheet_names[0]
    df_tx = xl.parse(sheet_tx)
    if "Ngan_Sach" in xl.sheet_names:
        df_budget = xl.parse("Ngan_Sach")
    else:
        df_budget = _zero_budget_from_template(default_budget_path)
    return _normalize_tx_columns(df_tx), df_budget


def _normalize_tx_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure required columns exist even if uploaded file has slight naming variations."""
    col_map = {}
    for c in df.columns:
        cl = str(c).strip().lower()
        if "ngay" in cl or "date" in cl:
            col_map[c] = "Ngay"
        elif "ma_gd" in cl or "mã gd" in cl or cl == "ma":
            col_map[c] = "Ma_GD"
        elif "so_tien" in cl or "số tiền" in cl or "amount" in cl:
            col_map[c] = "So_Tien"
        elif "noi_dung" in cl or "nội dung" in cl or "mo_ta" in cl or "description" in cl:
            col_map[c] = "Noi_Dung_CK"
        elif "nguoi" in cl or "người" in cl:
            col_map[c] = "Nguoi_Chi"
        elif "phong" in cl or "phòng" in cl:
            col_map[c] = "Phong_Ban"
        elif "hoa_don" in cl or "hóa đơn" in cl:
            col_map[c] = "Co_Hoa_Don"

    df = df.rename(columns=col_map)
    if "Ma_GD" not in df.columns:
        df["Ma_GD"] = [f"GD{i+1:03d}" for i in range(len(df))]
    if "Nguoi_Chi" not in df.columns:
        df["Nguoi_Chi"] = "Nhân viên"
    if "Phong_Ban" not in df.columns:
        df["Phong_Ban"] = "Vận hành"
    if "Co_Hoa_Don" not in df.columns:
        df["Co_Hoa_Don"] = "Có"

    # Clean numeric So_Tien if formatted with commas/dots
    def to_num(val):
        if isinstance(val, (int, float)):
            return float(val)
        s = re.sub(r"[^\d]", "", str(val))
        return float(s) if s else 0.0

    df["So_Tien"] = df["So_Tien"].apply(to_num)
    return df


def parse_pdf_transactions(file_bytes: bytes, default_budget_path: str) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Extract tables or text lines from a PDF expense/bank statement using pdfplumber."""
    rows = []
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            if tables:
                for tbl in tables:
                    for row in tbl:
                        if not row or len(row) < 3:
                            continue
                        cleaned = [str(cell).replace("\n", " ").strip() if cell else "" for cell in row]
                        # Skip header row
                        if any(k in cleaned[0].lower() for k in ["ngày", "ngay", "date", "stt"]):
                            continue
                        # Find date, amount, and description
                        date_val = next((c for c in cleaned if re.search(r"\d{2,4}[-/]\d{1,2}[-/]\d{2,4}", c)), "2026-12-01")
                        amt_candidates = [c for c in cleaned if re.fullmatch(r"[\d.,\s]+", c) and len(re.sub(r"\D", "", c)) >= 4]
                        if not amt_candidates:
                            continue
                        amt_val = float(re.sub(r"\D", "", amt_candidates[-1]))
                        desc_parts = [c for c in cleaned if c not in (date_val, amt_candidates[-1]) and len(c) > 3]
                        desc_val = " | ".join(desc_parts) if desc_parts else "Giao dịch từ PDF"
                        rows.append({
                            "Ngay": date_val,
                            "Ma_GD": f"PDF{len(rows)+1:03d}",
                            "So_Tien": amt_val,
                            "Noi_Dung_CK": desc_val,
                            "Nguoi_Chi": "Từ PDF",
                            "Phong_Ban": "Vận hành",
                            "Co_Hoa_Don": "Có",
                        })

            # Fallback: text line parsing if PDF has no bordered tables
            if not rows:
                text = page.extract_text() or ""
                for line in text.splitlines():
                    m = re.search(r"(\d{2,4}[-/]\d{1,2}[-/]\d{2,4})\s+(.+?)\s+([\d.,]{5,})$", line.strip())
                    if m:
                        rows.append({
                            "Ngay": m.group(1),
                            "Ma_GD": f"PDF{len(rows)+1:03d}",
                            "So_Tien": float(re.sub(r"\D", "", m.group(3))),
                            "Noi_Dung_CK": m.group(2).strip(),
                            "Nguoi_Chi": "Từ PDF",
                            "Phong_Ban": "Vận hành",
                            "Co_Hoa_Don": "Có",
                        })

    df_tx = pd.DataFrame(rows) if rows else pd.DataFrame(columns=["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Nguoi_Chi", "Phong_Ban", "Co_Hoa_Don"])
    df_budget = _zero_budget_from_template(default_budget_path)
    return df_tx, df_budget


def extract_receipt_with_gemini(image_bytes: bytes, mime_type: str, api_key: str, model: str = "gemini-2.5-flash") -> Optional[dict]:
    """Use Gemini Vision API to OCR an uploaded receipt image."""
    try:
        b64 = base64.b64encode(image_bytes).decode("utf-8")
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
        prompt = (
            "Đọc ảnh hóa đơn/biên lai chi phí này và trả về JSON duy nhất gồm các trường:\n"
            '{"ngay": "YYYY-MM-DD", "so_tien": 0, "noi_dung": "mô tả ngắn gọn nội dung mua/chi", "co_hoa_don": "Có hoặc Không"}'
        )
        payload = json.dumps({
            "contents": [{
                "parts": [
                    {"text": prompt},
                    {"inline_data": {"mime_type": mime_type, "data": b64}},
                ]
            }]
        }).encode("utf-8")
        req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json", "x-goog-api-key": api_key.strip()})
        with urllib.request.urlopen(req, timeout=20) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            raw_text = data["candidates"][0]["content"]["parts"][0]["text"]
            m = re.search(r"\{.*\}", raw_text, re.DOTALL)
            if m:
                return json.loads(m.group(0))
    except Exception:
        return None
    return None

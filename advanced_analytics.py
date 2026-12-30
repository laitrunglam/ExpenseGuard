import json
import re
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from engine import CATEGORIES, _call_gemini, strip_accents

CIT_RATE = 0.20  # Thuế suất thuế TNDN phổ thông 20%
LATE_INTEREST_DAILY = 0.0003  # 0.03%/ngày chậm nộp theo Luật Quản lý thuế


def _parse_date_safe(val: Any) -> Optional[datetime]:
    s = str(val or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s[:10], fmt)
        except ValueError:
            continue
    try:
        return pd.to_datetime(s).to_pydatetime()
    except Exception:
        return None


# ===========================================================================
# 1. LÁ CHẮN THUẾ TNDN & ĐÒI HÓA ĐƠN TỰ ĐỘNG (TAX LEAK SHIELD & INVOICE CHASER)
# ===========================================================================
def analyze_tax_shield(df_out: pd.DataFrame) -> Dict[str, Any]:
    """
    Quét rủi ro xuất toán chi phí khi quyết toán thuế TNDN (TT 96/2015/TT-BTC & NĐ 123/2020/NĐ-CP)
    và gom nhóm chứng từ thiếu theo từng nhân sự để tự động tạo thông điệp nhắc đòi hóa đơn.
    """
    valid = df_out[~df_out["Is_Excluded"]].copy()
    total_valid_vnd = float(valid["So_Tien"].sum()) if not valid.empty else 0.0

    risk_rows: List[Dict[str, Any]] = []
    missing_inv_rows: List[Dict[str, Any]] = []

    for _, r in valid.iterrows():
        amt = float(r["So_Tien"])
        desc = str(r["Noi_Dung_CK"])
        norm = strip_accents(desc)
        co_hd_raw = str(r["Co_Hoa_Don"]).strip()
        co_hd_norm = strip_accents(co_hd_raw)
        has_valid_inv = co_hd_norm.startswith("co")
        code = str(r["Ma_Nhom"])

        is_penalty = (code == "EXP-10" and "phat" in norm) or ("tien phat" in norm) or ("phat cham nop" in norm) or ("phat vi pham" in norm)
        is_cash_over_20m = amt >= 20_000_000 and any(k in norm for k in ["tien mat", "chi quy", "thu quy"])

        if is_penalty:
            risk_rows.append({
                "Ngay": r["Ngay"],
                "Ma_GD": r["Ma_GD"],
                "So_Tien": amt,
                "Noi_Dung_CK": desc,
                "Nguoi_Chi": r["Nguoi_Chi"],
                "Phong_Ban": r["Phong_Ban"],
                "Ma_Nhom": code,
                "Loai_Rui_Ro": "Tiền phạt hành chính / chậm nộp",
                "Can_Cu_Phap_Ly": "Điều 4 TT 96/2015/TT-BTC (Loại trừ vĩnh viễn)",
                "Thue_TNDN_Nguy_Co": round(amt * CIT_RATE),
                "Kha_Nang_Khac_Phuc": "Không thể khắc phục (Bắt buộc loại khỏi chi phí được trừ)",
                "Recoverable": False,
            })
        elif is_cash_over_20m:
            risk_rows.append({
                "Ngay": r["Ngay"],
                "Ma_GD": r["Ma_GD"],
                "So_Tien": amt,
                "Noi_Dung_CK": desc,
                "Nguoi_Chi": r["Nguoi_Chi"],
                "Phong_Ban": r["Phong_Ban"],
                "Ma_Nhom": code,
                "Loai_Rui_Ro": "Thanh toán tiền mặt từ 20 triệu đồng",
                "Can_Cu_Phap_Ly": "Điều 4 TT 96/2015 & NĐ 123/2020 (Thiếu chứng từ thanh toán không dùng tiền mặt)",
                "Thue_TNDN_Nguy_Co": round(amt * CIT_RATE),
                "Kha_Nang_Khac_Phuc": "Rủi ro cao – Cần kiểm tra lại UNC ngân hàng",
                "Recoverable": False,
            })
        elif not has_valid_inv:
            item = {
                "Ngay": r["Ngay"],
                "Ma_GD": r["Ma_GD"],
                "So_Tien": amt,
                "Noi_Dung_CK": desc,
                "Nguoi_Chi": r["Nguoi_Chi"] or "Chưa rõ",
                "Phong_Ban": r["Phong_Ban"] or "Vận hành",
                "Ma_Nhom": code,
                "Loai_Rui_Ro": "Thiếu hóa đơn GTGT điện tử hợp pháp",
                "Can_Cu_Phap_Ly": "Điều 4 TT 96/2015 & NĐ 123/2020/NĐ-CP",
                "Thue_TNDN_Nguy_Co": round(amt * CIT_RATE),
                "Kha_Nang_Khac_Phuc": "Thu hồi được nếu bổ sung HĐĐT trước kỳ chốt sổ",
                "Recoverable": True,
            }
            risk_rows.append(item)
            missing_inv_rows.append(item)

    df_risks = pd.DataFrame(risk_rows)
    total_risk_vnd = float(df_risks["So_Tien"].sum()) if not df_risks.empty else 0.0
    recoverable_cost_vnd = float(sum(x["So_Tien"] for x in missing_inv_rows))
    permanent_disallowed_vnd = total_risk_vnd - recoverable_cost_vnd

    cit_loss_risk_vnd = round(total_risk_vnd * CIT_RATE)
    recoverable_cit_vnd = round(recoverable_cost_vnd * CIT_RATE)
    late_fee_90d_vnd = round(cit_loss_risk_vnd * LATE_INTEREST_DAILY * 90)

    # Điểm an toàn thuế (0 - 100): phạt nặng gấp 1.6 lần tỷ trọng thông thường để cảnh báo sớm
    if total_valid_vnd > 0:
        risk_ratio = total_risk_vnd / total_valid_vnd
        count_penalty = min(18.0, len(risk_rows) * 1.1)
        raw_score = 100.0 - (risk_ratio * 140.0) - count_penalty
        tax_score = max(15, min(100, round(raw_score)))
    else:
        tax_score = 100

    if tax_score >= 85:
        score_label = "An toàn cao"
    elif tax_score >= 70:
        score_label = "Cần bổ sung chứng từ"
    else:
        score_label = "Rủi ro xuất toán cao"

    # Gom nhóm theo từng nhân sự để tạo phiếu nhắc đòi hóa đơn 1 chạm
    chasers: List[Dict[str, Any]] = []
    if missing_inv_rows:
        df_miss = pd.DataFrame(missing_inv_rows)
        for (person, dept), grp in df_miss.groupby(["Nguoi_Chi", "Phong_Ban"]):
            grp_sorted = grp.sort_values("So_Tien", ascending=False)
            tot_person = float(grp_sorted["So_Tien"].sum())
            tax_saved = round(tot_person * CIT_RATE)
            tx_lines = []
            for _, tx in grp_sorted.iterrows():
                tx_lines.append(
                    f"  - [{tx['Ma_GD']}] Ngày {tx['Ngay']}: {tx['So_Tien']:,.0f} đ — \"{tx['Noi_Dung_CK']}\""
                )
            msg_template = (
                f"Kính gửi anh/chị {person} (Bộ phận {dept}),\n\n"
                f"Phòng Kế toán đang rà soát chứng từ chi phí kỳ hiện tại trên hệ thống ExpenseGuard. "
                f"Hiện tại anh/chị còn {len(grp_sorted)} khoản chi với tổng số tiền {tot_person:,.0f} đ chưa có Hóa đơn GTGT điện tử (XML/PDF):\n"
                + "\n".join(tx_lines)
                + f"\n\nTheo Thông tư 96/2015/TT-BTC, nếu thiếu hóa đơn hợp pháp, công ty sẽ bị loại chi phí và mất thêm khoảng {tax_saved:,.0f} đ tiền thuế TNDN (20%). "
                f"Nhờ anh/chị liên hệ nhà cung cấp lấy hóa đơn điện tử xuất về MST công ty và gửi lại cho Kế toán trước 17h00 thứ Sáu tuần này.\n\n"
                f"Trân trọng cảm ơn,\nPhòng Kế toán – Tài chính"
            )
            chasers.append({
                "Nguoi_Chi": person,
                "Phong_Ban": dept,
                "So_Khoan_Thieu": int(len(grp_sorted)),
                "Tong_Tien_Thieu": tot_person,
                "Thue_Cuu_Duoc": tax_saved,
                "Danh_Sach_Ma_GD": ", ".join(grp_sorted["Ma_GD"].tolist()),
                "Chi_Tiet_Dong": grp_sorted.to_dict("records"),
                "Tin_Nhan_Mau": msg_template,
            })
        chasers.sort(key=lambda x: x["Tong_Tien_Thieu"], reverse=True)

    # Đếm các giao dịch đã khớp XML hợp lệ
    xml_matched_count = int(valid["Co_Hoa_Don"].astype(str).str.contains("XML", case=False, na=False).sum())

    return {
        "tax_score": tax_score,
        "score_label": score_label,
        "total_valid_vnd": total_valid_vnd,
        "total_risk_vnd": total_risk_vnd,
        "recoverable_cost_vnd": recoverable_cost_vnd,
        "permanent_disallowed_vnd": permanent_disallowed_vnd,
        "cit_loss_risk_vnd": cit_loss_risk_vnd,
        "recoverable_cit_vnd": recoverable_cit_vnd,
        "late_fee_90d_vnd": late_fee_90d_vnd,
        "risk_count": len(risk_rows),
        "missing_inv_count": len(missing_inv_rows),
        "xml_matched_count": xml_matched_count,
        "df_risks": df_risks,
        "chasers": chasers,
    }


def polish_chaser_with_gemini(
    chaser_item: Dict[str, Any],
    tone: str,
    deadline_str: str,
    api_key: str,
    model: str = "gemini-2.5-flash",
) -> str:
    """Dùng Gemini viết lại tin nhắn nhắc đòi hóa đơn theo văn phong lựa chọn (Zalo ngắn gọn / Email trang trọng / Yêu cầu khẩn)."""
    if not api_key:
        return chaser_item["Tin_Nhan_Mau"]
    lines_json = json.dumps(
        [
            {"ma_gd": r["Ma_GD"], "ngay": r["Ngay"], "so_tien": r["So_Tien"], "noi_dung": r["Noi_Dung_CK"]}
            for r in chaser_item["Chi_Tiet_Dong"]
        ],
        ensure_ascii=False,
    )
    prompt = (
        f"Bạn là Kế toán trưởng chuyên nghiệp. Hãy soạn tin nhắn gửi cho nhân sự '{chaser_item['Nguoi_Chi']}' "
        f"(Phòng {chaser_item['Phong_Ban']}) theo văn phong: '{tone}', hạn chót nộp chứng từ: '{deadline_str}'.\n"
        f"Danh sách khoản chi đang thiếu hóa đơn GTGT điện tử (tổng {chaser_item['Tong_Tien_Thieu']:,.0f} đ, "
        f"tương đương rủi ro mất {chaser_item['Thue_Cuu_Duoc']:,.0f} đ thuế TNDN 20%):\n{lines_json}\n\n"
        "Yêu cầu: Viết tiếng Việt tự nhiên, lịch sự nhưng dứt khoát, liệt kê rõ từng khoản (mã GD, ngày, số tiền, nội dung) để nhân viên copy gửi ngay qua Zalo hoặc Email."
    )
    res = _call_gemini(prompt, api_key, model=model, timeout=25)
    return res.strip() if res else chaser_item["Tin_Nhan_Mau"]


# ===========================================================================
# 2. ĐỐI CHIẾU HÓA ĐƠN ĐIỆN TỬ XML (CHUẨN TT 78/2021/TT-BTC & NĐ 123)
# ===========================================================================
def _xml_local_name(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


def parse_einvoice_xml(xml_bytes: bytes, filename: str = "hoadon.xml") -> Optional[Dict[str, Any]]:
    """
    Đọc file XML Hóa đơn điện tử chuẩn Tổng cục Thuế Việt Nam (TT78 / NĐ123).
    Hỗ trợ linh hoạt cả namespace và không namespace.
    """
    try:
        root = ET.fromstring(xml_bytes)
    except Exception:
        return None

    flat: Dict[str, str] = {}
    items_desc: List[str] = []
    seller_name = ""
    seller_mst = ""

    for elem in root.iter():
        lname = _xml_local_name(elem.tag)
        txt = (elem.text or "").strip()
        if lname == "NBan":
            for child in elem.iter():
                cname = _xml_local_name(child.tag)
                ctxt = (child.text or "").strip()
                if cname == "Ten" and ctxt and not seller_name:
                    seller_name = ctxt
                elif cname == "MST" and ctxt and not seller_mst:
                    seller_mst = ctxt
        elif lname == "THHDVu" and txt:
            items_desc.append(txt)
        elif txt and lname not in flat:
            flat[lname] = txt

    def _to_float(s: str) -> float:
        if not s:
            return 0.0
        try:
            return float(s.replace(",", ""))
        except ValueError:
            digits = re.sub(r"[^\d.]", "", s)
            return float(digits) if digits else 0.0

    shdon = flat.get("SHDon", "0001")
    khhdon = flat.get("KHHDon", "1C26TAA")
    nlap = flat.get("NLap", "")[:10]
    total_pay = _to_float(flat.get("TgTTTBSo", "")) or _to_float(flat.get("TgTCThue", ""))
    pre_tax = _to_float(flat.get("TgTCThue", ""))
    vat_amt = _to_float(flat.get("TgTThue", ""))
    mccqt = flat.get("MCCQT", "CQT-DA-CAP-MA")

    if total_pay <= 0:
        return None

    return {
        "File_XML": filename,
        "So_Hoa_Don": f"{khhdon}-{shdon}",
        "Ngay_Lap": nlap,
        "Nha_Cung_Cap": seller_name or "Nhà cung cấp HĐĐT",
        "MST_NCC": seller_mst or "0100000000",
        "Tien_Truoc_Thue": pre_tax,
        "Tien_Thue_GTGT": vat_amt,
        "Tong_Thanh_Toan": total_pay,
        "Noi_Dung_Hang_Hoa": "; ".join(items_desc[:3]) if items_desc else "Dịch vụ theo hóa đơn điện tử",
        "Ma_CQT": mccqt,
    }


def match_xml_invoices_to_transactions(
    invoices: List[Dict[str, Any]], df_tx: pd.DataFrame
) -> List[Dict[str, Any]]:
    """
    Đối chiếu danh sách Hóa đơn điện tử XML với bảng giao dịch ngân hàng dựa trên:
    1) Khớp số tiền thanh toán (±1% hoặc bằng chính xác)
    2) Độ lệch ngày lập hóa đơn và ngày chuyển khoản (ưu tiên <= 10 ngày)
    3) Độ tương đồng từ khóa nội dung hàng hóa / nhà cung cấp
    """
    used_gids = set()
    matches: List[Dict[str, Any]] = []

    for inv in invoices:
        inv_amt = float(inv["Tong_Thanh_Toan"])
        inv_dt = _parse_date_safe(inv["Ngay_Lap"])
        inv_words = set(strip_accents(inv["Noi_Dung_Hang_Hoa"] + " " + inv["Nha_Cung_Cap"]).split())

        best_row = None
        best_score = -1.0
        best_note = ""

        for _, tx in df_tx.iterrows():
            gid = str(tx.get("Ma_GD", ""))
            if gid in used_gids:
                continue
            tx_amt = float(tx.get("So_Tien", 0))
            if tx_amt <= 0:
                continue

            diff_ratio = abs(tx_amt - inv_amt) / max(inv_amt, 1.0)
            if diff_ratio > 0.02:  # chỉ xét chênh lệch tối đa 2%
                continue

            score = 70.0 if diff_ratio == 0 else 55.0
            tx_dt = _parse_date_safe(tx.get("Ngay", ""))
            day_gap = abs((tx_dt - inv_dt).days) if (tx_dt and inv_dt) else 3
            if day_gap <= 10:
                score += max(0.0, 20.0 - day_gap * 1.5)

            tx_words = set(strip_accents(str(tx.get("Noi_Dung_CK", ""))).split())
            overlap = len([w for w in (inv_words & tx_words) if len(w) >= 3])
            score += min(15.0, overlap * 4.0)

            # Ưu tiên khớp vào những dòng đang thiếu hóa đơn
            if not strip_accents(str(tx.get("Co_Hoa_Don", ""))).startswith("co"):
                score += 8.0

            if score > best_score:
                best_score = score
                best_row = tx
                best_note = f"Khớp số tiền ({tx_amt:,.0f} đ), lệch {day_gap} ngày"

        if best_row is not None:
            gid = str(best_row["Ma_GD"])
            used_gids.add(gid)
            prev_hd = str(best_row.get("Co_Hoa_Don", "Không"))
            matches.append({
                **inv,
                "Ma_GD_Khop": gid,
                "Ngay_CK": str(best_row.get("Ngay", "")),
                "Noi_Dung_CK": str(best_row.get("Noi_Dung_CK", "")),
                "Trang_Thai_Cu": prev_hd,
                "Do_Chinh_Xac_Khop": f"{min(99, round(best_score))}%",
                "Ket_Qua_Doi_Chieu": f"Đã khớp {gid} ({best_note})",
                "Da_Khop": True,
            })
        else:
            matches.append({
                **inv,
                "Ma_GD_Khop": "–",
                "Ngay_CK": "–",
                "Noi_Dung_CK": "Không tìm thấy giao dịch tương ứng",
                "Trang_Thai_Cu": "–",
                "Do_Chinh_Xac_Khop": "0%",
                "Ket_Qua_Doi_Chieu": "Hóa đơn treo (Chưa có giao dịch chi tương ứng)",
                "Da_Khop": False,
            })

    return matches


def generate_adaptive_sample_xmls(df_tx: pd.DataFrame, static_xml_dir: str) -> List[Dict[str, Any]]:
    """
    Ưu tiên nạp 3 file XML mẫu tĩnh nếu khớp được với báo cáo hiện tại (như bộ 100 GD mẫu).
    Nếu người dùng đang mở một báo cáo khác (VD: F&B tháng 12, PDF hoặc file riêng), tự động
    sinh bộ hóa đơn XML mẫu chuẩn Thông tư 78 bám sát các giao dịch đang thiếu hóa đơn của báo cáo đó
    để người dùng thử nghiệm thấy ngay luồng khớp 3 chiều hoạt động thực tế.
    """
    import glob
    import os

    static_parsed: List[Dict[str, Any]] = []
    if os.path.isdir(static_xml_dir):
        for xp in sorted(glob.glob(os.path.join(static_xml_dir, "*.xml"))):
            with open(xp, "rb") as f:
                p = parse_einvoice_xml(f.read(), os.path.basename(xp))
                if p:
                    static_parsed.append(p)

    if static_parsed:
        test_m = match_xml_invoices_to_transactions(static_parsed, df_tx)
        if sum(1 for m in test_m if m["Da_Khop"]) == len(static_parsed):
            return static_parsed

    # Sinh XML mẫu chuẩn TT78 khớp thông minh với các giao dịch thiếu HĐ (hoặc hợp lệ) của báo cáo đang mở
    if df_tx is None or df_tx.empty:
        return static_parsed

    from xml.sax.saxutils import escape as _xml_esc

    candidates = []
    for _, r in df_tx.iterrows():
        desc_norm = strip_accents(str(r.get("Noi_Dung_CK", "")))
        if any(k in desc_norm for k in ["noi bo", "tam ung", "chuyen tien sang tk", "dieu chuyen von"]):
            continue
        amt = float(r.get("So_Tien", 0) or 0)
        if amt <= 0:
            continue
        is_missing = not strip_accents(str(r.get("Co_Hoa_Don", "Có"))).startswith("co")
        candidates.append((0 if is_missing else 1, -amt, r))

    candidates.sort(key=lambda x: (x[0], x[1]))
    picked = [c[2] for c in candidates[:3]]

    vendors = [
        ("CÔNG TY TNHH DỊCH VỤ VÀ THƯƠNG MẠI MINH PHÁT VIỆT NAM", "0108945123", "1C26TMP"),
        ("CÔNG TY CỔ PHẦN GIẢI PHÁP CÔNG NGHỆ VÀ TRUYỀN THÔNG SỐ", "0107623981", "1C26TTS"),
        ("CÔNG TY TNHH CUNG ỨNG VẬT TƯ VÀ ẨM THỰC Á CHÂU", "0106512890", "1C26TAC"),
    ]
    adaptive_list: List[Dict[str, Any]] = []
    for i, r in enumerate(picked):
        total_pay = round(float(r.get("So_Tien", 0)))
        pre_tax = round(total_pay / 1.08)
        vat = total_pay - pre_tax
        v_name, v_mst, v_kh = vendors[i % len(vendors)]
        shd = f"00{241 + i}"
        nlap = _xml_esc(str(r.get("Ngay", "2026-12-03"))[:10])
        desc = _xml_esc(str(r.get("Noi_Dung_CK", "Dịch vụ theo hóa đơn điện tử")))
        v_name_esc = _xml_esc(v_name)
        xml_str = (
            f'<?xml version="1.0" encoding="UTF-8"?>\n'
            f'<HDon><DLHDon><TTChung><PBan>2.0.1</PBan><THDon>Hóa đơn giá trị gia tăng</THDon>'
            f'<KHHDon>{v_kh}</KHHDon><SHDon>{shd}</SHDon><NLap>{nlap}</NLap><DVTTe>VND</DVTTe></TTChung>'
            f'<NDHDon><NBan><Ten>{v_name_esc}</Ten><MST>{v_mst}</MST></NBan>'
            f'<DSHHDVu><HHDVu><STT>1</STT><THHDVu>{desc}</THHDVu></HHDVu></DSHHDVu>'
            f'<TToan><TgTCThue>{pre_tax}</TgTCThue><TgTThue>{vat}</TgTThue><TgTTTBSo>{total_pay}</TgTTTBSo></TToan>'
            f'</NDHDon></DLHDon><MCCQT>M1-26-DEMO-{shd}</MCCQT></HDon>'
        )
        parsed = parse_einvoice_xml(xml_str.encode("utf-8"), f"HD_XML_Mau_{i+1}.xml")
        if parsed:
            adaptive_list.append(parsed)

    return adaptive_list or static_parsed


# ===========================================================================
# 3. PHÁT HIỆN XÉ NHỎ LÁCH HẠN MỨC & RÒ RỈ CHI PHÍ NGẦM (ANTI-STRUCTURING)
# ===========================================================================
def detect_structuring_and_leaks(
    df_out: pd.DataFrame, high_value_threshold: float = 10_000_000
) -> Dict[str, Any]:
    """
    Phát hiện 2 nhóm rủi ro kiểm soát nội bộ mà phần mềm kế toán truyền thống bỏ sót:
    A) Xé nhỏ giao dịch (Structuring / Split-Bill Evasion): Cùng 1 người chi + cùng 1 nhóm chi phí,
       mỗi lệnh đều < ngưỡng bắt buộc duyệt (VD: 10 triệu), nhưng tổng trong cửa sổ 7 ngày liên tiếp >= ngưỡng duyệt.
    B) Rò rỉ chi phí ngầm: SaaS/phần mềm phân mảnh & chi lẻ không hóa đơn lặp lại nhiều lần.
    """
    valid = df_out[~df_out["Is_Excluded"]].copy()
    if valid.empty:
        return {"structuring_alerts": [], "saas_summary": {}, "repeat_no_inv": pd.DataFrame()}

    valid["_dt"] = valid["Ngay"].apply(_parse_date_safe)
    # Chỉ xét biến phí & công cụ mua sắm (loại trừ lương EXP-01, mặt bằng cố định EXP-02, phí NH EXP-09, lệ phí thuế EXP-10)
    monitored_cats = {"EXP-03", "EXP-04", "EXP-05", "EXP-06", "EXP-07", "EXP-08"}
    sub = valid[
        (valid["Ma_Nhom"].isin(monitored_cats))
        & (valid["So_Tien"] < high_value_threshold)
        & (valid["So_Tien"] >= high_value_threshold * 0.06)
        & (valid["_dt"].notna())
    ].copy()

    structuring_alerts: List[Dict[str, Any]] = []

    for (person, cat_code), grp in sub.groupby(["Nguoi_Chi", "Ma_Nhom"]):
        if len(grp) < 2:
            continue
        grp_s = grp.sort_values("_dt").reset_index(drop=True)
        best_cluster = None
        best_sum = 0.0

        for i in range(len(grp_s)):
            start_dt = grp_s.loc[i, "_dt"]
            end_limit = start_dt + timedelta(days=6)
            win = grp_s[(grp_s["_dt"] >= start_dt) & (grp_s["_dt"] <= end_limit)]
            w_sum = float(win["So_Tien"].sum())
            if len(win) >= 2 and w_sum >= high_value_threshold and w_sum > best_sum:
                best_sum = w_sum
                best_cluster = win

        if best_cluster is not None:
            d_min = best_cluster["_dt"].min().strftime("%Y-%m-%d")
            d_max = best_cluster["_dt"].max().strftime("%Y-%m-%d")
            span_days = max(1, (best_cluster["_dt"].max() - best_cluster["_dt"].min()).days + 1)
            over_pct = round((best_sum / high_value_threshold - 1.0) * 100, 1)
            severity = "Cao" if (best_sum >= high_value_threshold * 1.3 or len(best_cluster) >= 4) else "Trung bình"
            dept = str(best_cluster["Phong_Ban"].iloc[0])
            structuring_alerts.append({
                "Nguoi_Chi": person,
                "Phong_Ban": dept,
                "Ma_Nhom": cat_code,
                "Ten_Nhom": CATEGORIES.get(cat_code, {}).get("name", cat_code),
                "So_Giao_Dich_Nho": int(len(best_cluster)),
                "Khoang_Thoi_Gian": f"{d_min} → {d_max} ({span_days} ngày)",
                "Tong_Cong_Don": best_sum,
                "Trung_Binh_Lenh": round(best_sum / len(best_cluster)),
                "Vuot_Nguong_%": over_pct,
                "Muc_Do": severity,
                "Danh_Sach_GD": ", ".join(best_cluster["Ma_GD"].tolist()),
                "Chi_Tiet": best_cluster[["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Co_Hoa_Don"]].to_dict("records"),
            })

    structuring_alerts.sort(key=lambda x: x["Tong_Cong_Don"], reverse=True)

    # B1. Phân tích SaaS / Cloud / Công cụ định kỳ (EXP-05 + từ khóa phần mềm/thuê bao)
    saas_kw = r"(aws|cloud|misa|zoom|google workspace|chatgpt|jira|notion|ssl|ten mien|canva|figma|github|microsoft|adobe)"
    saas_mask = valid.apply(
        lambda r: bool(re.search(saas_kw, strip_accents(str(r["Noi_Dung_CK"])))), axis=1
    )
    df_saas = valid[saas_mask][["Ngay", "Ma_GD", "So_Tien", "Noi_Dung_CK", "Nguoi_Chi", "Phong_Ban"]].copy()
    monthly_saas = float(df_saas["So_Tien"].sum()) if not df_saas.empty else 0.0
    saas_summary = {
        "count": int(len(df_saas)),
        "monthly_vnd": monthly_saas,
        "annualized_vnd": monthly_saas * 12,
        "df_saas": df_saas.sort_values("So_Tien", ascending=False) if not df_saas.empty else df_saas,
    }

    # B2. Nhân sự / bộ phận chi lẻ không hóa đơn lặp lại (>= 2 lần trong kỳ)
    no_inv = valid[~valid["Co_Hoa_Don"].astype(str).apply(lambda s: strip_accents(s).startswith("co"))]
    if not no_inv.empty:
        rep_grp = (
            no_inv.groupby(["Nguoi_Chi", "Phong_Ban"])
            .agg(
                So_Lan_Khong_HD=("Ma_GD", "count"),
                Tong_Tien=("So_Tien", "sum"),
                Cac_Ma_GD=("Ma_GD", lambda s: ", ".join(s.tolist())),
            )
            .reset_index()
        )
        rep_grp = rep_grp[rep_grp["So_Lan_Khong_HD"] >= 2].sort_values("Tong_Tien", ascending=False)
    else:
        rep_grp = pd.DataFrame()

    return {
        "structuring_alerts": structuring_alerts,
        "saas_summary": saas_summary,
        "repeat_no_inv": rep_grp,
    }


# ===========================================================================
# 4. GIẢ LẬP KỊCH BẢN CFO (WHAT-IF SIMULATOR & 6-MONTH CASH RUNWAY)
# ===========================================================================
ADJUSTABLE_CATS = ["EXP-03", "EXP-04", "EXP-05", "EXP-06", "EXP-07", "EXP-08"]


def simulate_what_if_runway(
    df_out: pd.DataFrame,
    cash_on_hand: float,
    monthly_revenue: float,
    revenue_delta_pct: float,
    cat_adjustments_pct: Dict[str, float],
    months: int = 6,
) -> Dict[str, Any]:
    """
    Tính toán dòng tiền 6 tháng tới giữa:
    - Kịch bản Cơ sở (Giữ nguyên tốc độ chi tiêu hiện tại)
    - Kịch bản Điều hành CFO (Sau khi áp dụng tỷ lệ cắt giảm/điều chỉnh từng nhóm chi phí & biến động doanh thu)
    """
    valid = df_out[~df_out["Is_Excluded"]].copy()
    cat_actual = valid.groupby("Ma_Nhom")["So_Tien"].sum().to_dict() if not valid.empty else {}

    baseline_total_cost = float(sum(cat_actual.values()))
    optimized_total_cost = 0.0
    cat_breakdown: List[Dict[str, Any]] = []

    for code, info in CATEGORIES.items():
        cur_amt = float(cat_actual.get(code, 0.0))
        adj_pct = float(cat_adjustments_pct.get(code, 0.0))
        new_amt = max(0.0, cur_amt * (1.0 + adj_pct / 100.0))
        saved = cur_amt - new_amt
        optimized_total_cost += new_amt
        cat_breakdown.append({
            "Ma_Nhom": code,
            "Ten_Nhom": info["name"],
            "Loai_Chi_Phi": info["type"],
            "Chi_Hien_Tai": cur_amt,
            "Dieu_Chinh_%": adj_pct,
            "Chi_Kich_Ban_Moi": round(new_amt),
            "Tiet_Kiem_Thang": round(saved),
        })

    sim_revenue = max(0.0, monthly_revenue * (1.0 + revenue_delta_pct / 100.0))
    monthly_savings = baseline_total_cost - optimized_total_cost

    base_net_cf = monthly_revenue - baseline_total_cost
    opt_net_cf = sim_revenue - optimized_total_cost

    def _calc_runway(cash: float, net_cf: float) -> Tuple[float, str]:
        if net_cf >= 0:
            return 99.0, "Dòng tiền dương (Tự chủ)"
        burn = abs(net_cf)
        rw = cash / burn if burn > 0 else 99.0
        return round(rw, 1), f"{rw:.1f} tháng"

    base_rw_num, base_rw_txt = _calc_runway(cash_on_hand, base_net_cf)
    opt_rw_num, opt_rw_txt = _calc_runway(cash_on_hand, opt_net_cf)

    timeline_rows: List[Dict[str, Any]] = []
    bal_base = float(cash_on_hand)
    bal_opt = float(cash_on_hand)

    timeline_rows.append({
        "Ky": "Hiện tại",
        "Thu_Tu": 0,
        "Kich_Ban": "Kịch bản giữ nguyên",
        "So_Du_Tien_Mat": bal_base,
        "Trieu_VND": round(bal_base / 1e6, 2),
    })
    timeline_rows.append({
        "Ky": "Hiện tại",
        "Thu_Tu": 0,
        "Kich_Ban": "Kịch bản tối ưu CFO",
        "So_Du_Tien_Mat": bal_opt,
        "Trieu_VND": round(bal_opt / 1e6, 2),
    })

    for m in range(1, months + 1):
        bal_base = bal_base + base_net_cf
        bal_opt = bal_opt + opt_net_cf
        label = f"Tháng +{m}"
        timeline_rows.append({
            "Ky": label,
            "Thu_Tu": m,
            "Kich_Ban": "Kịch bản giữ nguyên",
            "So_Du_Tien_Mat": bal_base,
            "Trieu_VND": round(bal_base / 1e6, 2),
        })
        timeline_rows.append({
            "Ky": label,
            "Thu_Tu": m,
            "Kich_Ban": "Kịch bản tối ưu CFO",
            "So_Du_Tien_Mat": bal_opt,
            "Trieu_VND": round(bal_opt / 1e6, 2),
        })

    return {
        "baseline_cost": baseline_total_cost,
        "optimized_cost": optimized_total_cost,
        "monthly_savings": monthly_savings,
        "six_month_savings": monthly_savings * months,
        "sim_revenue": sim_revenue,
        "base_net_cf": base_net_cf,
        "opt_net_cf": opt_net_cf,
        "base_runway_num": base_rw_num,
        "base_runway_label": base_rw_txt,
        "opt_runway_num": opt_rw_num,
        "opt_runway_label": opt_rw_txt,
        "ending_cash_base": bal_base,
        "ending_cash_opt": bal_opt,
        "df_timeline": pd.DataFrame(timeline_rows),
        "df_breakdown": pd.DataFrame(cat_breakdown),
    }


def ai_recommend_cost_cuts(
    target_saving_vnd: float,
    df_out: pd.DataFrame,
    df_b: pd.DataFrame,
    structuring_alerts: List[Dict[str, Any]],
    api_key: str,
    model: str = "gemini-2.5-flash",
) -> str:
    """Dùng Gemini 2.5 Flash đề xuất kế hoạch cắt giảm chi phí cụ thể để đạt mục tiêu tiết kiệm tháng."""
    if not api_key:
        return "Chưa kết nối GEMINI_API_KEY để tạo khuyến nghị tối ưu."

    b_ctx = df_b[["Ma_Nhom", "Ten_Nhom", "Han_Muc_VND", "Thuc_Chi", "Ty_Le_%", "Canh_Bao"]].to_dict("records")
    anom_ctx = df_out[df_out["Anomaly"]][["Ma_GD", "So_Tien", "Noi_Dung_CK", "Ma_Nhom"]].to_dict("records")
    struct_ctx = [
        {
            "nguoi_chi": s["Nguoi_Chi"],
            "nhom": s["Ten_Nhom"],
            "so_gd": s["So_Giao_Dich_Nho"],
            "tong_tien": s["Tong_Cong_Don"],
        }
        for s in structuring_alerts[:4]
    ]
    prompt = (
        f"Bạn là Giám đốc Tài chính (CFO) dày dạn kinh nghiệm cho doanh nghiệp SME. "
        f"Ban Giám đốc đặt mục tiêu cắt giảm tối thiểu {target_saving_vnd:,.0f} đ/tháng nhưng KHÔNG ĐƯỢC cắt giảm lương cứng nhân sự (EXP-01).\n\n"
        f"Dữ liệu thực chi hiện tại:\n"
        f"- Tổng hợp theo nhóm: {json.dumps(b_ctx, ensure_ascii=False)}\n"
        f"- Các giao dịch đột biến (Anomaly): {json.dumps(anom_ctx, ensure_ascii=False)}\n"
        f"- Các cụm nghi vấn xé nhỏ lách hạn mức duyệt: {json.dumps(struct_ctx, ensure_ascii=False)}\n\n"
        "Hãy lập Phương án Cắt giảm & Kiểm soát 4 điểm ngắn gọn, thực chiến bằng tiếng Việt:\n"
        "1. Chỉ rõ cắt bao nhiêu % (và tương đương bao nhiêu tiền) ở từng nhóm cụ thể để cộng lại đạt/vượt mục tiêu.\n"
        "2. Biện pháp khóa chặt các khoản chi đột biến và xé nhỏ lách duyệt.\n"
        "3. Tác động dự kiến tới vận hành và cách giảm thiểu rủi ro."
    )
    res = _call_gemini(prompt, api_key, model=model, timeout=28)
    return res if res else "Không thể kết nối Gemini API để sinh phương án tối ưu."

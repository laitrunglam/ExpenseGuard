import glob
import os
import time
import pandas as pd
from engine import process_expenses
from advanced_analytics import (
    analyze_tax_shield,
    detect_structuring_and_leaks,
    match_xml_invoices_to_transactions,
    parse_einvoice_xml,
    simulate_what_if_runway,
)
from exporter import export_formatted_excel

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_PATH = os.path.join(BASE_DIR, "data", "chi_phi_mau.xlsx")
XML_DIR = os.path.join(BASE_DIR, "data", "xml_mau")


def run_verification():
    df_tx = pd.read_excel(DATA_PATH, sheet_name="Giao_Dich_Chi")
    df_budget = pd.read_excel(DATA_PATH, sheet_name="Ngan_Sach")

    t0 = time.perf_counter()
    df_out, df_b = process_expenses(df_tx, df_budget, confidence_threshold=0.85, high_value_threshold=10_000_000)
    elapsed_ms = (time.perf_counter() - t0) * 1000

    df_eval = df_out.copy()
    df_eval["Nhan_Chuan_Test"] = df_tx["Nhan_Chuan_Test"]

    # TC-01..TC-05: Core Hybrid AI + Budget + Anomaly
    tc1_row = df_eval[df_eval["Ma_GD"] == "GD007"].iloc[0]
    tc1_pass = (tc1_row["Ma_Nhom"] == "EXP-02") and (tc1_row["Confidence"] >= 0.95)

    tc2_row = df_eval[df_eval["Ma_GD"] == "GD022"].iloc[0]
    tc2_pass = (tc2_row["Ma_Nhom"] == "EXP-04") and (tc2_row["Confidence"] < 0.85) and bool(tc2_row["Can_Nguoi_Duyet"])

    tc3_rows = df_eval[df_eval["Nhan_Chuan_Test"] == "EXCLUDED_INTERNAL"]
    tc3_pass = all(tc3_rows["Ma_Nhom"] == "EXCLUDED_INTERNAL") and all(tc3_rows["Is_Excluded"])

    exp04_b = df_b[df_b["Ma_Nhom"] == "EXP-04"].iloc[0]
    exp03_b = df_b[df_b["Ma_Nhom"] == "EXP-03"].iloc[0]
    tc4_pass = ("Vàng" in exp04_b["Canh_Bao"]) and ("Đỏ" in exp03_b["Canh_Bao"])

    anom_ids = set(df_eval[df_eval["Anomaly"]]["Ma_GD"].tolist())
    tc5_pass = ("GD017" in anom_ids) and ("GD036" in anom_ids)

    # TC-06: Tax Leak Shield & Employee Invoice Chaser
    tax_info = analyze_tax_shield(df_out)
    tc6_pass = (
        tax_info["cit_loss_risk_vnd"] > 0
        and tax_info["recoverable_cit_vnd"] > 0
        and len(tax_info["chasers"]) >= 5
        and 15 <= tax_info["tax_score"] <= 95
    )

    # TC-07: TT78 XML E-Invoice Parsing & 3-Way Matching
    xml_invs = []
    for xp in sorted(glob.glob(os.path.join(XML_DIR, "*.xml"))):
        with open(xp, "rb") as f:
            parsed = parse_einvoice_xml(f.read(), os.path.basename(xp))
            if parsed:
                xml_invs.append(parsed)
    xml_matches = match_xml_invoices_to_transactions(xml_invs, df_tx)
    matched_gids = {m["Ma_GD_Khop"] for m in xml_matches if m["Da_Khop"]}
    tc7_pass = len(xml_invs) == 3 and {"GD082", "GD018", "GD004"}.issubset(matched_gids)

    # TC-08: Anti-Structuring (7-Day Split-Bill Evasion Detector) & SaaS Audit
    leak_info = detect_structuring_and_leaks(df_out, high_value_threshold=10_000_000)
    struct_alerts = leak_info["structuring_alerts"]
    struct_people = {a["Nguoi_Chi"] for a in struct_alerts}
    tc8_pass = len(struct_alerts) >= 2 and ("LanMKT" in struct_people) and leak_info["saas_summary"]["count"] >= 4

    # TC-09: CFO What-If Runway Simulator & Multi-Sheet Formatted Excel Export
    sim = simulate_what_if_runway(
        df_out=df_out,
        cash_on_hand=800_000_000,
        monthly_revenue=300_000_000,
        revenue_delta_pct=0,
        cat_adjustments_pct={"EXP-03": -30, "EXP-04": -30, "EXP-06": -20},
        months=6,
    )
    xlsx_bytes = export_formatted_excel(df_out, df_b, tax_info=tax_info, structuring_alerts=struct_alerts)
    tc9_pass = (
        sim["monthly_savings"] > 30_000_000
        and sim["ending_cash_opt"] > sim["ending_cash_base"]
        and len(xlsx_bytes) > 10_000
    )

    eval_subset = df_eval[~df_eval["Nhan_Chuan_Test"].isin(["CAN_DUYET"])]
    correct = int((eval_subset["Ma_Nhom"] == eval_subset["Nhan_Chuan_Test"]).sum())
    total_eval = len(eval_subset)
    acc_pct = correct / total_eval * 100

    print("=== KET QUA KIEM THU TU DONG (ExpenseGuard v2.0) ===")
    print(f"Tong giao dich xu ly : {len(df_eval)} dong | Thoi gian: {elapsed_ms:.1f} ms")
    print(f"Do chinh xac tong the: {correct}/{total_eval} dong ({acc_pct:.1f}%)")
    print(f"Diem an toan thue    : {tax_info['tax_score']}/100 | Thue TNDN nguy co mat: {tax_info['cit_loss_risk_vnd']:,.0f} d")
    print(f"Cum nghi van xe nho  : {len(struct_alerts)} cum -> {[a['Nguoi_Chi'] + ':' + a['Ma_Nhom'] for a in struct_alerts]}")
    print(f"Khop XML HDDT mau    : {len(matched_gids)}/3 hoa don -> {sorted(matched_gids)}")
    print("\n--- CHI TIET 9 TEST CASES ---")
    all_tcs = [
        ("TC-01 (Giao dich ro nghia EVN)", tc1_pass),
        ("TC-02 (Viet tat mo ho grab+an trua)", tc2_pass),
        ("TC-03 (Loc chuyen khoan noi bo)", tc3_pass),
        ("TC-04 (Canh bao Vang & Do)", tc4_pass),
        ("TC-05 (Phat hien Anomaly dot bien)", tc5_pass),
        ("TC-06 (La chan Thue TNDN & Doi HD)", tc6_pass),
        ("TC-07 (Doi chieu XML HDDT TT78)", tc7_pass),
        ("TC-08 (Chong xe nho lach han muc)", tc8_pass),
        ("TC-09 (Gia lap CFO Runway & Excel)", tc9_pass),
    ]
    for name, ok in all_tcs:
        print(f"{name:<38}: {'PASS' if ok else 'FAIL'}")

    if not all(ok for _, ok in all_tcs):
        raise SystemExit(1)


if __name__ == "__main__":
    run_verification()

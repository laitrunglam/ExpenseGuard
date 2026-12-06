import os
import time
import pandas as pd
from engine import process_expenses

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_PATH = os.path.join(BASE_DIR, "data", "chi_phi_mau.xlsx")


def run_verification():
    df_tx = pd.read_excel(DATA_PATH, sheet_name="Giao_Dich_Chi")
    df_budget = pd.read_excel(DATA_PATH, sheet_name="Ngan_Sach")

    t0 = time.perf_counter()
    df_out, df_b = process_expenses(df_tx, df_budget, confidence_threshold=0.85, high_value_threshold=10_000_000)
    elapsed_ms = (time.perf_counter() - t0) * 1000

    # Merge ground truth column ONLY for evaluation
    df_eval = df_out.copy()
    df_eval["Nhan_Chuan_Test"] = df_tx["Nhan_Chuan_Test"]

    # TC-01: Clear description ('Thanh toan tien dien EVN thang 11') -> EXP-02, conf >= 0.95
    tc1_row = df_eval[df_eval["Ma_GD"] == "GD007"].iloc[0]
    tc1_pass = (tc1_row["Ma_Nhom"] == "EXP-02") and (tc1_row["Confidence"] >= 0.95)

    # TC-02: Abbreviated ambiguous ('Ck a Hung grab + an trua doi tac') -> EXP-04, conf < 0.85 & flagged
    tc2_row = df_eval[df_eval["Ma_GD"] == "GD022"].iloc[0]
    tc2_pass = (tc2_row["Ma_Nhom"] == "EXP-04") and (tc2_row["Confidence"] < 0.85) and bool(tc2_row["Can_Nguoi_Duyet"])

    # TC-03: Internal transfer ('Chuyen tien noi bo sang TK Techcombank cong ty') -> EXCLUDED_INTERNAL
    tc3_rows = df_eval[df_eval["Nhan_Chuan_Test"] == "EXCLUDED_INTERNAL"]
    tc3_pass = all(tc3_rows["Ma_Nhom"] == "EXCLUDED_INTERNAL") and all(tc3_rows["Is_Excluded"])

    # TC-04: Budget threshold alerts (Yellow 80-100% and Red >100%)
    exp04_b = df_b[df_b["Ma_Nhom"] == "EXP-04"].iloc[0]
    exp03_b = df_b[df_b["Ma_Nhom"] == "EXP-03"].iloc[0]
    tc4_pass = ("Vàng" in exp04_b["Canh_Bao"]) and ("Đỏ" in exp03_b["Canh_Bao"])

    # TC-05: Anomaly detection (GD017 Marketing 19.5M and GD036 Outsource 24M)
    anom_ids = set(df_eval[df_eval["Anomaly"]]["Ma_GD"].tolist())
    tc5_pass = ("GD017" in anom_ids) and ("GD036" in anom_ids)

    # Overall accuracy on labeled rows (excluding CAN_DUYET vague ones)
    eval_subset = df_eval[~df_eval["Nhan_Chuan_Test"].isin(["CAN_DUYET"])]
    correct = int((eval_subset["Ma_Nhom"] == eval_subset["Nhan_Chuan_Test"]).sum())
    total_eval = len(eval_subset)
    acc_pct = correct / total_eval * 100

    print("=== KET QUA KIEM THU TU DONG (ExpenseGuard PoC) ===")
    print(f"Tong giao dich xu ly : {len(df_eval)} dong")
    print(f"Thoi gian xu ly      : {elapsed_ms:.2f} ms ({elapsed_ms/1000:.3f} giay)")
    print(f"Do chinh xac tong the: {correct}/{total_eval} dong ({acc_pct:.1f}%)")
    print(f"So dong can duyet    : {int(df_eval['Can_Nguoi_Duyet'].sum())} dong (Human-in-the-loop)")
    n_int = int((df_eval["Ma_Nhom"] == "EXCLUDED_INTERNAL").sum())
    n_adv = int((df_eval["Ma_Nhom"] == "EXCLUDED_ADVANCE").sum())
    n_dup = int((df_eval["Ma_Nhom"] == "EXCLUDED_DUPLICATE").sum())
    print(f"So dong bi loai tru  : {int(df_eval['Is_Excluded'].sum())} dong ({n_int} noi bo, {n_adv} tam ung, {n_dup} trung)")
    print(f"So dong Anomaly      : {len(anom_ids)} dong -> {sorted(anom_ids)}")
    print(f"So dong thieu HD/Phat: {int(df_eval['Hop_Le_Thue'].str.startswith('Không (').sum())} dong")
    print("\n--- CHI TIET 5 TEST CASES ---")
    print(f"TC-01 (Giao dich ro nghia EVN)      : {'PASS' if tc1_pass else 'FAIL'} | {tc1_row['Ma_Nhom']} (conf={tc1_row['Confidence']})")
    print(f"TC-02 (Viet tat mo ho grab+an trua) : {'PASS' if tc2_pass else 'FAIL'} | {tc2_row['Ma_Nhom']} (conf={tc2_row['Confidence']}, review={tc2_row['Can_Nguoi_Duyet']})")
    print(f"TC-03 (Loc chuyen khoan noi bo)     : {'PASS' if tc3_pass else 'FAIL'} | {len(tc3_rows)}/{len(tc3_rows)} dong bi loai tru")
    print(f"TC-04 (Canh bao Vang & Do)          : {'PASS' if tc4_pass else 'FAIL'} | EXP-04={exp04_b['Ty_Le_%']}% ({exp04_b['Canh_Bao']}), EXP-03={exp03_b['Ty_Le_%']}% ({exp03_b['Canh_Bao']})")
    print(f"TC-05 (Phat hien Anomaly dot bien)  : {'PASS' if tc5_pass else 'FAIL'} | {sorted(anom_ids)}")


if __name__ == "__main__":
    run_verification()

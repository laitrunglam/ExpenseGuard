import io
from typing import Any, Dict, List, Optional
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def export_formatted_excel(
    df_out: pd.DataFrame,
    df_b: pd.DataFrame,
    tax_info: Optional[Dict[str, Any]] = None,
    structuring_alerts: Optional[List[Dict[str, Any]]] = None,
) -> bytes:
    """Export Bao_Cao_Ngan_Sach, Ket_Qua_Phan_Loai, and Rui_Ro_Thue_Kiem_Soat to a formatted .xlsx file."""
    buf = io.BytesIO()
    sheet_names = ["Bao_Cao_Ngan_Sach", "Ket_Qua_Phan_Loai"]

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_b_exp = df_b[["Ma_Nhom", "Ten_Nhom", "Phong_Ban", "Han_Muc_VND", "Thuc_Chi", "Chenh_Lech", "Ty_Le_%", "Canh_Bao"]].copy()
        df_b_exp.to_excel(writer, sheet_name="Bao_Cao_Ngan_Sach", index=False)
        df_out.to_excel(writer, sheet_name="Ket_Qua_Phan_Loai", index=False)

        if tax_info is not None and isinstance(tax_info.get("df_risks"), pd.DataFrame) and not tax_info["df_risks"].empty:
            df_r = tax_info["df_risks"][[
                "Ngay", "Ma_GD", "Nguoi_Chi", "Phong_Ban", "Ma_Nhom",
                "So_Tien", "Loai_Rui_Ro", "Thue_TNDN_Nguy_Co", "Can_Cu_Phap_Ly", "Kha_Nang_Khac_Phuc", "Noi_Dung_CK",
            ]].copy()
            df_r.to_excel(writer, sheet_name="Rui_Ro_Thue_TNDN", index=False)
            sheet_names.append("Rui_Ro_Thue_TNDN")

        if structuring_alerts:
            df_s = pd.DataFrame([
                {
                    "Nguoi_Chi": a["Nguoi_Chi"],
                    "Phong_Ban": a["Phong_Ban"],
                    "Ma_Nhom": a["Ma_Nhom"],
                    "Ten_Nhom": a["Ten_Nhom"],
                    "So_Giao_Dich_Nho": a["So_Giao_Dich_Nho"],
                    "Khoang_Thoi_Gian": a["Khoang_Thoi_Gian"],
                    "Tong_Cong_Don": a["Tong_Cong_Don"],
                    "Trung_Binh_Lenh": a["Trung_Binh_Lenh"],
                    "Vuot_Nguong_%": a["Vuot_Nguong_%"],
                    "Muc_Do": a["Muc_Do"],
                    "Danh_Sach_GD": a["Danh_Sach_GD"],
                }
                for a in structuring_alerts
            ])
            df_s.to_excel(writer, sheet_name="Canh_Bao_Xe_Nho_GD", index=False)
            sheet_names.append("Canh_Bao_Xe_Nho_GD")

        wb = writer.book
        header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        body_font = Font(name="Calibri", size=10.5, color="1E293B")
        thin = Side(border_style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        red_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
        yellow_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
        green_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")

        money_cols = {"So_Tien", "Han_Muc_VND", "Thuc_Chi", "Chenh_Lech", "Thue_TNDN_Nguy_Co", "Tong_Cong_Don", "Trung_Binh_Lenh"}
        left_cols = {"Noi_Dung_CK", "Ly_Do", "Ly_Do_Anomaly", "Ten_Nhom", "Can_Cu_Phap_Ly", "Kha_Nang_Khac_Phuc", "Loai_Rui_Ro"}

        for ws_name in sheet_names:
            ws = wb[ws_name]
            ws.freeze_panes = "A2"
            headers = [cell.value for cell in ws[1]]

            ws.row_dimensions[1].height = 28
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = border

            for row_idx in range(2, ws.max_row + 1):
                ws.row_dimensions[row_idx].height = 22
                for col_idx in range(1, len(headers) + 1):
                    col_name = headers[col_idx - 1]
                    cell = ws.cell(row=row_idx, column=col_idx)
                    cell.font = body_font
                    cell.border = border

                    if col_name in money_cols:
                        cell.number_format = "#,##0"
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    elif col_name in ("Ty_Le_%", "Vuot_Nguong_%"):
                        cell.number_format = "0.0"
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif col_name == "Confidence":
                        cell.number_format = "0%"
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif col_name in left_cols:
                        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
                    else:
                        cell.alignment = Alignment(horizontal="center", vertical="center")

                    if col_name == "Canh_Bao":
                        val_s = str(cell.value or "")
                        if val_s.startswith("Đỏ"):
                            cell.fill = red_fill
                        elif val_s.startswith("Vàng"):
                            cell.fill = yellow_fill
                        elif val_s.startswith("Xanh"):
                            cell.fill = green_fill
                    elif col_name == "Anomaly" and cell.value is True:
                        cell.fill = red_fill
                    elif col_name == "Can_Nguoi_Duyet" and cell.value is True:
                        cell.fill = yellow_fill
                    elif col_name == "Hop_Le_Thue":
                        val_h = str(cell.value or "")
                        if val_h.startswith("Không ("):
                            cell.fill = red_fill
                        elif val_h.startswith("Hợp lệ"):
                            cell.fill = green_fill
                    elif col_name == "Muc_Do":
                        if str(cell.value or "") == "Cao":
                            cell.fill = red_fill
                        else:
                            cell.fill = yellow_fill

            for col_idx in range(1, len(headers) + 1):
                max_len = len(str(headers[col_idx - 1] or ""))
                for r in range(2, min(ws.max_row + 1, 120)):
                    v = ws.cell(row=r, column=col_idx).value
                    if v is not None:
                        max_len = max(max_len, len(str(v)))
                ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 46)

    return buf.getvalue()


def export_utf8_csv(df_out: pd.DataFrame) -> bytes:
    """Export transactions with UTF-8 BOM so Vietnamese opens cleanly in Excel."""
    return df_out.to_csv(index=False).encode("utf-8-sig")

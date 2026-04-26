import pandas as pd
import calendar
from datetime import date
from dateutil.relativedelta import relativedelta
from io import BytesIO
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter

GROUPBY_KEYS = ["source", "Number", "PO Number", "Contract Number"]

def safe_date(year, month, day):
    max_day = calendar.monthrange(year, month)[1]
    return date(year, month, min(day, max_day))

def generate_target_dates(today, contract_end, delivery_day):
    dates = []
    for i in range(1, 4):
        d = today + relativedelta(months=i)
        dates.append(safe_date(d.year, d.month, delivery_day))
    dates.append(date(today.year, 12, 31))
    year = today.year + 1
    while year <= contract_end.year:
        if year == contract_end.year:
            dates.append(contract_end)
        else:
            dates.append(date(year, 12, 31))
        year += 1
    return sorted(set(dates))

def apply_delivery_date(df, chosen_date):
    df = df.copy()
    df["Scheduled/Confirmed Delivery"] = pd.Timestamp(chosen_date)
    keys = [k for k in GROUPBY_KEYS if k in df.columns]
    agg = {
        "Total Qty Line": ("Total Qty Line", "sum"),
        "Scheduled/Confirmed Delivery": ("Scheduled/Confirmed Delivery", "first"),
    }
    if "Description" in df.columns:
        agg["Description"] = ("Description", "first")
    if "Contract Position" in df.columns:
        agg["Contract Position"] = ("Contract Position", "first")
    if "Order Position" in df.columns:
        agg["Order Position"] = ("Order Position", "first")
    return df.groupby(keys, dropna=False).agg(**agg).reset_index()

def export_to_excel(df, sheet_name="Export OP"):
    buffer = BytesIO()

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        wb = writer.book
        ws = writer.sheets[sheet_name]

        # ── Couleurs ──────────────────────────────────────────
        BLUE_DARK   = "1F4E79"
        BLUE_LIGHT  = "D6E4F0"
        WHITE       = "FFFFFF"
        GRAY        = "F2F2F2"
        GREEN       = "E2EFDA"

        # ── Bordure fine ──────────────────────────────────────
        thin = Side(style="thin", color="CCCCCC")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        # ── EN-TÊTES ──────────────────────────────────────────
        for col_idx, cell in enumerate(ws[1], start=1):
            cell.font      = Font(bold=True, color=WHITE, size=11, name="Calibri")
            cell.fill      = PatternFill("solid", fgColor=BLUE_DARK)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border    = border

        # ── LIGNES DE DONNÉES ─────────────────────────────────
        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            fill_color = GRAY if row_idx % 2 == 0 else WHITE
            for cell in row:
                cell.fill      = PatternFill("solid", fgColor=fill_color)
                cell.border    = border
                cell.font      = Font(size=10, name="Calibri")
                cell.alignment = Alignment(horizontal="left", vertical="center")

                # Colonne quantité → centrée
                if cell.column_letter in ["G", "H"]:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

                # Colonne date → format DD/MM/YYYY
                col_name = ws.cell(row=1, column=cell.column).value
                if col_name and "Delivery" in str(col_name):
                    if cell.value and str(cell.value) != "NaT":
                        try:
                            cell.number_format = "DD/MM/YYYY"
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                        except:
                            pass

        # ── LARGEUR DES COLONNES ──────────────────────────────
        col_widths = {
            "source":                       20,
            "Number":                       22,
            "Description":                  35,
            "PO Number":                    18,
            "Contract Number":              20,
            "Contract Position":            18,
            "Scheduled/Confirmed Delivery": 20,
            "Total Qty Line":               15,
            "Order Position":               18,
        }

        for col_idx, cell in enumerate(ws[1], start=1):
            col_letter = get_column_letter(col_idx)
            col_name   = cell.value
            width      = col_widths.get(col_name, 18)
            ws.column_dimensions[col_letter].width = width

        # ── HAUTEUR DES LIGNES ────────────────────────────────
        ws.row_dimensions[1].height = 30
        for row_idx in range(2, ws.max_row + 1):
            ws.row_dimensions[row_idx].height = 18

        # ── FIGER LA PREMIÈRE LIGNE ───────────────────────────
        ws.freeze_panes = "A2"

        # ── FILTRE AUTO ───────────────────────────────────────
        ws.auto_filter.ref = ws.dimensions

    return buffer.getvalue()
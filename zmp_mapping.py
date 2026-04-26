# zmp_mapping.py
import pandas as pd

SITE_MAPPING = {
    "PA0000268": {
        "site_label": "Valenciennes",
        "header_row": 4,
        "Number": "Number",
        "Description": "Description",
        "PO Number": "PO Number",
        "Order Position": "PO Position",
        "Contract Number": "Contract Number",
        "Contract Position": "Contract Position",
        "Scheduled/Confirmed Delivery": "Scheduled/Confirmed Delivery",
        "Total Qty Line": "Total Qty Line",
        "reference_col": "Reference",
    },
    "PA0000392": {
        "site_label": "Maroc",
        "header_row": 3,
        "Number": "Material",
        "Description": "Material Description",
        "PO Number": "MRP element number",
        "Order Position": "MRP element item",
        "Contract Number": "Agreement",
        "Contract Position": "Agreement item",
        "Scheduled/Confirmed Delivery": "Need Date",
        "Total Qty Line": "qty in Base Unit",
        "reference_col": "Reference",
    },
    "PA0001053": {
        "site_label": "Salzgitter",
        "header_row": 3,
        "Number": "Material",
        "Description": "Material Description",
        "PO Number": "SA/PO",
        "Order Position": "SA/PO item",
        "Contract Number": "Contract",
        "Contract Position": "Contract item",
        "Scheduled/Confirmed Delivery": "ETA",
        "Total Qty Line": "QTY",
        "reference_col": "Reference",
    },
    "PA0000457": {
        "site_label": "Polska",
        "header_row": 3,
        "Number": "Material",
        "Description": "Material Description",
        "PO Number": "MRP element number",
        "Order Position": "MRP element item",
        "Contract Number": "Agreement",
        "Contract Position": "Agreement item",
        "Scheduled/Confirmed Delivery": "Scheduled / Confirmed delivery date",
        "Total Qty Line": "Rec./reqd qty in Base Unit",
        "reference_col": "Reference",
    },
    "PA000236": {
        "site_label": "SAU",
        "header_row": 3,
        "Number": "Material",
        "Description": "Material Description",
        "PO Number": "MRP element number",
        "Order Position": "MRP element item",
        "Contract Number": "Agreement",
        "Contract Position": "Agreement item",
        "Scheduled/Confirmed Delivery": "Scheduled / Confirmed delivery date",
        "Total Qty Line": "Rec./reqd qty in Base Unit",
        "reference_col": "Reference",
    },
    "PA0000280": {
        "site_label": "Aytré",
        "header_row": 3,
        "Number": "Material",
        "Description": "Material Description",
        "PO Number": "MRP element number",
        "Order Position": "MRP element item",
        "Contract Number": "Agreement",
        "Contract Position": "Agreement item",
        "Scheduled/Confirmed Delivery": "Scheduled / Confirmed delivery date",
        "Total Qty Line": "Rec./reqd qty in Base Unit",
        "reference_col": "Reference",
    },
}

OP_COLUMNS = [
    "source", "Number", "Description", "PO Number",
    "Contract Number", "Contract Position",
    "Scheduled/Confirmed Delivery", "Total Qty Line", "Order Position",
]


def detect_site(filename: str):
    clean = filename.replace("+", "_").replace(" ", "_")
    for site_id in SITE_MAPPING:
        if site_id in clean:
            return site_id
    return None


def load_zmp(file, site_id: str):
    mapping = SITE_MAPPING[site_id]
    header_row = mapping["header_row"]

    df = pd.read_excel(file, engine="openpyxl", header=header_row)
    df.columns = df.columns.str.strip()

    # Exclusion des lignes BL
    ref_col = mapping.get("reference_col")
    nb_excluded = 0
    if ref_col and ref_col in df.columns:
        bl_mask = df[ref_col].astype(str).str.upper().str.startswith("BL")
        nb_excluded = int(bl_mask.sum())
        df = df[~bl_mask].copy()

    # Renommage des colonnes vers OP
    rename_map = {}
    for op_col in OP_COLUMNS[1:]:
        zmp_col = mapping.get(op_col)
        if zmp_col and zmp_col in df.columns:
            rename_map[zmp_col] = op_col

    df = df.rename(columns=rename_map)

    # Garder uniquement les colonnes OP
    available = [c for c in OP_COLUMNS[1:] if c in df.columns]
    df = df[available].copy()

    # Nettoyage Total Qty Line
    if "Total Qty Line" in df.columns:
        df["Total Qty Line"] = pd.to_numeric(
            df["Total Qty Line"], errors="coerce"
        ).fillna(0)
    else:
        df["Total Qty Line"] = 0

    # Nettoyage dates
    if "Scheduled/Confirmed Delivery" in df.columns:
        df["Scheduled/Confirmed Delivery"] = pd.to_datetime(
            df["Scheduled/Confirmed Delivery"], errors="coerce"
        )

    df["source"] = mapping["site_label"]
    df["_excluded_bl"] = nb_excluded

    return df
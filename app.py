import streamlit as st
import pandas as pd
import sqlite3
import bcrypt
import json
from datetime import date, datetime
from io import StringIO
from zmp_processor import generate_target_dates, export_to_excel

st.set_page_config(page_title="ZMP SaaS", layout="wide")

DB_PATH = "database.db"
ROW_LIMIT_FREE = 5000

# الـ 8 أعمدة بالترتيب exact de Julia
EXPORT_COLS = [
    "Number",
    "Description",
    "PO Number",
    "Contract Number",
    "Contract Position",
    "Scheduled/Confirmed Delivery",
    "Total Qty Line",
    "Order Position",
]

def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)

def init_db():
    conn = get_conn()
    conn.execute("""CREATE TABLE IF NOT EXISTS users(
        id INTEGER PRIMARY KEY, username TEXT UNIQUE,
        password TEXT, plan TEXT DEFAULT 'free')""")
    conn.execute("""CREATE TABLE IF NOT EXISTS exports(
        id INTEGER PRIMARY KEY, username TEXT,
        csv_data TEXT, created_at TEXT)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS mappings(
        id INTEGER PRIMARY KEY, username TEXT,
        site_name TEXT, mapping_json TEXT,
        UNIQUE(username, site_name))""")
    conn.commit()
    conn.close()

init_db()

def check_password(p, h):
    if not h: return False
    try: return bcrypt.checkpw(p.encode(), h.encode())
    except: return False

def hash_password(p):
    return bcrypt.hashpw(p.encode(), bcrypt.gensalt()).decode()

def require_login():
    if "user" not in st.session_state:
        st.sidebar.title("🔐 Login")
        u = st.sidebar.text_input("Username")
        p = st.sidebar.text_input("Password", type="password")
        if st.sidebar.button("Login"):
            conn = get_conn()
            row = conn.execute("SELECT * FROM users WHERE username=?", (u,)).fetchone()
            conn.close()
            if row and check_password(p, row[2]):
                st.session_state["user"] = u
                st.session_state["plan"] = row[3] or "free"
                st.rerun()
            else:
                st.sidebar.error("Identifiants incorrects")
        st.sidebar.markdown("---")
        st.sidebar.subheader("🆕 Créer un compte")
        nu = st.sidebar.text_input("Username", key="reg_user")
        np = st.sidebar.text_input("Password", type="password", key="reg_pass")
        if st.sidebar.button("Créer le compte"):
            if len(np) < 6:
                st.sidebar.error("Mot de passe trop court (min 6)")
            else:
                try:
                    conn = get_conn()
                    conn.execute("INSERT INTO users(username,password) VALUES(?,?)",
                        (nu, hash_password(np)))
                    conn.commit(); conn.close()
                    st.sidebar.success("✅ Compte créé — connectez-vous !")
                except:
                    st.sidebar.error("Nom déjà pris")
        st.stop()

require_login()
user = st.session_state["user"]
plan = st.session_state.get("plan", "free")

st.sidebar.success(f"👤 {user}")
st.sidebar.info(f"Plan: {plan}")
if st.sidebar.button("🚪 Logout"):
    st.session_state.clear(); st.rerun()
st.sidebar.markdown("---")
delivery_day = st.sidebar.selectbox("Jour de livraison", [1,5,10,15,20,25,28], index=3)
contract_end = st.sidebar.date_input("Fin de contrat", date(2029, 6, 30))

def to_series(col):
    if isinstance(col, pd.DataFrame):
        return col.iloc[:, 0]
    return col

def save_mapping(username, site, mapping):
    conn = get_conn()
    conn.execute("""INSERT OR REPLACE INTO mappings(username, site_name, mapping_json)
        VALUES(?,?,?)""", (username, site, json.dumps(mapping)))
    conn.commit(); conn.close()

def load_mapping(username, site):
    conn = get_conn()
    row = conn.execute("""SELECT mapping_json FROM mappings
        WHERE username=? AND site_name=?""", (username, site)).fetchone()
    conn.close()
    try: return json.loads(row[0]) if row else None
    except: return None

def safe_index(lst, val):
    return lst.index(val) if val in lst else 0

def compute_diff(current, previous):
    key_cols = ["Contract Number", "Scheduled/Confirmed Delivery"]
    current = current.copy()
    current["Scheduled/Confirmed Delivery"] = pd.to_datetime(
        to_series(current["Scheduled/Confirmed Delivery"]), errors="coerce")

    if previous is None or previous.empty:
        current["Qty New"] = pd.to_numeric(
            to_series(current["Total Qty Line"]), errors="coerce").fillna(0)
        current["Qty Old"] = 0
        current["🔄 Statut"] = "🟢 NOUVEAU"
        return current

    previous = previous.copy()
    previous["Scheduled/Confirmed Delivery"] = pd.to_datetime(
        to_series(previous["Scheduled/Confirmed Delivery"]), errors="coerce")

    valid_keys = [k for k in key_cols if k in current.columns and k in previous.columns]
    if not valid_keys:
        current["🔄 Statut"] = "🟢 NOUVEAU"
        return current

    try:
        prev_map = previous.set_index(valid_keys)["Total Qty Line"]
        curr_idx = current.set_index(valid_keys).index
        current["Qty New"] = pd.to_numeric(
            to_series(current["Total Qty Line"]), errors="coerce").fillna(0)
        current["Qty Old"] = curr_idx.map(prev_map).fillna(0)
        exists = curr_idx.isin(prev_map.index)
        current["🔄 Statut"] = "⚪ INCHANGÉ"
        current.loc[~exists, "🔄 Statut"] = "🟢 NOUVEAU"
        current.loc[exists & (current["Qty Old"] != current["Qty New"]),
                    "🔄 Statut"] = "🟡 MODIFIÉ"
        removed_idx = prev_map.index.difference(curr_idx)
        if len(removed_idx) > 0:
            removed_df = previous.set_index(valid_keys).loc[removed_idx].reset_index()
            removed_df["Qty New"] = 0
            removed_df["Qty Old"] = pd.to_numeric(
                to_series(removed_df["Total Qty Line"]), errors="coerce").fillna(0)
            removed_df["🔄 Statut"] = "🔴 SUPPRIMÉ"
            current = pd.concat([current, removed_df], ignore_index=True)
    except:
        current["🔄 Statut"] = "🟢 NOUVEAU"

    return current

# ══════════════════════════════════════════════════════════
st.title("🚀 ZMP — Automatisation des livraisons")

# ══════════════════════════════════════════════════════════
# ÉTAPE 1 — IMPORT
# ══════════════════════════════════════════════════════════
st.subheader("📥 Étape 1 — Import des fichiers ZMP")
files = st.file_uploader(
    "Déposez vos fichiers Excel (ZMP)",
    type=["xlsx"],
    accept_multiple_files=True
)

if not files:
    st.info("📋 Déposez vos fichiers ZMP pour commencer.")
    st.stop()

raw_frames = []
for f in files:
    try:
        best_df = None
        for try_row in range(6):
            try:
                f.seek(0)
                tmp = pd.read_excel(f, engine="openpyxl", header=try_row)
                tmp.columns = tmp.columns.astype(str).str.strip()
                unnamed = sum(1 for c in tmp.columns if c.startswith("Unnamed"))
                if unnamed < len(tmp.columns) / 2:
                    best_df = tmp; break
            except: continue
        f.seek(0)
        if best_df is None:
            best_df = pd.read_excel(f, engine="openpyxl", header=0)
            best_df.columns = best_df.columns.astype(str).str.strip()
        best_df = best_df.loc[:, ~best_df.columns.duplicated()]
        best_df["_file"] = f.name
        raw_frames.append(best_df)
        st.success(f"✅ {f.name} — {len(best_df)} lignes")
    except Exception as e:
        st.warning(f"⚠️ {f.name} ignoré : {e}")

if not raw_frames:
    st.stop()

raw_df = pd.concat(raw_frames, ignore_index=True)

if plan == "free" and len(raw_df) > ROW_LIMIT_FREE:
    st.error(f"🚫 Plan gratuit limité à {ROW_LIMIT_FREE} lignes")
    st.stop()

# ══════════════════════════════════════════════════════════
# ÉTAPE 2 — MAPPING + NOM DU SITE
# ══════════════════════════════════════════════════════════
st.subheader("🧠 Étape 2 — Association des colonnes")
st.caption("Associez les 8 colonnes du modèle OP et donnez un nom court à chaque site.")

file_names = raw_df["_file"].unique()
mapped_frames = []

for fname in file_names:
    sub = raw_df[raw_df["_file"] == fname].copy()
    cols = [c for c in sub.columns if c not in ("_file",)]
    opt_cols = ["— Non utilisé —"] + cols
    saved = load_mapping(user, fname) or {}

    with st.expander(f"⚙️ {fname}", expanded=(not saved)):

        # ── Nom du site ──────────────────────────────────
        site_label = st.text_input(
            "🏭 Nom du site (ex: Valenciennes, Maroc...)",
            value=saved.get("site_label", fname.split("_")[0][:20]),
            key=f"{fname}_label"
        )

        st.markdown("**Association des 8 colonnes OP :**")
        c1, c2 = st.columns(2)

        with c1:
            col_number = st.selectbox("1️⃣ Number ⭐", opt_cols,
                index=safe_index(opt_cols, saved.get("number","— Non utilisé —")),
                key=f"{fname}_n")
            col_po = st.selectbox("3️⃣ PO Number ⭐", opt_cols,
                index=safe_index(opt_cols, saved.get("po","— Non utilisé —")),
                key=f"{fname}_po")
            col_pos = st.selectbox("5️⃣ Contract Position ⭐", opt_cols,
                index=safe_index(opt_cols, saved.get("pos","— Non utilisé —")),
                key=f"{fname}_pos")
            col_qty = st.selectbox("7️⃣ Total Qty Line ⭐", cols,
                index=safe_index(cols, saved.get("qty", cols[0])),
                key=f"{fname}_q")

        with c2:
            col_desc = st.selectbox("2️⃣ Description ⭐", opt_cols,
                index=safe_index(opt_cols, saved.get("desc","— Non utilisé —")),
                key=f"{fname}_desc")
            col_contract = st.selectbox("4️⃣ Contract Number ⭐", cols,
                index=safe_index(cols, saved.get("contract", cols[0])),
                key=f"{fname}_c")
            col_date = st.selectbox("6️⃣ Scheduled/Confirmed Delivery ⭐", cols,
                index=safe_index(cols, saved.get("date", cols[0])),
                key=f"{fname}_d")
            col_order = st.selectbox("8️⃣ Order Position ⭐", opt_cols,
                index=safe_index(opt_cols, saved.get("order","— Non utilisé —")),
                key=f"{fname}_ord")

        col_ref = st.selectbox("🚫 Référence BL à exclure (optionnel)", opt_cols,
            index=safe_index(opt_cols, saved.get("ref","— Non utilisé —")),
            key=f"{fname}_ref")

        if st.button(f"💾 Sauvegarder — {fname}", key=f"save_{fname}"):
            save_mapping(user, fname, {
                "site_label": site_label,
                "number": col_number, "desc": col_desc,
                "po": col_po, "contract": col_contract,
                "pos": col_pos, "date": col_date,
                "qty": col_qty, "order": col_order,
                "ref": col_ref
            })
            st.success("✅ Sauvegardé !")

    # ── Renommage vers les 8 colonnes OP ─────────────────
    rename_map = {
        col_contract: "Contract Number",
        col_date:     "Scheduled/Confirmed Delivery",
        col_qty:      "Total Qty Line",
    }
    if col_number != "— Non utilisé —": rename_map[col_number] = "Number"
    if col_desc   != "— Non utilisé —": rename_map[col_desc]   = "Description"
    if col_po     != "— Non utilisé —": rename_map[col_po]     = "PO Number"
    if col_pos    != "— Non utilisé —": rename_map[col_pos]    = "Contract Position"
    if col_order  != "— Non utilisé —": rename_map[col_order]  = "Order Position"

    sub = sub.rename(columns=rename_map)
    sub = sub.loc[:, ~sub.columns.duplicated()]

    # ── Exclusion BL ──────────────────────────────────────
    nb_excl = 0
    if col_ref != "— Non utilisé —" and col_ref in sub.columns:
        ref_s = to_series(sub[col_ref])
        bl = ref_s.astype(str).str.upper().str.startswith("BL")
        nb_excl = int(bl.sum())
        sub = sub[~bl].copy()

    # ── Nettoyage ─────────────────────────────────────────
    qty_s = to_series(sub["Total Qty Line"]) if "Total Qty Line" in sub.columns \
        else pd.Series([0]*len(sub))
    sub["Total Qty Line"] = pd.to_numeric(qty_s, errors="coerce").fillna(0)

    if "Scheduled/Confirmed Delivery" in sub.columns:
        sub["Scheduled/Confirmed Delivery"] = pd.to_datetime(
            to_series(sub["Scheduled/Confirmed Delivery"]), errors="coerce")

    if "Contract Number" in sub.columns:
        sub["Contract Number"] = to_series(sub["Contract Number"]).astype(str).str.strip()

    for col in ["Number","Description","PO Number","Contract Position","Order Position"]:
        if col in sub.columns:
            sub[col] = to_series(sub[col]).astype(str)

    # Nom du site affiché
    sub["source"] = site_label
    st.info(f"📋 **{site_label}** — {len(sub)} lignes chargées ({nb_excl} BL exclus)")
    mapped_frames.append(sub)

if not mapped_frames:
    st.stop()

df = pd.concat(mapped_frames, ignore_index=True)
df = df.dropna(subset=["Scheduled/Confirmed Delivery","Contract Number"])

if df.empty:
    st.error("Aucune donnée valide après nettoyage"); st.stop()

df["_month"] = df["Scheduled/Confirmed Delivery"].dt.to_period("M").astype(str)

# ── KPIs ──────────────────────────────────────────────────
c1,c2,c3,c4 = st.columns(4)
c1.metric("🏭 Sites",      df["source"].nunique())
c2.metric("📋 Contrats",   df["Contract Number"].nunique())
c3.metric("🔢 Qté totale", f"{int(df['Total Qty Line'].sum()):,}")
c4.metric("📦 Lignes",     len(df))

# ══════════════════════════════════════════════════════════
# ÉTAPE 3 — ANALYSE
# ══════════════════════════════════════════════════════════
st.subheader("📊 Étape 3 — Analyse des dates existantes")
analysis = (
    df.groupby(["source","Contract Number","_month"], as_index=False)
    .agg(
        Quantité=("Total Qty Line","sum"),
        Nb_postes=("Number","nunique") if "Number" in df.columns else ("Total Qty Line","count")
    )
    .rename(columns={"_month":"Mois","source":"Site","Nb_postes":"Nb postes"})
    .sort_values(["Site","Contract Number","Mois"])
)
st.dataframe(analysis, use_container_width=True, height=300)
st.caption(f"📌 {analysis['Contract Number'].nunique()} contrats — {len(analysis)} groupes à arbitrer")

# ══════════════════════════════════════════════════════════
# ÉTAPE 4 — ARBITRAGE
# ══════════════════════════════════════════════════════════
st.subheader("🗓️ Étape 4 — Arbitrage des dates")
st.caption("Pour chaque contrat et chaque mois, choisissez la date OP cible.")

target_dates = generate_target_dates(date.today(), contract_end, delivery_day)
options = [d.strftime("%d/%m/%Y") for d in target_dates]

if not options:
    st.error("Aucune date générée"); st.stop()

if "choices" not in st.session_state:
    st.session_state["choices"] = {}

contracts = sorted(df["Contract Number"].unique())

for contrat in contracts:
    sub_c = df[df["Contract Number"] == contrat]
    site_name = sub_c["source"].iloc[0] if "source" in sub_c.columns else contrat
    mois_list = sorted(sub_c["_month"].unique())

    with st.expander(
        f"📋 [{site_name}] Contrat {contrat} — {len(mois_list)} mois",
        expanded=True
    ):
        h1,h2,h3,h4 = st.columns([2,3,1,3])
        h1.markdown("**Mois**")
        h2.markdown("**Dates existantes**")
        h3.markdown("**Qté**")
        h4.markdown("**→ Date OP**")

        for m in mois_list:
            sub_m = sub_c[sub_c["_month"] == m]
            dates_ex = ", ".join(
                sub_m["Scheduled/Confirmed Delivery"]
                .dt.strftime("%d/%m/%Y").dropna().unique()[:4])
            qte = int(sub_m["Total Qty Line"].sum())
            key = f"{contrat}_{m}"
            cur = st.session_state["choices"].get(key, options[0])

            c1,c2,c3,c4 = st.columns([2,3,1,3])
            c1.markdown(f"**{m}**")
            c2.caption(dates_ex)
            c3.caption(str(qte))
            with c4:
                st.session_state["choices"][key] = st.selectbox(
                    "Date OP", options,
                    index=safe_index(options, cur),
                    key=key, label_visibility="collapsed")

# ══════════════════════════════════════════════════════════
# ÉTAPE 5 — EXPORT
# ══════════════════════════════════════════════════════════
st.subheader("📤 Étape 5 — Export OP (8 colonnes)")

if st.button("✅ Générer le fichier OP", type="primary"):
    rows = []
    for contrat in contracts:
        sub_c = df[df["Contract Number"] == contrat]
        for m in sub_c["_month"].unique():
            key = f"{contrat}_{m}"
            if key not in st.session_state["choices"]: continue
            part = sub_c[sub_c["_month"] == m].copy()
            try:
                d = datetime.strptime(st.session_state["choices"][key], "%d/%m/%Y")
            except: continue
            part["Scheduled/Confirmed Delivery"] = d
            rows.append(part)

    if not rows:
        st.warning("Aucune donnée générée"); st.stop()

    result = pd.concat(rows, ignore_index=True)

    # Grouper par les 8 colonnes (sans source/_month)
    group_keys = [k for k in EXPORT_COLS
                  if k in result.columns and k != "Total Qty Line"]
    agg = {"Total Qty Line": ("Total Qty Line","sum")}

    export_df = result.groupby(group_keys, as_index=False).agg(**agg)

    # Réordonner les 8 colonnes exactes
    final_cols = [c for c in EXPORT_COLS if c in export_df.columns]
    export_df = export_df[final_cols]

    # Diff
    conn = get_conn()
    prev = conn.execute(
        "SELECT csv_data FROM exports WHERE username=? ORDER BY id DESC LIMIT 1",
        (user,)).fetchone()
    try: prev_df = pd.read_csv(StringIO(prev[0])) if prev else None
    except: prev_df = None
    diff_df = compute_diff(export_df, prev_df)
    conn.execute(
        "INSERT INTO exports(username,csv_data,created_at) VALUES(?,?,?)",
        (user, export_df.to_csv(index=False), datetime.now().isoformat()))
    conn.commit(); conn.close()

    tab1, tab2 = st.tabs(["📄 Fichier OP", "🔄 Différentiel vs mois précédent"])

    with tab1:
        st.success(f"✅ {len(export_df)} lignes — 8 colonnes OP exactes")
        st.dataframe(export_df, use_container_width=True, height=400)
        col1, col2 = st.columns(2)
        with col1:
            st.download_button(
                "⬇️ CSV",
                export_df.to_csv(index=False),
                f"ZMP_OP_{date.today()}.csv",
                "text/csv")
        with col2:
            excel = export_to_excel(export_df)
            excel_bytes = excel.getvalue() if hasattr(excel,"getvalue") else excel
            st.download_button(
                "⬇️ Excel (formaté)",
                excel_bytes,
                f"ZMP_OP_{date.today()}.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    with tab2:
        if "🔄 Statut" in diff_df.columns:
            d1,d2,d3,d4 = st.columns(4)
            d1.metric("🟢 Nouveaux",  len(diff_df[diff_df["🔄 Statut"]=="🟢 NOUVEAU"]))
            d2.metric("🟡 Modifiés",  len(diff_df[diff_df["🔄 Statut"]=="🟡 MODIFIÉ"]))
            d3.metric("🔴 Supprimés", len(diff_df[diff_df["🔄 Statut"]=="🔴 SUPPRIMÉ"]))
            d4.metric("⚪ Inchangés", len(diff_df[diff_df["🔄 Statut"]=="⚪ INCHANGÉ"]))
        st.dataframe(diff_df, use_container_width=True, height=400)
        st.download_button(
            "⬇️ Différentiel CSV",
            diff_df.to_csv(index=False),
            f"ZMP_DIFF_{date.today()}.csv",
            "text/csv")
else:
    st.info("👆 Choisissez les dates puis cliquez sur 'Générer'")
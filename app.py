import io
from datetime import date

import pandas as pd
import streamlit as st

from generator import build_docx, parse_date, _pick_scale

st.set_page_config(page_title="Σήμανση παλετών", page_icon="📦", layout="wide")
st.title("📦 Σήμανση παλετών → Word")

# ---- Κατάλογος προϊόντων (προεπιλεγμένη διάρκεια ζωής) ----
with st.sidebar:
    st.header("Ρυθμίσεις")
    customer = st.text_input("Επωνυμία στην επικεφαλίδα", "MA.GEO LTD")
    date_fmt_label = st.selectbox("Μορφή ημερομηνίας στο Word", ["dd.mm.yyyy", "dd/mm/yyyy"])
    date_fmt = "%d.%m.%Y" if "." in date_fmt_label else "%d/%m/%Y"
    st.caption("Προϊόντα & διάρκεια ζωής (μήνες)")
    catalog_df = st.data_editor(
        pd.DataFrame({"Προϊόν": ["Grill Cheese Block"], "Μήνες ζωής": [12]}),
        num_rows="dynamic", hide_index=True, key="catalog",
    ).dropna(subset=["Προϊόν"])
    catalog = {str(r["Προϊόν"]).strip(): r for _, r in catalog_df.iterrows() if str(r["Προϊόν"]).strip()}

st.markdown("Συμπλήρωσε **μία γραμμή ανά LOT**. Ο αριθμός παλέτας ομαδοποιεί τα LOT της ίδιας παλέτας. "
            "Μπορείς να κάνεις επικόλληση (copy/paste) απευθείας από Excel.")

# ---- Πίνακας εισαγωγής ----
DEFAULT_ROWS = pd.DataFrame({
    "Παλέτα": [1, 2, 2],
    "Προϊόν": ["Grill Cheese Block"] * 3,
    "Ημ. παραγωγής": ["13/11/2026", "13/11/2026", "16/11/2026"],
    "Κιλά": [936.0, 169.0, 740.0],
    "Κιβώτια": [72, 13, 68],
})

# Τρέχουσα κατάσταση του πίνακα (όπως ήταν στο τελευταίο refresh, με όλες τις αλλαγές σου)
current = st.session_state.get("last_rows", DEFAULT_ROWS)
used = [str(p).strip() for p in current["Προϊόν"].dropna() if str(p).strip()]
# Λίστα επιλογών = κατάλογος + ό,τι ήδη χρησιμοποιείται στον πίνακα (ώστε να μη «χαλάσει» καμία γραμμή)
options = list(dict.fromkeys(list(catalog) + used))

# Όταν αλλάζει η λίστα προϊόντων, ο πίνακας ξαναδημιουργείται ξεκινώντας από τα ΤΡΕΧΟΝΤΑ δεδομένα,
# άρα δεν χάνεται τίποτα. Όσο η λίστα δεν αλλάζει, ο πίνακας μένει ανέγγιχτος.
if st.session_state.get("options_sig") != options:
    st.session_state.options_sig = options
    st.session_state.table_base = current
    st.session_state.table_ver = st.session_state.get("table_ver", 0) + 1

product_col = (
    st.column_config.SelectboxColumn(options=options, required=True,
                                     help="Διάλεξε από τη λίστα. Νέα προϊόντα προστίθενται στο πλαϊνό μενού.")
    if options else st.column_config.TextColumn(required=True)
)

edited = st.data_editor(
    st.session_state.table_base, key=f"rows_v{st.session_state.table_ver}",
    num_rows="dynamic", hide_index=True, use_container_width=True,
    column_config={
        "Παλέτα": st.column_config.NumberColumn(min_value=1, step=1, format="%d"),
        "Προϊόν": product_col,
        "Ημ. παραγωγής": st.column_config.TextColumn(help="Πληκτρολόγησε ηη/μμ/εεεε, π.χ. 13/11/2026 (δέχεται και 13.11.2026 ή 13112026)", required=True),
        "Κιλά": st.column_config.NumberColumn(min_value=0.1),
        "Κιβώτια": st.column_config.NumberColumn(min_value=1, step=1, format="%d"),
    },
)
st.session_state.last_rows = edited

# ---- Έλεγχος & δημιουργία ----
df = edited.dropna(subset=["Παλέτα", "Προϊόν", "Ημ. παραγωγής", "Κιλά", "Κιβώτια"]).copy()
df["Προϊόν"] = df["Προϊόν"].astype(str).str.strip()
df = df[df["Προϊόν"] != ""]
n_ignored = len(edited.dropna(how="all")) - len(df)
if n_ignored > 0:
    st.info(f"{n_ignored} γραμμή/ές δεν είναι πλήρεις (λείπει κάποιο πεδίο) και δεν θα συμπεριληφθούν στο Word.")
if df.empty:
    st.info("Πρόσθεσε τουλάχιστον μία γραμμή.")
    st.stop()

# έλεγχος ημερομηνιών: ένα-ένα, με σαφές μήνυμα για τη γραμμή που έχει πρόβλημα
parsed, bad = [], []
for i, v in df["Ημ. παραγωγής"].items():
    try:
        parsed.append(parse_date(v))
    except ValueError:
        parsed.append(None)
        bad.append(f"γραμμή {list(edited.index).index(i) + 1}: «{v}»")
if bad:
    st.error("Μη έγκυρη ημερομηνία (γράψε ηη/μμ/εεεε, π.χ. 13/11/2026) → " + " · ".join(bad))
    st.stop()
df["Ημ. παραγωγής"] = parsed

pallets, summary, warnings = [], [], []
for no, g in df.sort_values("Παλέτα", kind="stable").groupby("Παλέτα", sort=True):
    merged = {}   # (προϊόν, ημερομηνία) -> LOT. Ίδια ημερομηνία στην ίδια παλέτα = ίδιο LOT, άρα αθροίζεται
    for _, r in g.iterrows():
        key = (r["Προϊόν"], r["Ημ. παραγωγής"])
        if key in merged:
            m = merged[key]
            warnings.append(
                f"Παλέτα {int(no)}: η ημερομηνία {r['Ημ. παραγωγής']:%d/%m/%Y} ({r['Προϊόν']}) υπάρχει "
                f"περισσότερες από μία φορές. Αθροίστηκαν: {m['kg']:g} + {float(r['Κιλά']):g} kg, "
                f"{m['cartons']} + {int(r['Κιβώτια'])} κιβώτια.")
            m["kg"] += float(r["Κιλά"])
            m["cartons"] += int(r["Κιβώτια"])
            continue
        cat = catalog.get(r["Προϊόν"])
        merged[key] = dict(product=r["Προϊόν"], prod=r["Ημ. παραγωγής"],
                           cartons=int(r["Κιβώτια"]), kg=float(r["Κιλά"]),
                           shelf_life_months=int(cat["Μήνες ζωής"]) if cat is not None else 12)
    lots = list(merged.values())
    pallets.append(dict(lots=lots))
    kg = sum(l["kg"] for l in lots)
    summary.append({"Παλέτα": int(no), "LOT": len(lots), "Κιβώτια": sum(l["cartons"] for l in lots),
                    "Καθαρό βάρος (kg)": round(kg, 2),
                    "Διάταξη": "κανονική/σμικρυμένη" if _pick_scale(len(lots)) else "συμπαγής πίνακας"})

for w in warnings:
    st.warning("⚠️ " + w)

st.subheader("Σύνοψη")
st.dataframe(pd.DataFrame(summary), hide_index=True, use_container_width=True)
st.caption(f"Σύνολο: {sum(s['Κιβώτια'] for s in summary)} κιβώτια · "
           f"{sum(s['Καθαρό βάρος (kg)'] for s in summary):g} kg")

if st.button("Δημιουργία Word", type="primary"):
    data = build_docx(customer, pallets, date_fmt)
    st.download_button("⬇️ Κατέβασμα .docx", data,
                       file_name=f"{customer.replace(' ', '_')}_{date.today():%Y_%m_%d}.docx",
                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

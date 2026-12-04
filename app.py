import io
from datetime import date

import pandas as pd
import streamlit as st

from generator import build_docx, _pick_scale

st.set_page_config(page_title="Σήμανση παλετών", page_icon="📦", layout="wide")
st.title("📦 Σήμανση παλετών → Word")

# ---- Κατάλογος προϊόντων (προεπιλεγμένα kg/κιβώτιο και διάρκεια ζωής) ----
with st.sidebar:
    st.header("Ρυθμίσεις")
    customer = st.text_input("Επωνυμία στην επικεφαλίδα", "MA.GEO LTD")
    st.caption("Προϊόντα: kg ανά κιβώτιο & διάρκεια ζωής (μήνες)")
    catalog_df = st.data_editor(
        pd.DataFrame({"Προϊόν": ["Grill Cheese Block"], "kg/κιβώτιο": [9.0], "Μήνες ζωής": [12]}),
        num_rows="dynamic", hide_index=True, key="catalog",
    ).dropna(subset=["Προϊόν"])
    catalog = {r["Προϊόν"]: r for _, r in catalog_df.iterrows()}

st.markdown("Συμπλήρωσε **μία γραμμή ανά LOT**. Ο αριθμός παλέτας ομαδοποιεί τα LOT της ίδιας παλέτας. "
            "Μπορείς να κάνεις επικόλληση (copy/paste) απευθείας από Excel.")

# ---- Πίνακας εισαγωγής ----
if "rows" not in st.session_state:
    st.session_state.rows = pd.DataFrame({
        "Παλέτα": [1, 2, 2],
        "Προϊόν": ["Grill Cheese Block"] * 3,
        "Ημ. παραγωγής": [date(2026, 11, 13), date(2026, 11, 13), date(2026, 11, 16)],
        "Κιβώτια": [72, 13, 68],
        "kg/κιβώτιο": [13.0, 13.0, 9.0],
    })

edited = st.data_editor(
    st.session_state.rows, num_rows="dynamic", hide_index=True, use_container_width=True,
    column_config={
        "Παλέτα": st.column_config.NumberColumn(min_value=1, step=1, format="%d"),
        "Προϊόν": st.column_config.SelectboxColumn(options=list(catalog), required=True),
        "Ημ. παραγωγής": st.column_config.DateColumn(format="DD.MM.YYYY", required=True),
        "Κιβώτια": st.column_config.NumberColumn(min_value=1, step=1, format="%d"),
        "kg/κιβώτιο": st.column_config.NumberColumn(min_value=0.1, help="Άφησέ το κενό για την προεπιλογή του προϊόντος"),
    },
)

# ---- Έλεγχος & δημιουργία ----
df = edited.dropna(subset=["Παλέτα", "Προϊόν", "Ημ. παραγωγής", "Κιβώτια"]).copy()
if df.empty:
    st.info("Πρόσθεσε τουλάχιστον μία γραμμή.")
    st.stop()

pallets, summary = [], []
for no, g in df.sort_values("Παλέτα", kind="stable").groupby("Παλέτα", sort=True):
    lots = []
    for _, r in g.iterrows():
        cat = catalog.get(r["Προϊόν"])
        kgc = r["kg/κιβώτιο"] if pd.notna(r["kg/κιβώτιο"]) else (cat["kg/κιβώτιο"] if cat is not None else None)
        if kgc is None:
            st.error(f"Παλέτα {int(no)}: λείπουν τα kg/κιβώτιο για «{r['Προϊόν']}»."); st.stop()
        lots.append(dict(product=r["Προϊόν"], prod=pd.to_datetime(r["Ημ. παραγωγής"]).date(),
                         cartons=int(r["Κιβώτια"]), kg_per_carton=float(kgc),
                         shelf_life_months=int(cat["Μήνες ζωής"]) if cat is not None else 12))
    pallets.append(dict(lots=lots))
    kg = sum(l["cartons"] * l["kg_per_carton"] for l in lots)
    summary.append({"Παλέτα": int(no), "LOT": len(lots), "Κιβώτια": sum(l["cartons"] for l in lots),
                    "Καθαρό βάρος (kg)": round(kg, 2),
                    "Διάταξη": "κανονική/σμικρυμένη" if _pick_scale(len(lots)) else "συμπαγής πίνακας"})

st.subheader("Σύνοψη")
st.dataframe(pd.DataFrame(summary), hide_index=True, use_container_width=True)
st.caption(f"Σύνολο: {sum(s['Κιβώτια'] for s in summary)} κιβώτια · "
           f"{sum(s['Καθαρό βάρος (kg)'] for s in summary):g} kg")

if st.button("Δημιουργία Word", type="primary"):
    data = build_docx(customer, pallets)
    st.download_button("⬇️ Κατέβασμα .docx", data,
                       file_name=f"{customer.replace(' ', '_')}_{date.today():%Y_%m_%d}.docx",
                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

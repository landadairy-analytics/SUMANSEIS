import io
import re
from datetime import date, datetime

import pandas as pd
import streamlit as st

from generator import build_docx, parse_date, layout_for
import storage


def make_filename(customer: str) -> str:
    """Μορφή: «2026.11.27 Όνομα Πελάτη.docx» (ημερομηνία δημιουργίας με ώρα Ελλάδας)."""
    try:
        from zoneinfo import ZoneInfo
        today = datetime.now(ZoneInfo("Europe/Athens")).date()
    except Exception:
        today = date.today()
    safe = re.sub(r'[\\/:*?"<>|]+', " ", str(customer))      # χαρακτήρες που δεν επιτρέπονται σε ονόματα αρχείων
    safe = re.sub(r"\s+", " ", safe).strip(" .")
    return f"{today:%Y.%m.%d} {safe}.docx"


st.set_page_config(page_title="Σήμανση παλετών", page_icon="📦", layout="wide")
st.title("📦 Σήμανση παλετών → Word")

# ---- Ρυθμίσεις & κατάλογος προϊόντων ----
if "customers" not in st.session_state:
    st.session_state.customers = storage.load_customers()
if "catalog_list" not in st.session_state:
    st.session_state.catalog_list = storage.load_catalog()

with st.sidebar:
    st.header("Ρυθμίσεις")
    customers = st.session_state.customers
    customer = (st.selectbox("Πελάτης", customers) if customers
                else st.text_input("Πελάτης", "MA.GEO LTD"))
    with st.expander("Διαχείριση πελατών"):
        with st.form("add_customer", clear_on_submit=True):
            cust_text = st.text_area("Νέοι πελάτες (ένας ανά γραμμή)", height=100)
            if st.form_submit_button("➕ Προσθήκη πελατών"):
                known = {c.casefold() for c in customers}
                added = []
                for n in storage.parse_names(cust_text):
                    if n.casefold() not in known:
                        customers.append(n)
                        known.add(n.casefold())
                        added.append(n)
                if added:
                    storage.save_customers(customers)
                    st.success("Προστέθηκαν: " + ", ".join(added))
                else:
                    st.warning("Δεν προστέθηκε κανένας νέος πελάτης.")
        del_c = st.multiselect("Διαγραφή πελατών", customers)
        if st.button("Διαγραφή πελατών") and del_c:
            st.session_state.customers = [c for c in customers if c not in del_c]
            storage.save_customers(st.session_state.customers)
            st.rerun()

    st.subheader("Προϊόντα")
    st.dataframe(pd.DataFrame(st.session_state.catalog_list), hide_index=True, use_container_width=True)
    with st.form("add_product", clear_on_submit=True):
        new_text = st.text_area(
            "Νέα προϊόντα (ένα ανά γραμμή)", height=140,
            help="Μπορείς να επικολλήσεις πολλά μαζί, ακόμα και από Excel.")
        if st.form_submit_button("➕ Προσθήκη"):
            existing = {c["Προϊόν"].casefold() for c in st.session_state.catalog_list}
            added, skipped = [], []
            for item in storage.parse_products(new_text):
                if item["Προϊόν"].casefold() in existing:
                    skipped.append(item["Προϊόν"])
                else:
                    st.session_state.catalog_list.append(item)
                    existing.add(item["Προϊόν"].casefold())
                    added.append(item["Προϊόν"])
            if added:
                storage.save_catalog(st.session_state.catalog_list)
                st.success(f"Προστέθηκαν {len(added)}: " + ", ".join(added))
            if skipped:
                st.warning("Υπήρχαν ήδη: " + ", ".join(skipped))
            if not added and not skipped:
                st.warning("Γράψε τουλάχιστον ένα προϊόν.")
    with st.expander("Διαγραφή προϊόντων"):
        to_del = st.multiselect("Διάλεξε προϊόντα", [c["Προϊόν"] for c in st.session_state.catalog_list])
        if st.button("Διαγραφή") and to_del:
            st.session_state.catalog_list = [c for c in st.session_state.catalog_list if c["Προϊόν"] not in to_del]
            storage.save_catalog(st.session_state.catalog_list)
            st.rerun()

    st.divider()
    if st.button("🗑️ Νέα εργασία (καθαρισμός πίνακα)"):
        storage.clear_rows()
        st.session_state.last_rows = storage.empty_rows()
        st.session_state.options_sig = None      # αναγκάζει νέο πίνακα με τα (κενά) δεδομένα

catalog = {c["Προϊόν"]: c for c in st.session_state.catalog_list}

st.markdown("Συμπλήρωσε **μία γραμμή ανά LOT**. Ο αριθμός παλέτας ομαδοποιεί τα LOT της ίδιας παλέτας. "
            "Μπορείς να κάνεις επικόλληση (copy/paste) απευθείας από Excel.")

# ---- Πίνακας εισαγωγής ----
# Τρέχουσα κατάσταση του πίνακα (όπως ήταν στο τελευταίο refresh, με όλες τις αλλαγές σου)
if "last_rows" not in st.session_state:
    st.session_state.last_rows = storage.load_rows()      # αυτόματη ανάκτηση από τον δίσκο
current = st.session_state.last_rows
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
storage.save_rows(edited)                                  # αυτόματη αποθήκευση σε κάθε αλλαγή

# ---- Κιλά ανά κιβώτιο (υπολογίζεται αυτόματα, μόνο για ανάγνωση) ----
_kg = pd.to_numeric(edited["Κιλά"], errors="coerce")
_ct = pd.to_numeric(edited["Κιβώτια"], errors="coerce")
ratio = edited[["Παλέτα", "Προϊόν", "Ημ. παραγωγής", "Κιλά", "Κιβώτια"]].copy()
ratio["Κιλά/κιβώτιο"] = (_kg / _ct.where(_ct > 0)).round(2)
ratio = ratio.dropna(subset=["Κιλά/κιβώτιο"])
if not ratio.empty:
    st.caption("Κιλά ανά κιβώτιο, για κάθε γραμμή που συμπλήρωσες (υπολογίζεται αυτόματα):")
    st.dataframe(
        ratio, hide_index=True, use_container_width=True,
        column_config={
            "Παλέτα": st.column_config.NumberColumn(format="%d"),
            "Κιβώτια": st.column_config.NumberColumn(format="%d"),
            "Κιλά/κιβώτιο": st.column_config.NumberColumn(format="%.2f"),
        },
    )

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
        merged[key] = dict(product=r["Προϊόν"], prod=r["Ημ. παραγωγής"],
                           cartons=int(r["Κιβώτια"]), kg=float(r["Κιλά"]))   # λήξη = παραγωγή + 12 μήνες
    lots = list(merged.values())
    pallets.append(dict(lots=lots))
    kg = sum(l["kg"] for l in lots)
    summary.append({"Παλέτα": int(no), "LOT": len(lots), "Κιβώτια": sum(l["cartons"] for l in lots),
                    "Καθαρό βάρος (kg)": round(kg, 2),
                    "Γράμματα πίνακα": (f"{layout_for(lots)['font_pt']:g} pt" if layout_for(lots)["fits"]
                                        else f"{layout_for(lots)['font_pt']:g} pt (πάνω από 1 σελίδα)")})

for w in warnings:
    st.warning("⚠️ " + w)

def fmt_kg(x: float) -> str:
    return f"{x:.2f}".rstrip("0").rstrip(".")


tot_pallets = len(summary)
tot_lots = sum(s["LOT"] for s in summary)
tot_cartons = sum(s["Κιβώτια"] for s in summary)
tot_kg = sum(s["Καθαρό βάρος (kg)"] for s in summary)

st.subheader("Σύνοψη")
rows_view = [{**s, "Παλέτα": str(s["Παλέτα"])} for s in summary]
rows_view.append({"Παλέτα": "ΣΥΝΟΛΟ", "LOT": tot_lots, "Κιβώτια": tot_cartons,
                  "Καθαρό βάρος (kg)": round(tot_kg, 2), "Γράμματα πίνακα": ""})
st.dataframe(pd.DataFrame(rows_view), hide_index=True, use_container_width=True)
m1, m2, m3 = st.columns(3)
m1.metric("Παλέτες", tot_pallets)
m2.metric("Κιβώτια συνολικά", tot_cartons)
m3.metric("Κιλά συνολικά", fmt_kg(tot_kg))

if st.button("Δημιουργία Word", type="primary"):
    data = build_docx(customer, pallets)
    st.download_button("⬇️ Κατέβασμα .docx", data,
                       file_name=make_filename(customer),
                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

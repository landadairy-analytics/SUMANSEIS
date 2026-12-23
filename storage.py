"""Αυτόματη αποθήκευση πίνακα και καταλόγου προϊόντων στον δίσκο (δίπλα στο app.py)."""
import json
from pathlib import Path

import pandas as pd

DIR = Path(__file__).parent
ROWS_FILE = DIR / "autosave_rows.csv"
CATALOG_FILE = DIR / "catalog.json"
CUSTOMERS_FILE = DIR / "customers.json"

COLS = ["Παλέτα", "Προϊόν", "Ημ. παραγωγής", "Κιλά", "Κιβώτια"]

DEFAULT_ROWS = pd.DataFrame({
    "Παλέτα": [1, 2, 2],
    "Προϊόν": ["GRILL CHEESE BLOCK"] * 3,
    "Ημ. παραγωγής": ["13/11/2026", "13/11/2026", "16/11/2026"],
    "Κιλά": [936.0, 169.0, 740.0],
    "Κιβώτια": [72, 13, 68],
})


def empty_rows() -> pd.DataFrame:
    return pd.DataFrame({
        "Παλέτα": pd.Series(dtype="float64"), "Προϊόν": pd.Series(dtype="object"),
        "Ημ. παραγωγής": pd.Series(dtype="object"), "Κιλά": pd.Series(dtype="float64"),
        "Κιβώτια": pd.Series(dtype="float64"),
    })


def load_rows() -> pd.DataFrame:
    try:
        if ROWS_FILE.exists():
            df = pd.read_csv(ROWS_FILE, dtype={"Προϊόν": str, "Ημ. παραγωγής": str})
            if list(df.columns) == COLS:
                return df
    except Exception:
        pass
    return empty_rows()          # κενός πίνακας στην πρώτη εκκίνηση


def save_rows(df: pd.DataFrame) -> None:
    try:
        df[COLS].to_csv(ROWS_FILE, index=False)
    except Exception:
        pass


def clear_rows() -> None:
    try:
        ROWS_FILE.unlink(missing_ok=True)
    except Exception:
        pass


def load_catalog() -> list:
    try:
        if CATALOG_FILE.exists():
            data = json.loads(CATALOG_FILE.read_text(encoding="utf-8"))
            if isinstance(data, list) and data:
                names = [(d["Προϊόν"] if isinstance(d, dict) else d) for d in data]   # δέχεται και παλιά μορφή
                names = [str(n).strip() for n in names if str(n).strip()]
                if names:
                    return [{"Προϊόν": n} for n in names]
    except Exception:
        pass
    return [{"Προϊόν": "GRILL CHEESE BLOCK"}]


def save_catalog(items: list) -> None:
    try:
        CATALOG_FILE.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def parse_products(text: str) -> list:
    """Μία γραμμή = ένα προϊόν. Ό,τι υπάρχει μετά από ; ή TAB αγνοείται (π.χ. παλιά στήλη με μήνες)."""
    import re
    out = []
    for line in str(text).splitlines():
        name = re.split(r"[;\t]", line)[0].strip()
        if name:
            out.append({"Προϊόν": name})
    return out


def load_customers() -> list:
    try:
        if CUSTOMERS_FILE.exists():
            data = json.loads(CUSTOMERS_FILE.read_text(encoding="utf-8"))
            if isinstance(data, list):
                names = [(d.get("Πελάτης") if isinstance(d, dict) else d) for d in data]
                names = [str(n).strip() for n in names if n and str(n).strip()]
                if names:
                    return list(dict.fromkeys(names))
    except Exception:
        pass
    return ["MA.GEO LTD"]


def save_customers(names: list) -> None:
    try:
        CUSTOMERS_FILE.write_text(json.dumps(names, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def parse_names(text: str) -> list:
    """Μία γραμμή = ένα όνομα. Ό,τι υπάρχει μετά από ; ή TAB αγνοείται."""
    import re
    return [n for n in (re.split(r"[;\t]", line)[0].strip() for line in str(text).splitlines()) if n]

"""Αυτόματη αποθήκευση πίνακα και καταλόγου προϊόντων στον δίσκο (δίπλα στο app.py)."""
import json
from pathlib import Path

import pandas as pd

DIR = Path(__file__).parent
ROWS_FILE = DIR / "autosave_rows.csv"
CATALOG_FILE = DIR / "catalog.json"

COLS = ["Παλέτα", "Προϊόν", "Ημ. παραγωγής", "Κιλά", "Κιβώτια"]

DEFAULT_ROWS = pd.DataFrame({
    "Παλέτα": [1, 2, 2],
    "Προϊόν": ["Grill Cheese Block"] * 3,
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
    return DEFAULT_ROWS.copy()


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
                return [{"Προϊόν": str(d["Προϊόν"]).strip(), "Μήνες ζωής": int(d["Μήνες ζωής"])} for d in data]
    except Exception:
        pass
    return [{"Προϊόν": "Grill Cheese Block", "Μήνες ζωής": 12}]


def save_catalog(items: list) -> None:
    try:
        CATALOG_FILE.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass

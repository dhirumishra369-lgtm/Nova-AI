import datetime
import difflib
import functools
import hmac
import io
import json
import math
import re
import time
import uuid

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import pandas as pd
try:
    import plotly.express as px
    HAS_PLOTLY = True
except ImportError:
    HAS_PLOTLY = False
import streamlit as st

st.set_page_config(
    page_title="Nova-AI | THF Price List Upload, Recipe OCR & Colorful Excel Studio",
    page_icon="🎨",
    layout="wide",
)

# ----------------- SUPER COLORFUL CUSTOM CSS -----------------
st.markdown(
    """
    <style>
    .hero-banner {
        background: linear-gradient(135deg, #3B0764 0%, #6D28D9 45%, #0284C7 100%);
        padding: 18px 24px;
        border-radius: 14px;
        color: #FFFFFF;
        box-shadow: 0 6px 18px rgba(109, 40, 217, 0.25);
        margin-bottom: 14px;
    }
    .hero-banner h1 { margin: 0; font-size: 24px; font-weight: 800; }
    .hero-banner p { margin: 4px 0 0 0; font-size: 13px; color: #FEF08A; font-weight: 500; }
    .upload-card-1 {
        background: linear-gradient(135deg, #ECFDF5 0%, #D1FAE5 100%);
        border: 2px solid #059669; border-radius: 12px; padding: 12px 14px; margin-bottom: 8px;
    }
    .upload-card-2 {
        background: linear-gradient(135deg, #EFF6FF 0%, #DBEAFE 100%);
        border: 2px solid #2563EB; border-radius: 12px; padding: 12px 14px; margin-bottom: 8px;
    }
    .upload-card-3 {
        background: linear-gradient(135deg, #FFFBEB 0%, #FEF3C7 100%);
        border: 2px solid #D97706; border-radius: 12px; padding: 12px 14px; margin-bottom: 8px;
    }
    .kpi-box {
        border-radius: 12px; padding: 14px 16px; color: #FFFFFF;
        box-shadow: 0 4px 10px rgba(0,0,0,0.08);
    }
    .kpi-lbl { font-size: 11px; font-weight: 700; text-transform: uppercase; opacity: 0.92; }
    .kpi-num { font-size: 22px; font-weight: 800; margin-top: 4px; }
    .kpi-tag { font-size: 11px; opacity: 0.88; margin-top: 2px; }
    </style>
    """,
    unsafe_allow_html=True,
)


# ----------------- PASSWORD LOGIN (runs before any recipe is loaded) -----------------
def require_login():
    if st.session_state.get("_logged_in"):
        return
    try:
        password = str(st.secrets.get("APP_PASSWORD", "") or "")
    except Exception:
        password = ""
    st.markdown("## 🔐 Nova-AI Login")
    if not password:
        st.error("App ka password abhi set nahi hai, isliye app band hai.")
        st.markdown("Streamlit Cloud par **Manage app → Settings → Secrets** kholein, neeche wali line daal kar "
                    "apna password likhein aur Save karein:")
        st.code('APP_PASSWORD = "apna-password-yahan"', language="toml")
        st.stop()
    with st.form("login_form"):
        typed = st.text_input("Password", type="password", key="login_pw")
        ok = st.form_submit_button("Login", type="primary")
    if ok:
        if hmac.compare_digest(typed.encode("utf-8"), password.encode("utf-8")):
            st.session_state._logged_in = True
            st.rerun()
        time.sleep(1)  # slows down password guessing
        st.error("Password galat hai.")
    st.stop()


require_login()

RECIPE_COLS = ["Category", "Ingredient", "Item_Code", "Quantity_KG", "Rate_Per_KG"]
GEMINI_MODEL = "gemini-2.5-flash"


# ----------------- DATA HELPERS -----------------
def to_float(value, default=0.0):
    try:
        number = float(value)
        return default if math.isnan(number) else number
    except (TypeError, ValueError):
        return default


# Rows like "Baking temp", "Total pcs", "Total weight" are notes, not ingredients
NON_ING_PAT = re.compile(
    r"^\s*(total|sub\s*total|grand\s*total|sum\b|baking(?!\s*(powder|soda))|bake\b|oven|temp(erature)?\b|time\b|yield"
    r"|weight\s*per|wt\.?\s*per|per\s*(pc|pcs|piece)|no\.?\s*of\s*(pcs|pieces)|pcs\b|pieces\b|nos\b"
    r"|remarks?\b|notes?\b|method\b|procedure\b|shelf\s*life|s\.?\s*no\b)", re.I)
YIELD_PAT = re.compile(r"(total\s*(pcs|pieces|yield|nos)|yield|no\.?\s*of\s*(pcs|pieces)|pcs\s*per\s*batch)", re.I)


def is_non_ingredient(name):
    s = str(name).strip()
    return bool(s) and bool(NON_ING_PAT.match(s))


def normalize_recipe_df(df):
    """Same columns, clean types. Empty rows are kept so a newly added editor row doesn't vanish."""
    df = pd.DataFrame() if df is None else df.copy()
    for c in RECIPE_COLS:
        if c not in df.columns:
            df[c] = None
    df = df[RECIPE_COLS].reset_index(drop=True)
    df["Category"] = df["Category"].fillna("MIX").astype(str).str.strip().str.upper().replace({"": "MIX", "NAN": "MIX"})
    df["Ingredient"] = df["Ingredient"].fillna("").astype(str).str.strip().replace({"nan": "", "None": ""})
    df["Item_Code"] = df["Item_Code"].fillna("MANUAL").astype(str).str.strip().replace({"": "MANUAL", "nan": "MANUAL"})
    df["Quantity_KG"] = pd.to_numeric(df["Quantity_KG"], errors="coerce")
    df["Rate_Per_KG"] = pd.to_numeric(df["Rate_Per_KG"], errors="coerce").fillna(0.0)
    return df


def usable_rows(df):
    """Rows that count for costing: has a name and a weight above zero."""
    df = normalize_recipe_df(df)
    keep = (df["Ingredient"] != "") & (df["Quantity_KG"].fillna(0) > 0) & ~df["Ingredient"].map(is_non_ingredient)
    return df[keep].reset_index(drop=True)


def apply_editor_changes(df, changes):
    """Apply a st.data_editor change-set (edited/deleted/added rows) to the source DataFrame."""
    df = df.reset_index(drop=True).copy()
    for pos, cols in (changes or {}).get("edited_rows", {}).items():
        for col, val in cols.items():
            if col not in df.columns:
                continue
            try:
                df.at[int(pos), col] = val
            except (TypeError, ValueError):
                df[col] = df[col].astype(object)
                df.at[int(pos), col] = val
    deleted = (changes or {}).get("deleted_rows", [])
    if deleted:
        df = df.drop(index=[d for d in deleted if d in df.index])
    added = [{k: v for k, v in row.items() if k != "_index"} for row in (changes or {}).get("added_rows", [])]
    if added:
        df = pd.concat([df, pd.DataFrame(added)], ignore_index=True)
    return df.reset_index(drop=True)


def clean_unit(unit):
    return "kg" if str(unit or "").strip().lower() in ("kg", "kgs") else "pc"


def clean_yield(value, unit):
    """Pieces are whole numbers; a KG yield keeps its decimals (4.3 KG)."""
    n = to_float(value, 0.0)
    if clean_unit(unit) == "kg":
        return round(n, 4) if n > 0 else 1.0
    return max(int(n or 100), 1)


def fmt_yield(value, unit):
    return f"{value:,.3f}".rstrip("0").rstrip(".") + " KG" if clean_unit(unit) == "kg" else f"{int(value):,} Pcs"


def new_entry(df, yield_pcs, sell_price=None, unit="pc"):
    sp = to_float(sell_price, None) if sell_price is not None else None
    df = normalize_recipe_df(df)
    df = df[~df["Ingredient"].map(is_non_ingredient)].reset_index(drop=True)
    return {"df": df, "yield_pcs": clean_yield(yield_pcs, unit), "unit": clean_unit(unit),
            "uid": uuid.uuid4().hex[:8], "sell_price": sp if sp and sp > 0 else None}


# ----------------- SAVE / LOAD (so recipes survive a page refresh) -----------------
STORE_FILE = "nova_recipe_store.json"
EMPTY_PRICE_DF = pd.DataFrame(columns=["No.", "Description", "Base Unit of Measure", "Unit Cost"])


def _records(df):
    clean = df.astype(object).where(df.notna(), None)
    return clean.to_dict("records")


def state_to_json(book, price_df):
    price_df = EMPTY_PRICE_DF if price_df is None else price_df
    return json.dumps({
        "app": "nova-ai-recipe-studio", "version": 2,
        "saved_on": datetime.datetime.now().strftime("%d-%m-%Y %H:%M"),
        "recipes": [{"name": n, "yield_pcs": e.get("yield_pcs", 100), "unit": clean_unit(e.get("unit")), "sell_price": e.get("sell_price"),
                     "rows": _records(normalize_recipe_df(e["df"]))} for n, e in book.items()],
        "custom_alias": st.session_state.get("custom_alias", {}),
        "price_list": {"columns": [str(c) for c in price_df.columns],
                       "data": [[None if pd.isna(v) else (v if isinstance(v, (int, float, str, bool)) else str(v))
                                 for v in row] for row in price_df.itertuples(index=False)]},
        "rm_json": rm_json(),
    }, ensure_ascii=False, indent=1)


def json_to_state(text):
    data = json.loads(text)
    book = {}
    for r in data.get("recipes", []):
        name = str(r.get("name", "")).strip().upper()
        if name:
            book[name] = new_entry(pd.DataFrame(r.get("rows", [])), r.get("yield_pcs", 100), r.get("sell_price"), r.get("unit"))
    pl = data.get("price_list") or {}
    price_df = pd.DataFrame(pl.get("data", []), columns=pl.get("columns") or EMPTY_PRICE_DF.columns)
    alias = {str(k).lower(): str(v).lower() for k, v in (data.get("custom_alias") or {}).items()}
    return book, price_df, alias


def load_store_rm():
    try:
        with open(STORE_FILE, "r", encoding="utf-8") as f:
            return rm_from_text(f.read())
    except OSError:
        return None


def load_store_file():
    try:
        with open(STORE_FILE, "r", encoding="utf-8") as f:
            book, price_df, alias = json_to_state(f.read())
        return (book, price_df, alias) if book else None
    except (OSError, ValueError, TypeError, KeyError):
        return None


def autosave(book, price_df):
    try:
        payload = state_to_json(book, price_df)
        body = payload.split('"recipes"', 1)[1]
        if body != st.session_state.get("_saved_body"):
            with open(STORE_FILE, "w", encoding="utf-8") as f:
                f.write(payload)
            st.session_state._saved_body = body
    except Exception:
        pass  # saving is best-effort; the Backup button is the safe copy


# ----------------- SESSION STATE -----------------
_loaded = None if "recipe_book" in st.session_state else load_store_file()
if _loaded:
    st.session_state.recipe_book, st.session_state.price_list_df, st.session_state.custom_alias = _loaded
    st.session_state.flash_msg = ("success", f"💾 Pichla saved data load ho gaya: {len(_loaded[0])} recipe(s).")
if "recipe_book" not in st.session_state:
    st.session_state.recipe_book = {
        "WALNUT BAKLAVA": new_entry(pd.DataFrame([
            {"Category": "BASE SHEET", "Ingredient": "Fillo Sheet", "Item_Code": "RM0165", "Quantity_KG": 0.360, "Rate_Per_KG": 521.13},
            {"Category": "MIX", "Ingredient": "Kaju 04 Pcs", "Item_Code": "RM0067", "Quantity_KG": 0.600, "Rate_Per_KG": 841.87},
            {"Category": "MIX", "Ingredient": "Walnut", "Item_Code": "RM0505", "Quantity_KG": 0.350, "Rate_Per_KG": 1150.00},
            {"Category": "MIX", "Ingredient": "(Amul) Salted Butter", "Item_Code": "RM0052", "Quantity_KG": 0.320, "Rate_Per_KG": 537.50},
            {"Category": "MIX", "Ingredient": "Milk Maid", "Item_Code": "RM0300", "Quantity_KG": 0.220, "Rate_Per_KG": 327.88},
            {"Category": "SUGAR SYRUP", "Ingredient": "Sugar (D.F)", "Item_Code": "RM0046", "Quantity_KG": 0.500, "Rate_Per_KG": 65.27},
            {"Category": "SUGAR SYRUP", "Ingredient": "Honey", "Item_Code": "RM0220", "Quantity_KG": 0.150, "Rate_Per_KG": 311.10},
        ]), 215)
    }

defaults = {
    "price_list_df": EMPTY_PRICE_DF.copy(),
    "price_lookup_dict": {},
    "price_file_sig": None,
    "ed_ver": 0,
    "pl_ver": 0,
    "map_ver": 0,
    "custom_alias": {},
}
if "flash_msg" not in st.session_state:
    st.session_state.flash_msg = None
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ----------------- NUTRITION & ALIAS MAPS -----------------
NUTRIENTS_DB = {
    "kaju": {"kcal": 553.0, "protein": 18.2, "fat": 43.8, "carbs": 30.2},
    "cashew": {"kcal": 553.0, "protein": 18.2, "fat": 43.8, "carbs": 30.2},
    "pisi kaju": {"kcal": 553.0, "protein": 18.2, "fat": 43.8, "carbs": 30.2},
    "sugar": {"kcal": 387.0, "protein": 0.0, "fat": 0.0, "carbs": 100.0},
    "suger": {"kcal": 387.0, "protein": 0.0, "fat": 0.0, "carbs": 100.0},
    "ghee": {"kcal": 900.0, "protein": 0.0, "fat": 100.0, "carbs": 0.0},
    "butter": {"kcal": 717.0, "protein": 0.85, "fat": 81.0, "carbs": 0.06},
    "milk maid": {"kcal": 321.0, "protein": 7.9, "fat": 8.7, "carbs": 54.4},
    "condence": {"kcal": 321.0, "protein": 7.9, "fat": 8.7, "carbs": 54.4},
    "milk": {"kcal": 42.0, "protein": 3.4, "fat": 1.0, "carbs": 5.0},
    "pista": {"kcal": 562.0, "protein": 20.0, "fat": 45.0, "carbs": 28.0},
    "pistachio": {"kcal": 562.0, "protein": 20.0, "fat": 45.0, "carbs": 28.0},
    "almond": {"kcal": 579.0, "protein": 21.1, "fat": 49.9, "carbs": 21.6},
    "badam": {"kcal": 579.0, "protein": 21.1, "fat": 49.9, "carbs": 21.6},
    "walnut": {"kcal": 654.0, "protein": 15.2, "fat": 65.2, "carbs": 13.7},
    "coconut": {"kcal": 660.0, "protein": 6.9, "fat": 64.5, "carbs": 23.7},
    "honey": {"kcal": 304.0, "protein": 0.3, "fat": 0.0, "carbs": 82.4},
    "maida": {"kcal": 364.0, "protein": 10.3, "fat": 1.0, "carbs": 76.3},
    "fillo": {"kcal": 300.0, "protein": 8.0, "fat": 4.0, "carbs": 60.0},
    "filow": {"kcal": 300.0, "protein": 8.0, "fat": 4.0, "carbs": 60.0},
    "cardamom": {"kcal": 311.0, "protein": 11.0, "fat": 7.0, "carbs": 68.0},
    "cinnamon": {"kcal": 247.0, "protein": 4.0, "fat": 1.2, "carbs": 80.6},
    "cinemon": {"kcal": 247.0, "protein": 4.0, "fat": 1.2, "carbs": 80.6},
    "chocolate": {"kcal": 546.0, "protein": 4.9, "fat": 31.3, "carbs": 61.0},
    "water": {"kcal": 0.0, "protein": 0.0, "fat": 0.0, "carbs": 0.0},
    "salt": {"kcal": 0.0, "protein": 0.0, "fat": 0.0, "carbs": 0.0},
    "citric": {"kcal": 0.0, "protein": 0.0, "fat": 0.0, "carbs": 0.0},
    "cytric": {"kcal": 0.0, "protein": 0.0, "fat": 0.0, "carbs": 0.0},
}

ALIAS_MAP = {
    "fillo sheet": "filow sheet",
    "kaju 04 pcs": "cashew 4 pcs",
    "kaju 08 pcs": "cashew 4 pcs",
    "pisi kaju": "cashew 4 pcs",
    "milk maid": "milkmaid big",
    "condence milk": "milkmaid big",
    "(amul) salted butter": "butter salted",
    "salted butter": "butter salted",
    "sugar (d.f)": "breakfast sugar",
    "suger (d.f)": "breakfast sugar",
    "suger": "sugar",
    "cytrick (char minar)": "citric char minar",
    "cytric (char minar)": "citric char minar",
    "cytric": "citric char minar",
    "cinemon stick": "cinnamon stick",
    "cardamom": "green cardamom",
    "badam": "almond factory",
    "icing suger": "icing sugar",
    "s.c pista": "pishori pista",
    "pista green": "pishori pista",
    "salt": "tata salt",
    "milk": "fresh milk",
}


def get_nutrients(ingredient_name):
    nl = str(ingredient_name).lower()
    for k, v in NUTRIENTS_DB.items():
        if k in nl:
            return v
    return {"kcal": 400.0, "protein": 5.0, "fat": 10.0, "carbs": 70.0}


def detect_price_columns(df):
    """Find code / description / UOM / cost columns by header name, not by position."""
    cols = list(df.columns)
    low = {c: str(c).strip().lower() for c in cols}

    def first(pred):
        return next((c for c in cols if pred(low[c])), None)

    desc = first(lambda s: "desc" in s) or first(lambda s: "name" in s) \
        or first(lambda s: "item" in s and "code" not in s and "no" not in s.split())
    code = first(lambda s: "code" in s) or first(lambda s: s in ("no", "no.", "item no", "item no.", "s.no", "sku"))
    cost = first(lambda s: "unit cost" in s) or first(lambda s: "cost" in s) \
        or first(lambda s: "rate" in s) or first(lambda s: "price" in s)
    uom = first(lambda s: "uom" in s or "measure" in s) or first(lambda s: "unit" in s and "cost" not in s)
    return code, desc, uom, cost


def build_price_lookup(df_price):
    lookup = {}
    if df_price is None or df_price.empty:
        return lookup
    code_col, desc_col, _, cost_col = detect_price_columns(df_price)
    if not desc_col or not cost_col:
        return lookup
    for _, row in df_price.iterrows():
        desc = str(row.get(desc_col, "")).strip().lower()
        code = str(row.get(code_col, "MANUAL")).strip() if code_col else "MANUAL"
        if not code or code.lower() == "nan":
            code = "MANUAL"
        cost = to_float(row.get(cost_col))
        if desc and desc != "nan":
            lookup[desc] = (code, cost)
    return lookup



SYNONYMS = {"kaju": "cashew", "cashews": "cashew", "pista": "pistachio", "pistachios": "pistachio",
            "badam": "almond", "almonds": "almond", "suger": "sugar", "cytric": "citric", "cytrick": "citric",
            "cinemon": "cinnamon", "condence": "condensed", "condense": "condensed", "til": "sesame",
            "elaichi": "cardamom", "akhrot": "walnut", "walnuts": "walnut", "choco": "chocolate",
            "filow": "fillo", "filo": "fillo", "phyllo": "fillo", "shakkar": "sugar", "makhan": "butter"}
STOP_TOKENS = {"pcs", "pc", "kg", "kgs", "gm", "gms", "g", "ml", "ltr", "the", "and", "of", "for", "big", "small",
               "pack", "packet", "new", "nos", "no", "brand", "best", "quality", "premium"}
GENERIC_TOKENS = {"acid", "powder", "oil", "paste", "filling", "essence", "flavour", "flavor", "syrup", "sheet",
                  "color", "colour", "seeds", "seed", "sauce", "mix", "compound"}
DISTINCT_TOKENS = {"white", "dark", "milk", "green", "black", "red", "brown", "yellow", "salted", "unsalted",
                   "roasted", "raw", "sweet", "bitter"}


@functools.lru_cache(maxsize=20000)
def _tokens(text):
    out = []
    for w in re.findall(r"[a-z]+", str(text).lower()):
        w = SYNONYMS.get(w, w)
        if len(w) >= 2 and w not in STOP_TOKENS:
            out.append(w)
    return frozenset(out)


def _squash(text):
    return re.sub(r"[^a-z0-9]+", "", str(text).lower())


def _token_match(name, price_lookup):
    want = _tokens(name)
    if not want:
        return None
    want_d = want & DISTINCT_TOKENS
    core = want - DISTINCT_TOKENS - GENERIC_TOKENS  # the word that says what the thing is ("chocolate", "pistachio")
    best, best_score = None, 0.0
    for desc, val in price_lookup.items():
        have = _tokens(desc)
        common = want & have
        if not common or common <= GENERIC_TOKENS or (core and not (common & core)):
            continue
        have_d = have & DISTINCT_TOKENS
        if want_d and have_d and want_d.isdisjoint(have_d):
            continue  # e.g. white chocolate must not take the dark chocolate rate
        score = len(common) / len(want) + 0.1 * difflib.SequenceMatcher(None, name, desc).ratio()
        if score > best_score:
            best, best_score = val, score
    return best if best_score >= 0.5 else None


def match_rate_and_code(ing_name, price_lookup):
    clean = re.sub(r"\s+", " ", str(ing_name).strip().lower())
    if not price_lookup or not clean or clean == "nan" or is_non_ingredient(clean):
        return "MANUAL", 0.0
    custom = st.session_state.get("custom_alias", {})
    if custom.get(clean) in price_lookup:
        return price_lookup[custom[clean]]
    mapped = ALIAS_MAP.get(clean, clean)
    for key in (mapped, clean):
        if key in price_lookup:
            return price_lookup[key]
    squashed = {_squash(k): v for k, v in price_lookup.items()}
    for key in (mapped, clean):
        if _squash(key) in squashed:
            return squashed[_squash(key)]
    for target in (mapped, clean):
        for k, v in price_lookup.items():
            if len(k) >= 4 and (target in k or k in target):
                return v
    found = _token_match(mapped, price_lookup) or _token_match(clean, price_lookup)
    return found if found else ("MANUAL", 0.0)


def apply_price_list(df, lookup):
    """Fill Item_Code and Rate_Per_KG from the rate list wherever an ingredient matches."""
    df = normalize_recipe_df(df)
    if not lookup:
        return df
    for i, r in df.iterrows():
        code, rate = match_rate_and_code(r["Ingredient"], lookup)
        if rate > 0:
            df.at[i, "Item_Code"] = code
            df.at[i, "Rate_Per_KG"] = rate
    return df


def set_price_list(df):
    """Store a new rate list and re-price every recipe once (manual rate edits after this are kept)."""
    df = df.reset_index(drop=True)
    st.session_state.price_list_df = df
    lookup = build_price_lookup(df)
    st.session_state.price_lookup_dict = lookup
    for entry in st.session_state.recipe_book.values():
        entry["df"] = apply_price_list(entry["df"], lookup)
    st.session_state.ed_ver += 1
    return lookup


def parse_price_list_file(file_obj):
    file_obj.seek(0)
    raw = pd.read_excel(file_obj, header=None)
    hdr_row = 0
    for r_i, r in raw.iterrows():
        vals = [str(x).strip().lower() for x in r.tolist() if pd.notnull(x)]
        if any("desc" in v or "item" in v for v in vals) and any("cost" in v or "rate" in v or "price" in v for v in vals):
            hdr_row = r_i
            break
    file_obj.seek(0)
    return pd.read_excel(file_obj, header=hdr_row).dropna(how="all")



def _cell_text(v):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _is_header_row(cells):
    low = [c.lower() for c in cells if c]
    if low and is_non_ingredient(low[0]) and "total" in low[0]:
        return False  # "TOTAL INGREDIENT QUANTITY | gm" is a total line, not a header
    if any(c in ("product name", "recipe name") for c in low):
        return False  # a master list of many products, not one recipe
    has_ing = any("ingredient" in c or c in ("item", "items", "item name", "material", "raw material",
                                                 "description", "particulars") for c in low)
    has_qty = any(any(t in c for t in ("qty", "quantity", "weight", "wt", "gm", "gram", "kg")) for c in low)
    return has_ing and has_qty


def _unit_factor(unit):
    u = re.sub(r"[^a-z]", "", str(unit).lower())
    if u in ("g", "gm", "gms", "gr", "gram", "grams", "ml"):
        return 0.001
    if u in ("pc", "pcs", "piece", "pieces", "nos", "no"):
        return 0.015  # rough weight of one piece; check these rows by hand
    return 1.0


def _first_number(cells, skip=0):
    for c in cells[skip:]:
        v = to_float(c, None)
        if v is not None and v > 0:
            return v
    return None


def parse_recipe_excel(file_obj, sheet_name, price_lookup):
    """Return a list of (title, ingredients_df, yield or None if not found, "pc" or "kg"). One sheet may hold several recipes one below another."""
    file_obj.seek(0)
    raw = pd.read_excel(file_obj, sheet_name=sheet_name, header=None)
    rows = [[_cell_text(v) for v in r] for r in raw.itertuples(index=False)]
    if not rows:
        return []

    headers = [i for i, r in enumerate(rows) if _is_header_row(r)]
    if not headers:
        headers = [i for i, r in enumerate(rows) if any("ingredient" in c.lower() or "item" in c.lower() for c in r)
                   and not any(c.lower() in ("product name", "recipe name") for c in r)][:1]
    if not headers:
        return []

    sheet_title = re.sub(r"^\s*recipe\s*[-:–]?\s*", "", sheet_name, flags=re.I).strip().upper() or sheet_name.upper()

    def title_above(h, floor):
        for i in range(h - 1, max(floor, h - 7) - 1, -1):
            texts = [c for c in rows[i] if c]
            if not texts:
                continue
            texts = [c for c in texts if to_float(c, None) is None and not YIELD_PAT.search(c)
                     and c.lower() not in ("pc", "pcs", "kg")] or texts
            if len(texts) >= 2 and re.fullmatch(r"[A-Z]*\d+[A-Z]?", texts[0].upper()):
                texts = texts[1:]  # leading product code such as FGBK0281; the name is the next cell
            first = re.sub(r"\s*\(RM CODES\)\s*$", "", texts[0], flags=re.I)
            if len(texts) <= 2 and to_float(first, None) is None and not is_non_ingredient(first) \
                    and not YIELD_PAT.search(first) and len(first) >= 3:
                return i, re.sub(r"^\s*recipe\s*(name)?\s*[-:–]?\s*", "", first, flags=re.I).strip().upper()
        return None, None

    titles = []
    for k, h in enumerate(headers):
        floor = headers[k - 1] + 1 if k else 0
        titles.append(title_above(h, floor))

    results, last_rate_c = [], None
    for k, h in enumerate(headers):
        hdr = [c.lower() for c in rows[h]]

        def find(pred):
            return next((j for j, c in enumerate(hdr) if c and pred(c)), None)

        ing_c = find(lambda c: "ingredient" in c)
        if ing_c is None:
            ing_c = find(lambda c: any(t in c for t in ("item", "material", "description", "particular")) and "code" not in c)
        if ing_c is None:
            ing_c = 0
        qty_c = find(lambda c: any(t in c for t in ("qty", "quantity", "weight", "wt")) and "per" not in c)
        if qty_c is None:
            qty_c = find(lambda c: "base" in c or "gm" in c or "kg" in c)
        unit_c = find(lambda c: c in ("unit", "units", "uom") or "uom" in c or c.startswith("unit"))
        cat_c = find(lambda c: "cat" in c or "section" in c)
        code_c = find(lambda c: "code" in c)
        rate_c = find(lambda c: c == "rate" or c.startswith(("rate/", "rate /", "rate per", "rate (")))
        if rate_c is None and last_rate_c is not None and not (last_rate_c < len(hdr) and hdr[last_rate_c]):
            rate_c = last_rate_c  # only the first table in the sheet has the RATE heading
        last_rate_c = rate_c
        hdr_unit = rows[h][qty_c] if qty_c is not None else ""
        hdr_factor = 0.001 if re.search(r"\b(gm|gms|g|gram|grams|ml)\b|\(g\)", hdr_unit.lower()) else 1.0

        stop = len(rows)
        if k + 1 < len(headers):
            next_title_row = titles[k + 1][0]
            stop = next_title_row if next_title_row is not None else headers[k + 1]

        yield_pcs, yield_unit, cur_cat, items = None, "pc", "MIX", []
        for i in range(h + 1, stop):
            r = rows[i]
            texts = [c for c in r if c]
            if not texts:
                continue
            if YIELD_PAT.search(texts[0]):
                y = _first_number(r, r.index(texts[0]) + 1) or to_float((re.findall(r"\d+", texts[0]) or [None])[-1], None)
                if y and yield_pcs is None:
                    yield_unit = "kg" if re.search(r"\bkgs?\b", " ".join(texts), re.I) \
                        and not re.search(r"pcs|pieces|nos", texts[0], re.I) else "pc"
                    yield_pcs = clean_yield(y, yield_unit)
                continue
            name = r[ing_c] if ing_c < len(r) else ""
            if not name or is_non_ingredient(name) or to_float(name, None) is not None:
                continue
            qty = to_float(r[qty_c], 0.0) if (qty_c is not None and qty_c < len(r)) else 0.0
            if qty <= 0:
                if len(texts) == 1:  # a lone label such as "BASE SHEET" or "SUGAR SYRUP" starts a new section
                    cur_cat = name.upper()
                continue
            if unit_c is not None and unit_c < len(r) and r[unit_c]:
                factor = _unit_factor(r[unit_c])
            else:
                factor = hdr_factor
            cat = r[cat_c].upper() if (cat_c is not None and cat_c < len(r) and r[cat_c]) else cur_cat
            code, rate = match_rate_and_code(name, price_lookup)
            if rate <= 0:  # not in the rate list: use the code and rate written in the recipe sheet itself
                if code_c is not None and code_c < len(r) and r[code_c]:
                    code = r[code_c]
                if rate_c is not None and rate_c < len(r):
                    rate = max(to_float(r[rate_c]), 0.0)
            items.append({"Category": cat, "Ingredient": name, "Item_Code": code,
                          "Quantity_KG": round(qty * factor, 8), "Rate_Per_KG": rate})

        if yield_pcs is None:  # some sheets put the yield above the table
            t_row = titles[k][0] if titles[k][0] is not None else max(h - 6, 0)
            for i in range(t_row, h):
                y_c = next((j for j, c in enumerate(rows[i]) if c and YIELD_PAT.search(c)), None)
                if y_c is not None:
                    y = _first_number(rows[i], y_c + 1)
                    in_kg = any(c.lower() in ("kg", "kgs") for c in rows[i][y_c + 1:])
                    if y:
                        yield_unit = "kg" if in_kg else "pc"
                        yield_pcs = clean_yield(y, yield_unit)
                        break

        if not items:
            continue
        title = titles[k][1] or (sheet_title if len(headers) == 1 else f"{sheet_title} - {k + 1}")
        used, base, n = {res[0] for res in results}, title, 2
        while title in used:  # same product twice in one sheet: keep both
            title, n = f"{base} ({n})", n + 1
        results.append((title, pd.DataFrame(items, columns=RECIPE_COLS), yield_pcs, yield_unit))
    return results


def get_secret_api_key():
    for name in ("GEMINI_API_KEY", "GOOGLE_API_KEY"):
        try:
            value = st.secrets.get(name)
        except Exception:
            value = None
        if value:
            return value
    return ""


def extract_recipe_from_image(image_bytes, mime_type, api_key, price_lookup):
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=api_key)
    prompt = (
        "Read this bakery/sweet recipe image carefully. Extract the recipe title, yield pieces (if shown, else 100), "
        "and every ingredient with category (Base Sheet / Mix / Sugar Syrup) and weight converted to KG "
        "(600 gm -> 0.600, 24 pcs fillo -> 0.360). Return ONLY valid JSON: "
        '{"recipe_title": "string", "yield_pcs": 100, "ingredients": [{"Category": "MIX", "Ingredient": "string", "Quantity_KG": 0.0}]}'
    )
    resp = client.models.generate_content(
        model=GEMINI_MODEL,
        contents=[types.Part.from_bytes(data=image_bytes, mime_type=mime_type), prompt],
        config={"response_mime_type": "application/json"},
    )
    txt = re.sub(r"^```(?:json)?|```$", "", (resp.text or "").strip(), flags=re.MULTILINE).strip()
    data = json.loads(txt)
    title = str(data.get("recipe_title") or "PHOTO RECIPE").strip().upper()
    ypcs = int(to_float(data.get("yield_pcs"), 100) or 100)
    rows = []
    for it in data.get("ingredients", []):
        nm = str(it.get("Ingredient", "")).strip()
        qkg = to_float(it.get("Quantity_KG"))
        cat = str(it.get("Category", "MIX")).strip().upper()
        if nm and qkg > 0:
            code, rate = match_rate_and_code(nm, price_lookup)
            rows.append({"Category": cat, "Ingredient": nm, "Item_Code": code,
                         "Quantity_KG": round(qkg, 4), "Rate_Per_KG": rate})
    return title, ypcs, pd.DataFrame(rows, columns=RECIPE_COLS)


# ----------------- EXCEL BUILDER -----------------
# Sheet names start with a digit, so Excel needs them quoted inside formulas.
SH_VIEW = "'1_Dropdown_Recipe_Viewer'"
SH_RL = "'3_Colorful_Rate_List'"
SH_DB = "'4_Recipe_Master_DB'"
SH_LK = "'5_Recipe_List_Lookup'"


def generate_super_colorful_excel(recipe_book, price_df, mrp_mult=4.0, oh_pct=0.05):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    f_ban = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    f_sub = Font(name="Calibri", size=10, italic=True, color="FEF08A")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_dat = Font(name="Calibri", size=10, bold=False, color="0F172A")
    f_bld = Font(name="Calibri", size=10, bold=True, color="0F172A")
    f_dd = Font(name="Calibri", size=13, bold=True, color="7C2D12")
    f_kl = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    f_kv = Font(name="Calibri", size=13, bold=True, color="0F172A")

    thin = Side(border_style="thin", color="CBD5E1")
    med_gold = Side(border_style="medium", color="D97706")
    med_dark = Side(border_style="medium", color="1E1B4B")
    dbl_dark = Side(border_style="double", color="1E1B4B")
    b_c = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_dd = Border(left=med_gold, right=med_gold, top=med_gold, bottom=med_gold)
    b_h = Border(left=thin, right=thin, top=med_dark, bottom=med_dark)
    b_t = Border(left=thin, right=thin, top=thin, bottom=dbl_dark)

    kpi_styles = [("0284C7", "E0F2FE"), ("059669", "D1FAE5"), ("D97706", "FEF3C7"),
                  ("E11D48", "FFE4E6"), ("7C3AED", "EDE9FE")]

    # Clean every recipe once, so NaN never reaches the workbook
    clean_book = {name.upper(): {"df": usable_rows(info["df"]), "unit": clean_unit(info.get("unit")),
                                 "yield_pcs": clean_yield(info.get("yield_pcs", 100), info.get("unit"))}
                  for name, info in recipe_book.items()}
    recipe_names = list(clean_book.keys())

    db_rows = []
    for r_name in recipe_names:
        info = clean_book[r_name]
        for idx, (_, row) in enumerate(info["df"].iterrows(), 1):
            ing = row["Ingredient"].upper()
            db_rows.append((r_name, idx, row["Category"], ing, row["Item_Code"].upper(),
                            float(row["Quantity_KG"]), float(row["Rate_Per_KG"]),
                            get_nutrients(ing)["kcal"], info["yield_pcs"]))

    db_end = max(len(db_rows) + 1, 2)
    lk_end = max(len(recipe_names) + 1, 2)
    has_prices = price_df is not None and not price_df.empty
    rl_end = max(len(price_df) + 7, 8) if has_prices else 8
    max_ing = max((len(v["df"]) for v in clean_book.values()), default=0)
    max_slots = max(20, max_ing)  # never cut off long recipes

    # TAB 1: 1_Dropdown_Recipe_Viewer
    ws_sel = wb.create_sheet(title="1_Dropdown_Recipe_Viewer")
    ws_sel.sheet_properties.tabColor = "7C3AED"
    ws_sel.views.sheetView[0].showGridLines = False

    ws_sel.merge_cells("B2:J2")
    ws_sel["B2"] = "✨ THE HAZELNUT FACTORY — SUPER COLORFUL DROPDOWN RECIPE & COSTING STUDIO"
    ws_sel["B2"].font = f_ban
    ws_sel["B2"].fill = PatternFill("solid", fgColor="3B0764")
    ws_sel["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sel.row_dimensions[2].height = 34

    ws_sel.merge_cells("B3:J3")
    ws_sel["B3"] = "▼ Cell D5 Dropdown Se Recipe Chunein — Ingredients, Live Rate List Cost, MRP Aur Killori Apne Aap Update Honge!"
    ws_sel["B3"].font = f_sub
    ws_sel["B3"].fill = PatternFill("solid", fgColor="581C87")
    ws_sel["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sel.row_dimensions[3].height = 20

    ws_sel.row_dimensions[5].height = 28
    ws_sel.merge_cells("B5:C5")
    ws_sel["B5"] = "👇 SELECT RECIPE:"
    ws_sel["B5"].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws_sel["B5"].fill = PatternFill("solid", fgColor="C2410C")
    ws_sel["B5"].alignment = Alignment(horizontal="center", vertical="center")

    ws_sel.merge_cells("D5:F5")
    ws_sel["D5"] = recipe_names[0] if recipe_names else ""
    ws_sel["D5"].font = f_dd
    ws_sel["D5"].alignment = Alignment(horizontal="center", vertical="center")
    for cc in (4, 5, 6):
        ws_sel.cell(5, cc).border = b_dd
        ws_sel.cell(5, cc).fill = PatternFill("solid", fgColor="FEF08A")

    ws_sel["G5"] = "MRP Multiplier:"
    ws_sel["G5"].font = f_bld
    ws_sel["G5"].alignment = Alignment(horizontal="right", vertical="center")
    ws_sel["H5"] = float(mrp_mult)
    ws_sel["H5"].font = f_dd
    ws_sel["H5"].fill = PatternFill("solid", fgColor="FEF08A")
    ws_sel["H5"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sel["H5"].number_format = '0.0"x"'
    ws_sel["H5"].border = b_dd

    ws_sel["I5"] = "Overhead %:"
    ws_sel["I5"].font = f_bld
    ws_sel["I5"].alignment = Alignment(horizontal="right", vertical="center")
    ws_sel["J5"] = float(oh_pct)
    ws_sel["J5"].font = f_dd
    ws_sel["J5"].fill = PatternFill("solid", fgColor="FEF08A")
    ws_sel["J5"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sel["J5"].number_format = "0.0%"
    ws_sel["J5"].border = b_dd

    dv = DataValidation(type="list", formula1=f"={SH_LK}!$A$2:$A${lk_end}", allow_blank=False)
    ws_sel.add_data_validation(dv)
    dv.add(ws_sel["D5"])

    tbl_hdr = 10
    ws_sel.row_dimensions[tbl_hdr].height = 26
    sel_hdrs = ["S.NO.", "CATEGORY", "INGREDIENT ITEM", "ITEM CODE", "WEIGHT (KG)",
                "RATE / KG (₹)", "TOTAL COST (₹)", "KILLORI / 100G", "TOTAL KILLORI (KCAL)"]
    for idx_h, h in enumerate(sel_hdrs):
        c = ws_sel.cell(tbl_hdr, 2 + idx_h, h)
        c.font = f_hdr
        c.fill = PatternFill("solid", fgColor="6D28D9")
        c.border = b_h
        c.alignment = Alignment(horizontal="center" if idx_h not in (1, 2) else "left", vertical="center", wrap_text=True)

    s_r = 11
    db_rng = lambda col: f"{SH_DB}!${col}$2:${col}${db_end}"  # noqa: E731
    for slot in range(1, max_slots + 1):
        rr = s_r + slot - 1
        ws_sel.row_dimensions[rr].height = 20
        match = f'MATCH($D$5&"|"&{slot},{db_rng("J")},0)'

        ws_sel.cell(rr, 2, f'=IFERROR(INDEX({db_rng("B")},{match}),"")').alignment = Alignment(horizontal="center", vertical="center")
        ws_sel.cell(rr, 3, f'=IFERROR(INDEX({db_rng("C")},{match}),"")')
        ws_sel.cell(rr, 4, f'=IFERROR(INDEX({db_rng("D")},{match}),"")')
        ws_sel.cell(rr, 5, f'=IFERROR(INDEX({db_rng("E")},{match}),"")').alignment = Alignment(horizontal="center", vertical="center")
        ws_sel.cell(rr, 6, f'=IFERROR(INDEX({db_rng("F")},{match}),0)').number_format = "0.000"
        ws_sel.cell(rr, 7, f'=IF(D{rr}="","",IFERROR(VLOOKUP(E{rr},{SH_RL}!$B$8:$F${rl_end},5,FALSE),'
                           f'IFERROR(INDEX({db_rng("G")},{match}),0)))').number_format = "₹#,##0.00"
        ws_sel.cell(rr, 8, f'=IF(F{rr}=0,0,F{rr}*G{rr})').number_format = "₹#,##0.00"
        ws_sel.cell(rr, 9, f'=IFERROR(INDEX({db_rng("H")},{match}),0)').number_format = "0.0"
        ws_sel.cell(rr, 10, f'=(F{rr}*10)*I{rr}').number_format = "#,##0.0"

        for ci in range(2, 11):
            cell = ws_sel.cell(rr, ci)
            cell.font = f_dat
            cell.border = b_c
            if ci >= 6:
                cell.alignment = Alignment(horizontal="right", vertical="center")
            if slot % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F5F3FF")

    e_r = s_r + max_slots - 1
    tot_r = e_r + 1
    ws_sel.row_dimensions[tot_r].height = 24
    ws_sel.cell(tot_r, 4, "SELECTED RECIPE BATCH TOTAL")
    for ci, fmt in [(6, "0.000"), (8, "₹#,##0.00"), (10, "#,##0.0")]:
        ltr = get_column_letter(ci)
        c = ws_sel.cell(tot_r, ci, f"=SUM({ltr}{s_r}:{ltr}{e_r})")
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right", vertical="center")
    for ci in range(2, 11):
        ws_sel.cell(tot_r, ci).font = f_bld
        ws_sel.cell(tot_r, ci).fill = PatternFill("solid", fgColor="DDD6FE")
        ws_sel.cell(tot_r, ci).border = b_t

    ws_sel.row_dimensions[7].height = 18
    ws_sel.row_dimensions[8].height = 26
    unit_f = f'IFERROR(INDEX({SH_LK}!$C$2:$C${lk_end},MATCH($D$5,{SH_LK}!$A$2:$A${lk_end},0)),"PC")'
    kpi_defs = [
        (2, 3, f'="BATCH YIELD ("&{unit_f}&")"', f'=IFERROR(INDEX({SH_LK}!$B$2:$B${lk_end},MATCH($D$5,{SH_LK}!$A$2:$A${lk_end},0)),0)', "#,##0.###", kpi_styles[0]),
        (4, 5, "BATCH WEIGHT (KG)", f"=F{tot_r}", "0.000", kpi_styles[1]),
        (6, 7, "TOTAL COST + OH (₹)", f"=H{tot_r}*(1+$J$5)", "₹#,##0.00", kpi_styles[2]),
        (8, 8, f'="AUTO MRP / "&{unit_f}&" (₹)"', "=IF(B8>0,(F8/B8)*$H$5,0)", "₹#,##0.00", kpi_styles[3]),
        (9, 10, "KILLORI / 100G (KCAL)", f"=IF(D8>0,J{tot_r}/(D8*10),0)", "0.0", kpi_styles[4]),
    ]
    for cs, ce, lbl, form, fmt, (hh, bh) in kpi_defs:
        if ce > cs:
            ws_sel.merge_cells(start_row=7, start_column=cs, end_row=7, end_column=ce)
            ws_sel.merge_cells(start_row=8, start_column=cs, end_row=8, end_column=ce)
        ws_sel.cell(7, cs, lbl).font = f_kl
        ws_sel.cell(7, cs).alignment = Alignment(horizontal="center", vertical="center")
        cv = ws_sel.cell(8, cs, form)
        cv.font = f_kv
        cv.number_format = fmt
        cv.alignment = Alignment(horizontal="center", vertical="center")
        for cc in range(cs, ce + 1):
            ws_sel.cell(7, cc).fill = PatternFill("solid", fgColor=hh)
            ws_sel.cell(7, cc).border = b_c
            ws_sel.cell(8, cc).fill = PatternFill("solid", fgColor=bh)
            ws_sel.cell(8, cc).border = b_c

    ws_sel.conditional_formatting.add(f"H{s_r}:H{e_r}", DataBarRule(start_type="min", end_type="max", color="7C3AED"))
    ws_sel.conditional_formatting.add(f"J{s_r}:J{e_r}", DataBarRule(start_type="min", end_type="max", color="059669"))

    ch_ing = BarChart()
    ch_ing.type = "col"
    ch_ing.style = 10
    ch_ing.title = "INGREDIENT COST BREAKDOWN (SELECTED RECIPE)"
    ch_ing.y_axis.title = "COST (₹)"
    ch_ing.add_data(Reference(ws_sel, min_col=8, max_col=8, min_row=tbl_hdr, max_row=e_r), titles_from_data=True)
    ch_ing.set_categories(Reference(ws_sel, min_col=4, max_col=4, min_row=s_r, max_row=e_r))
    ch_ing.legend = None
    ch_ing.roundedCorners = False
    ch_ing.x_axis.delete = False
    ch_ing.y_axis.delete = False
    ch_ing.width = 21
    ch_ing.height = 10
    ws_sel.add_chart(ch_ing, f"B{tot_r + 2}")

    for ci, w in enumerate([3, 8, 22, 30, 14, 14, 15, 16, 15, 18], 1):
        ws_sel.column_dimensions[get_column_letter(ci)].width = w

    # TAB 2: 2_All_Recipes_Portfolio
    ws_port = wb.create_sheet(title="2_All_Recipes_Portfolio")
    ws_port.sheet_properties.tabColor = "0284C7"
    ws_port.views.sheetView[0].showGridLines = False

    ws_port.merge_cells("B2:J2")
    ws_port["B2"] = "📊 ALL RECIPES PORTFOLIO COMPARISON — COST, AUTO MRP & KILLORI"
    ws_port["B2"].font = f_ban
    ws_port["B2"].fill = PatternFill("solid", fgColor="0C4A6E")
    ws_port["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_port.row_dimensions[2].height = 32

    p_hdrs = ["RANK", "RECIPE NAME", "YIELD (PC / KG)", "BATCH WT (KG)", "RM COST (₹)",
              "TOTAL COST + OH (₹)", "COST / KG BATCH WT (₹)", "AUTO MRP / PC OR KG (₹)", "KILLORI / 100G"]
    ws_port.row_dimensions[4].height = 26
    for idx_h, h in enumerate(p_hdrs):
        c = ws_port.cell(4, 2 + idx_h, h)
        c.font = f_hdr
        c.fill = PatternFill("solid", fgColor="0284C7")
        c.border = b_h
        c.alignment = Alignment(horizontal="center" if idx_h != 1 else "left", vertical="center", wrap_text=True)

    p_end = 4 + len(recipe_names)
    for idx, r_name in enumerate(recipe_names):
        rr = 5 + idx
        ws_port.row_dimensions[rr].height = 21
        info = clean_book[r_name]
        df_i = info["df"]
        tot_kg = float(df_i["Quantity_KG"].sum())
        rm_c = float((df_i["Quantity_KG"] * df_i["Rate_Per_KG"]).sum())
        tot_k = sum(float(r["Quantity_KG"]) * 10.0 * get_nutrients(r["Ingredient"])["kcal"] for _, r in df_i.iterrows())

        ws_port.cell(rr, 2, f"=RANK(H{rr},$H$5:$H${p_end})").alignment = Alignment(horizontal="center")
        ws_port.cell(rr, 3, r_name).font = f_bld
        ws_port.cell(rr, 4, info["yield_pcs"]).number_format = '0.00" KG"' if info["unit"] == "kg" else '#,##0" PC"'
        ws_port.cell(rr, 5, round(tot_kg, 3)).number_format = "0.000"
        ws_port.cell(rr, 6, round(rm_c, 2)).number_format = "₹#,##0.00"
        ws_port.cell(rr, 7, f"=F{rr}*(1+{SH_VIEW}!$J$5)").number_format = "₹#,##0.00"
        ws_port.cell(rr, 8, f"=IF(E{rr}>0,G{rr}/E{rr},0)").number_format = "₹#,##0.00"
        ws_port.cell(rr, 9, f"=IF(D{rr}>0,(G{rr}/D{rr})*{SH_VIEW}!$H$5,0)").number_format = "₹#,##0.00"
        ws_port.cell(rr, 10, round(tot_k / (tot_kg * 10.0) if tot_kg > 0 else 0.0, 1)).number_format = "0.0"

        for ci in range(2, 11):
            cell = ws_port.cell(rr, ci)
            if ci != 3:
                cell.font = f_dat
            cell.border = b_c
            if idx % 2 == 1:
                cell.fill = PatternFill("solid", fgColor="E0F2FE")

    for ci, w in enumerate([3, 8, 25, 13, 15, 16, 18, 15, 18, 15], 1):
        ws_port.column_dimensions[get_column_letter(ci)].width = w

    # TAB 3: 3_Colorful_Rate_List
    ws_rl = wb.create_sheet(title="3_Colorful_Rate_List")
    ws_rl.sheet_properties.tabColor = "059669"

    ws_rl.merge_cells("A1:G1")
    ws_rl["A1"] = "💰 THE HAZELNUT FACTORY — SUPER COLORFUL RATE LIST MASTER"
    ws_rl["A1"].font = f_ban
    ws_rl["A1"].fill = PatternFill("solid", fgColor="064E3B")
    ws_rl["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_rl.row_dimensions[1].height = 32

    rl_hdr_r = 7
    rl_hdrs = ["S. NO.", "ITEM CODE", "CATEGORY", "DESCRIPTION", "UOM", "UNIT COST (₹)", "COST TIER"]
    ws_rl.row_dimensions[rl_hdr_r].height = 25
    for c_i, h in enumerate(rl_hdrs, 1):
        c = ws_rl.cell(rl_hdr_r, c_i, h)
        c.font = f_hdr
        c.fill = PatternFill("solid", fgColor="059669")
        c.border = b_h
        c.alignment = Alignment(horizontal="center" if c_i != 4 else "left", vertical="center")

    fl_rm = PatternFill("solid", fgColor="DBEAFE")
    fl_pm = PatternFill("solid", fgColor="FCE7F3")
    fl_prem = PatternFill("solid", fgColor="FEE2E2")
    fl_mid = PatternFill("solid", fgColor="FEF3C7")
    fl_eco = PatternFill("solid", fgColor="DCFCE7")

    if has_prices:
        code_col, desc_col, uom_col, cost_col = detect_price_columns(price_df)

        def cell_text(row, col, default=""):
            if col is None:
                return default
            v = row.get(col)
            return default if v is None or (isinstance(v, float) and math.isnan(v)) else str(v).strip()

        for idx, (_, r) in enumerate(price_df.iterrows()):
            rr = 8 + idx
            ws_rl.row_dimensions[rr].height = 20
            code_v = cell_text(r, code_col)
            desc_v = cell_text(r, desc_col).upper()
            uom_v = cell_text(r, uom_col, "KGS").upper()
            cost_v = to_float(r.get(cost_col)) if cost_col is not None else 0.0
            is_pm = code_v.upper().startswith("PM")

            ws_rl.cell(rr, 1, idx + 1).alignment = Alignment(horizontal="center", vertical="center")
            ws_rl.cell(rr, 2, code_v).alignment = Alignment(horizontal="center", vertical="center")
            ccat = ws_rl.cell(rr, 3, "PACKAGING (PM)" if is_pm else "RAW MATERIAL (RM)")
            ccat.alignment = Alignment(horizontal="center", vertical="center")
            ccat.fill = fl_pm if is_pm else fl_rm
            ws_rl.cell(rr, 4, desc_v).alignment = Alignment(horizontal="left", vertical="center")
            ws_rl.cell(rr, 5, uom_v).alignment = Alignment(horizontal="center", vertical="center")
            cc = ws_rl.cell(rr, 6, cost_v)
            cc.number_format = "₹#,##0.00"
            cc.alignment = Alignment(horizontal="right", vertical="center")
            ct = ws_rl.cell(rr, 7, f'=IF(F{rr}>=1000,"PREMIUM (>₹1000)",IF(F{rr}>=300,"MID-RANGE","ECONOMY"))')
            ct.alignment = Alignment(horizontal="center", vertical="center")
            ct.fill = fl_prem if cost_v >= 1000 else (fl_mid if cost_v >= 300 else fl_eco)

            for c_i in range(1, 8):
                cell = ws_rl.cell(rr, c_i)
                cell.font = f_bld if c_i in (3, 7) else f_dat
                cell.border = b_c
                if c_i not in (3, 7) and idx % 2 == 1:
                    cell.fill = PatternFill("solid", fgColor="ECFDF5")

    for c_i, w in enumerate([10, 14, 20, 42, 10, 18, 22], 1):
        ws_rl.column_dimensions[get_column_letter(c_i)].width = w

    # TAB 4: 4_Recipe_Master_DB
    ws_db = wb.create_sheet(title="4_Recipe_Master_DB")
    ws_db.sheet_properties.tabColor = "D97706"
    db_hdrs = ["RECIPE NAME", "S.NO.", "CATEGORY", "INGREDIENT ITEM", "ITEM CODE",
               "WEIGHT (KG)", "FALLBACK RATE", "KCAL / 100G", "YIELD (PC / KG)", "LOOKUP KEY"]
    for ci, h in enumerate(db_hdrs, 1):
        c = ws_db.cell(1, ci, h)
        c.font = f_hdr
        c.fill = PatternFill("solid", fgColor="B45309")
        c.border = b_h

    for idx, row_t in enumerate(db_rows, 2):
        for ci, val in enumerate(row_t, 1):
            c = ws_db.cell(idx, ci, val)
            c.border = b_c
            if idx % 2 == 1:
                c.fill = PatternFill("solid", fgColor="FFFBEB")
        ws_db.cell(idx, 10, f'=A{idx}&"|"&B{idx}').border = b_c

    for ci in range(1, 11):
        ws_db.column_dimensions[get_column_letter(ci)].width = 20

    # TAB 5: 5_Recipe_List_Lookup
    ws_lk = wb.create_sheet(title="5_Recipe_List_Lookup")
    ws_lk.sheet_properties.tabColor = "E11D48"
    for ci, h in enumerate(["RECIPE NAME", "YIELD", "UNIT"], 1):
        c = ws_lk.cell(1, ci, h)
        c.font = f_hdr
        c.fill = PatternFill("solid", fgColor="BE123C")
        c.border = b_h

    for idx, r_name in enumerate(recipe_names, 2):
        ws_lk.cell(idx, 1, r_name).border = b_c
        ws_lk.cell(idx, 2, clean_book[r_name]["yield_pcs"]).border = b_c
        ws_lk.cell(idx, 3, clean_book[r_name]["unit"].upper()).border = b_c
    ws_lk.column_dimensions["A"].width = 28
    ws_lk.column_dimensions["B"].width = 16

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


if not st.session_state.price_lookup_dict and not st.session_state.price_list_df.empty:
    st.session_state.price_lookup_dict = build_price_lookup(st.session_state.price_list_df)


# ----------------- CALLBACKS -----------------
def on_recipe_edit(recipe_name, editor_key):
    entry = st.session_state.recipe_book.get(recipe_name)
    if entry is None:
        return
    entry["df"] = normalize_recipe_df(apply_editor_changes(entry["df"], st.session_state.get(editor_key)))
    st.session_state.ed_ver += 1  # fresh editor on the saved data, so edits are never applied twice


def on_price_edit(editor_key):
    new_df = apply_editor_changes(st.session_state.price_list_df, st.session_state.get(editor_key))
    st.session_state.pl_ver += 1
    set_price_list(new_df)


def on_rename(old_name, name_key):
    book = st.session_state.recipe_book
    new_name = str(st.session_state.get(name_key, "")).strip().upper()
    if not new_name or new_name == old_name:
        st.session_state[name_key] = old_name
        return
    if new_name in book:
        st.session_state[name_key] = old_name
        st.session_state.flash_msg = ("warning", f"'{new_name}' naam ki recipe pehle se hai. Koi doosra naam chunein.")
        return
    st.session_state.recipe_book = {(new_name if k == old_name else k): v for k, v in book.items()}
    st.session_state.dd_recipe_selector = new_name
    st.session_state[name_key] = new_name



def on_yield(recipe_name, yield_key):
    entry = st.session_state.recipe_book.get(recipe_name)
    if entry is not None:
        entry["yield_pcs"] = clean_yield(st.session_state.get(yield_key) or 1, entry.get("unit"))


def on_unit(recipe_name, unit_key):
    entry = st.session_state.recipe_book.get(recipe_name)
    unit = clean_unit(st.session_state.get(unit_key))
    if entry is None or unit == clean_unit(entry.get("unit")):
        return
    # Start a KG yield from the batch weight; the old price was per the old unit, so it is cleared
    weight = float(usable_rows(entry["df"])["Quantity_KG"].sum())
    entry.update(unit=unit, yield_pcs=clean_yield(weight if unit == "kg" else 100, unit), sell_price=None)
    st.session_state.flash_msg = ("warning", f"'{recipe_name}' ab per {unit.upper()} hai. Yield "
                                  f"{fmt_yield(entry['yield_pcs'], unit)} maana gaya hai, ise sahi kar lein.")


def go_edit(recipe_name):
    st.session_state.dd_recipe_selector = recipe_name


def unique_name(base):
    book = st.session_state.recipe_book
    name, i = base, 2
    while name in book:
        name, i = f"{base} {i}", i + 1
    return name


def on_duplicate(recipe_name):
    src_e = st.session_state.recipe_book.get(recipe_name)
    if src_e is None:
        return
    new_name = unique_name(f"{recipe_name} (COPY)")
    st.session_state.recipe_book[new_name] = new_entry(src_e["df"], src_e["yield_pcs"], src_e.get("sell_price"), src_e.get("unit"))
    st.session_state.dd_recipe_selector = new_name
    st.session_state.flash_msg = ("success", f"📄 '{new_name}' ban gayi. Ab ise edit kar sakte hain.")


def on_delete(recipe_name):
    book = st.session_state.recipe_book
    book.pop(recipe_name, None)
    if not book:
        book["NEW RECIPE"] = new_entry(pd.DataFrame([{}]), 100)
    st.session_state.dd_recipe_selector = next(iter(book))
    st.session_state.flash_msg = ("success", f"🗑️ '{recipe_name}' delete ho gayi.")


def on_new_recipe():
    name = str(st.session_state.get("new_recipe_name", "")).strip().upper()
    if not name:
        st.session_state.flash_msg = ("warning", "Nayi recipe ka naam likhein.")
        return
    if name in st.session_state.recipe_book:
        st.session_state.flash_msg = ("warning", f"'{name}' naam ki recipe pehle se hai.")
        return
    st.session_state.recipe_book[name] = new_entry(pd.DataFrame([{}]), st.session_state.get("new_recipe_yield", 100),
                                                   unit=st.session_state.get("new_recipe_unit"))
    st.session_state.dd_recipe_selector = name
    st.session_state.new_recipe_name = ""
    st.session_state.flash_msg = ("success", f"➕ '{name}' ban gayi. 'Recipe Edit' tab mein ingredients bharein.")


def on_sell_price(recipe_name, key):
    entry = st.session_state.recipe_book.get(recipe_name)
    if entry is not None:
        v = to_float(st.session_state.get(key), 0.0)
        entry["sell_price"] = v if v > 0 else None


def on_reset_price(recipe_name):
    entry = st.session_state.recipe_book.get(recipe_name)
    if entry is not None:
        entry["sell_price"] = None


def on_restore():
    up = st.session_state.get("restore_uploader")
    if up is None:
        st.session_state.flash_msg = ("warning", "Pehle backup (.json) file chunein.")
        return
    try:
        book, price_df, alias = json_to_state(up.getvalue().decode("utf-8"))
    except Exception as e:
        st.session_state.flash_msg = ("warning", f"Backup file padhi nahi ja saki: {e}")
        return
    if not book:
        st.session_state.flash_msg = ("warning", "Backup file mein koi recipe nahi mili.")
        return
    rm_new = rm_from_text(up.getvalue().decode("utf-8"))
    if rm_new:
        st.session_state.rm = rm_new
        rm_changed()
    st.session_state.recipe_book = book
    st.session_state.custom_alias = alias
    st.session_state.price_list_df = price_df
    st.session_state.price_lookup_dict = build_price_lookup(price_df)
    st.session_state.ed_ver += 1
    st.session_state.pl_ver += 1
    st.session_state.dd_recipe_selector = next(iter(book))
    st.session_state.flash_msg = ("success", f"♻️ Backup restore ho gaya: {len(book)} recipe(s).")


def on_save_mapping(editor_key):
    base = st.session_state.get("map_base")
    if base is None:
        return
    df = apply_editor_changes(base, st.session_state.get(editor_key))
    alias = dict(st.session_state.get("custom_alias", {}))
    manual, n_map = {}, 0
    for _, r in df.iterrows():
        ing = re.sub(r"\s+", " ", str(r["Ingredient"]).strip().lower())
        item = r.get("Rate List Item")
        if isinstance(item, str) and item.strip():
            alias[ing] = item.strip().lower()
            n_map += 1
        rate = to_float(r.get("Manual Rate / KG (₹)"))
        if rate > 0:
            manual[ing] = rate
    st.session_state.custom_alias = alias
    lookup = st.session_state.price_lookup_dict
    for e in st.session_state.recipe_book.values():
        d = apply_price_list(e["df"], lookup)
        if manual:
            keys = d["Ingredient"].str.strip().str.lower().str.replace(r"\s+", " ", regex=True)
            mask = keys.isin(manual) & (d["Rate_Per_KG"] <= 0)
            d.loc[mask, "Rate_Per_KG"] = keys[mask].map(manual)
        e["df"] = d
    st.session_state.ed_ver += 1
    st.session_state.map_ver += 1
    st.session_state.flash_msg = ("success", f"🔗 {n_map} mapping aur {len(manual)} manual rate saari recipes mein lag gaye.")


def on_clear_mapping():
    st.session_state.custom_alias = {}
    st.session_state.map_ver += 1
    st.session_state.flash_msg = ("success", "Saari custom mapping hata di gayi.")


# ----------------- RECIPE SUMMARY HELPERS -----------------
def costed_rows(entry):
    df = usable_rows(entry["df"])
    df["Total_Cost"] = df["Quantity_KG"] * df["Rate_Per_KG"]
    return df


def recipe_summary(entry, mrp_mult, oh_pct):
    df = costed_rows(entry)
    unit = clean_unit(entry.get("unit"))
    ypcs = clean_yield(entry.get("yield_pcs", 100), unit)
    wt = float(df["Quantity_KG"].sum())
    rm = float(df["Total_Cost"].sum())
    cost_oh = rm * (1 + oh_pct / 100.0)
    tot = {k: 0.0 for k in ("kcal", "protein", "fat", "carbs")}
    unknown = []
    for _, r in df.iterrows():
        nut = get_nutrients(r["Ingredient"])
        if not any(k in str(r["Ingredient"]).lower() for k in NUTRIENTS_DB):
            unknown.append(r["Ingredient"])
        for k in tot:
            tot[k] += float(r["Quantity_KG"]) * 10.0 * nut[k]
    per100 = {k: (v / (wt * 10.0) if wt > 0 else 0.0) for k, v in tot.items()}
    cost_pc = cost_oh / ypcs
    mrp_pc = cost_pc * mrp_mult
    sell = entry.get("sell_price") or mrp_pc
    return {
        "yield": ypcs, "unit": unit, "u": "KG" if unit == "kg" else "Pc", "weight": wt, "rm_cost": rm, "cost_oh": cost_oh,
        "cost_pc": cost_pc, "mrp_pc": mrp_pc, "sell_pc": sell, "custom_price": bool(entry.get("sell_price")),
        "margin_pct": (sell - cost_pc) / sell * 100 if sell > 0 else 0.0,
        "kcal_100g": per100["kcal"], "per100": per100,
        "per_pc": {k: v / ypcs for k, v in tot.items()}, "g_pc": wt * 1000.0 / ypcs,
        "unknown_nutr": unknown,
        "n_ing": len(df), "missing": df[df["Rate_Per_KG"] <= 0]["Ingredient"].tolist(),
    }


KPI_COLORS = ["#0284C7,#0369A1", "#059669,#047857", "#D97706,#B45309", "#E11D48,#BE123C", "#7C3AED,#5B21B6"]


def render_kpis(s, mrp_mult, oh_pct):
    boxes = [
        ("Batch Yield", fmt_yield(s["yield"], s["unit"]), "Finished Output"),
        ("Batch Weight", f"{s['weight']:,.3f} KG", f"{s['n_ing']} Ingredients"),
        ("Total Cost + OH", f"₹{s['cost_oh']:,.2f}", f"Incl. {oh_pct}% OH"),
        (f"Auto MRP / {s['u']}", f"₹{s['mrp_pc']:,.2f}", f"Cost/{s['u']} ₹{s['cost_pc']:,.2f} × {mrp_mult}"),
        ("Killori / 100g", f"{s['kcal_100g']:,.1f} kcal", "Nutrition Density"),
    ]
    for col, (lbl, num, tag), grad in zip(st.columns(5), boxes, KPI_COLORS):
        col.markdown(
            f'<div class="kpi-box" style="background:linear-gradient(135deg,{grad});">'
            f'<div class="kpi-lbl">{lbl}</div><div class="kpi-num">{num}</div><div class="kpi-tag">{tag}</div></div>',
            unsafe_allow_html=True,
        )
    if s["missing"]:
        uniq = list(dict.fromkeys(s["missing"]))
        more = f" aur {len(uniq) - 12} aur" if len(uniq) > 12 else ""
        st.warning("⚠️ In ingredients ka rate 0 hai: " + ", ".join(uniq[:12]) + more
                   + ". 💰 'Rate List' tab mein inhe rate list ke item se jodein ya manual rate daalein.")


ING_VIEW_CONFIG = {
    "Ingredient": st.column_config.TextColumn("Ingredient"),
    "Item_Code": st.column_config.TextColumn("Code"),
    "Quantity_KG": st.column_config.NumberColumn("Weight (KG)", format="%.3f"),
    "Rate_Per_KG": st.column_config.NumberColumn("Rate / KG", format="₹%.2f"),
    "Total_Cost": st.column_config.NumberColumn("Cost", format="₹%.2f"),
}


def plan_to_excel(summary_df, rm_df, detail_df):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for sheet, df, fill in (("1_Production_Summary", summary_df, "6D28D9"),
                                ("2_Raw_Material_Kharid", rm_df, "059669"),
                                ("3_Recipe_Wise_Detail", detail_df, "D97706")):
            df.to_excel(xw, sheet_name=sheet, index=False)
            ws = xw.sheets[sheet]
            for cell in ws[1]:
                cell.font = Font(name="Calibri", bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor=fill)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.row_dimensions[1].height = 30
            for ci, col in enumerate(df.columns, 1):
                ws.column_dimensions[get_column_letter(ci)].width = max(12, min(40, len(str(col)) + 4))
                fmt = "₹#,##0.00" if any(t in str(col) for t in ("₹", "Cost", "Price", "Sales", "Profit", "Rate")) \
                    else ("0.000" if "KG" in str(col) else None)
                if fmt:
                    for row in range(2, len(df) + 2):
                        ws.cell(row, ci).number_format = fmt
            ws.freeze_panes = "A2"
    return out.getvalue()


# ================= RM CONTROL: opening, received, issue, recipe need, closing, damage, trial =================
RM_TYPES = ["Production", "Issue", "Received", "Damage", "Trial", "Wastage Store", "Wastage Floor"]
RM_ITEM_TYPES = ("Production", "Damage", "Trial")  # entered per finished item; the rest are per raw material
RM_LED = ["date", "type", "name", "qty", "section"]


def _rm_text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _rm_day(v):
    if isinstance(v, datetime.datetime):
        return v.date().isoformat()
    if isinstance(v, datetime.date):
        return v.isoformat()
    return ""


def import_rm_system(data):
    """Read the THF RM System workbook: materials, exploded recipes and every dated entry."""
    from python_calamine import CalamineWorkbook
    wb = CalamineWorkbook.from_filelike(io.BytesIO(data))
    need_sheets = ("RM_MASTER", "RECIPE_CATALOG", "RECIPE_BOM", "SEMI_MASTER", "SEMI_BOM", "PRODUCTION")
    lost = [s for s in need_sheets if s not in wb.sheet_names]
    if lost:
        raise ValueError("Ye THF RM System file nahi lagti. Ye sheets nahi mili: " + ", ".join(lost))

    def rows(sheet, start=5):
        if sheet not in wb.sheet_names:
            return []
        out = wb.get_sheet_by_name(sheet).to_python(skip_empty_area=False)
        return [r + [""] * (40 - len(r)) for r in out[start - 1:]]

    conv = {}
    for r in rows("SETTINGS"):
        if _rm_text(r[2]) and _rm_text(r[3]):
            conv[(_rm_text(r[2]).upper(), _rm_text(r[3]).upper())] = to_float(r[4], 1.0)

    def factor(unit, base):
        u, b = _rm_text(unit).upper(), _rm_text(base).upper()
        return 1.0 if not u or u == b else conv.get((u, b), 0.0)

    counted = {_rm_text(r[1]): to_float(r[9], None) for r in rows("RM_FLOW") if _rm_text(r[1])}
    mat = [[_rm_text(r[0]), _rm_text(r[1]), _rm_text(r[2]), to_float(r[3]), to_float(r[5]), counted.get(_rm_text(r[1]))]
           for r in rows("RM_MASTER") if _rm_text(r[1])]
    pos = {m[1]: i for i, m in enumerate(mat)}
    by_code = {m[0]: m[1] for m in mat if m[0]}

    semi = {_rm_text(r[1]): (_rm_text(r[2]), to_float(r[3]) or 1.0) for r in rows("SEMI_MASTER") if _rm_text(r[1])}
    semi_rm = {}
    for r in rows("SEMI_BOM"):
        s, m = _rm_text(r[0]), _rm_text(r[3])
        if s in semi and m in pos:
            q = to_float(r[4]) * factor(r[5], mat[pos[m]][2]) * (1 + to_float(r[6])) / semi[s][1]
            semi_rm.setdefault(s, []).append((m, q))

    items, recipe_yield = [], {}
    for r in rows("RECIPE_CATALOG"):
        if _rm_text(r[1]):
            items.append([_rm_text(r[1]), _rm_text(r[0]), _rm_text(r[2]), _rm_text(r[3]), to_float(r[6])])
            recipe_yield[_rm_text(r[1])] = to_float(r[7]) or 1.0
    need = {}
    for r in rows("RECIPE_BOM"):
        it, m = _rm_text(r[0]), _rm_text(r[2])
        if it not in recipe_yield or not m:
            continue
        base = mat[pos[m]][2] if m in pos else semi.get(m, ("", 1))[0]
        q = to_float(r[3]) * factor(r[4], base) * (1 + to_float(r[5])) / recipe_yield[it]
        d = need.setdefault(it, {})
        for name, part in ([(m, 1.0)] if m in pos else semi_rm.get(m, [])):
            d[pos[name]] = d.get(pos[name], 0.0) + q * part

    sec, code_item = {i[0]: i[2] for i in items}, {i[1]: i[0] for i in items}
    led = []
    grid = wb.get_sheet_by_name("PRODUCTION").to_python(skip_empty_area=False)
    days = [_rm_day(v) for v in grid[3][3:34]]
    for r in grid[4:]:
        nm = _rm_text(r[1])
        nm = nm if nm in sec else code_item.get(nm, "")
        if nm:
            led += [[d, "Production", nm, to_float(q), sec[nm]] for d, q in zip(days, r[3:34])
                    if d > "2000" and isinstance(q, (int, float))]
    for r in rows("REJECTED"):
        nm = _rm_text(r[1])
        nm = nm if nm in sec else code_item.get(nm, "")
        if nm and to_float(r[2]) > 0:
            led.append([_rm_day(r[0]), "Trial" if "trial" in _rm_text(r[3]).lower() else "Damage", nm, to_float(r[2]), sec[nm]])

    def rm_name(v):
        t = _rm_text(v)
        return t if t in pos else by_code.get(t, "")

    for r in rows("STORE_ISSUE"):
        nm = rm_name(r[3])
        if nm:
            led.append([_rm_day(r[0]), "Issue", nm, (to_float(r[5]) - to_float(r[7])) * factor(r[6], mat[pos[nm]][2]), _rm_text(r[2])])
    for r in rows("STORE_RECEIPT"):
        nm = rm_name(r[3])
        if nm:
            led.append([_rm_day(r[0]), "Received", nm, to_float(r[5]) * factor(r[6], mat[pos[nm]][2]), ""])
    for r in rows("WASTAGE"):
        nm = rm_name(r[3])
        if nm:
            kind = "Wastage Store" if _rm_text(r[2]).lower() == "store" else "Wastage Floor"
            led.append([_rm_day(r[0]), kind, nm, to_float(r[5]) * factor(r[6], mat[pos[nm]][2]), ""])
    month = max((d for d in days if d > "2000"), default=datetime.date.today().isoformat())[:7]
    return {"month": month, "mat": mat, "items": items, "led": led,
            "need": {k: [[i, round(q, 8)] for i, q in d.items()] for k, d in need.items()}}


def rm_changed():
    st.session_state.rm_ver = st.session_state.get("rm_ver", 0) + 1


def rm_json():
    if not st.session_state.get("rm"):
        return ""
    key = st.session_state.get("rm_ver", 0)
    if st.session_state.get("_rm_json", (None,))[0] != key:
        st.session_state._rm_json = (key, json.dumps(st.session_state.rm, ensure_ascii=False, separators=(",", ":")))
    return st.session_state._rm_json[1]


def rm_from_text(text):
    """RM data from a store/backup file; None when the file is older and has none."""
    try:
        raw = json.loads(text).get("rm_json")
        rm = json.loads(raw) if raw else None
        return rm if rm and all(k in rm for k in ("month", "mat", "items", "need", "led")) else None
    except (ValueError, AttributeError, TypeError):
        return None


def rm_compute(rm, d1, d2):
    """Stock flow and recipe-vs-actual for the period d1..d2 (ISO dates)."""
    mat = pd.DataFrame(rm["mat"], columns=["Code", "Material", "Unit", "Rate", "Opening", "Counted"])
    mat["Counted"] = pd.to_numeric(mat["Counted"], errors="coerce")
    led = pd.DataFrame(rm["led"], columns=RM_LED)
    led["qty"] = pd.to_numeric(led["qty"], errors="coerce").fillna(0.0)
    before = led[(led["date"] < d1) & (led["date"] >= rm["month"])]
    led_in = led[(led["date"] >= d1) & (led["date"] <= d2)]
    rate = mat["Rate"].to_numpy()
    unit_cost = {k: sum(q * rate[i] for i, q in v) for k, v in rm["need"].items()}

    def by_mat(frame, kind):
        return mat["Material"].map(frame[frame["type"] == kind].groupby("name")["qty"].sum()).fillna(0.0)

    # stock at the start of the period = month opening + earlier moves of the same month
    mat["Opening"] = mat["Opening"] + by_mat(before, "Received") - by_mat(before, "Issue") - by_mat(before, "Wastage Store")
    for col, kind in (("Received", "Received"), ("Issue", "Issue"), ("Store Wastage", "Wastage Store"), ("Floor Wastage", "Wastage Floor")):
        mat[col] = by_mat(led_in, kind)
    mat["Closing"] = mat["Opening"] + mat["Received"] - mat["Issue"] - mat["Store Wastage"]
    mat["Closing Farak"] = mat["Counted"] - mat["Closing"]
    made = led_in[led_in["type"].isin(RM_ITEM_TYPES)].copy()
    made["value"] = made["qty"] * made["name"].map(unit_cost).fillna(0.0)
    tot = [0.0] * len(mat)
    for name, q in made.groupby("name")["qty"].sum().items():
        for i, per in rm["need"].get(name, []):
            tot[i] += q * per
    mat["Recipe Need"] = tot
    mat["Farak"] = mat["Issue"] - mat["Recipe Need"]
    for col in ("Opening", "Received", "Issue", "Closing", "Recipe Need", "Farak"):
        mat[col + " ₹"] = mat[col] * mat["Rate"]
    mat["Status"] = [
        "" if n <= 0 and i <= 0 else "Issue entry baaki" if i <= 0 else "Recipe mein nahi" if n <= 0
        else "🔴 Zyada laga" if i > n * 1.02 else "🟠 Kam laga" if i < n * 0.98 else "🟢 Sahi"
        for n, i in zip(mat["Recipe Need"], mat["Issue"])]
    issue = led_in[led_in["type"] == "Issue"].copy()
    issue["value"] = issue["qty"] * issue["name"].map(dict(zip(mat["Material"], mat["Rate"]))).fillna(0.0)
    wmap = dict(zip(mat["Material"], mat["Rate"]))
    waste = led_in[led_in["type"].str.startswith("Wastage")]
    order = list(dict.fromkeys(i[2] for i in rm["items"] if i[2]))
    dept = pd.DataFrame({"Department": order})
    dept["Production Qty"] = dept["Department"].map(made[made["type"] == "Production"].groupby("section")["qty"].sum()).fillna(0.0)
    dept["Recipe Need ₹"] = dept["Department"].map(made.groupby("section")["value"].sum()).fillna(0.0)
    dept["Issue ₹"] = dept["Department"].map(issue.groupby("section")["value"].sum()).fillna(0.0)
    dept["Farak ₹"] = dept["Issue ₹"] - dept["Recipe Need ₹"]
    for kind in ("Damage", "Trial"):
        dept[kind + " ₹"] = dept["Department"].map(made[made["type"] == kind].groupby("section")["value"].sum()).fillna(0.0)
    day = pd.DataFrame({"Recipe Need ₹": made.groupby("date")["value"].sum(), "Issue ₹": issue.groupby("date")["value"].sum()}).fillna(0.0)
    return {"mat": mat, "dept": dept, "day": day.rename_axis("Tareekh").reset_index(), "made": made, "cost": unit_cost,
            "damage": float(made[made["type"] == "Damage"]["value"].sum()), "trial": float(made[made["type"] == "Trial"]["value"].sum()),
            "waste": float(sum(q * wmap.get(n, 0.0) for n, q in zip(waste["name"], waste["qty"]))),
            "outside": int((~led["date"].str.startswith(rm["month"])).sum()), "n_issue": int((led_in["type"] == "Issue").sum())}


def rm_inr(v):
    sign, a = ("-" if v < 0 else ""), abs(float(v))
    return sign + (f"₹{a / 1e7:.2f} Cr" if a >= 1e7 else f"₹{a / 1e5:.2f} L" if a >= 1e5 else f"₹{a:,.0f}")


def rm_cards(cards):
    for col, (lbl, num, tag, grad) in zip(st.columns(len(cards)), cards):
        col.markdown(
            f'<div class="kpi-box" style="background:linear-gradient(135deg,{grad});margin-bottom:10px;">'
            f'<div class="kpi-lbl">{lbl}</div><div class="kpi-num">{num}</div><div class="kpi-tag">{tag}</div></div>',
            unsafe_allow_html=True)


def rm_report_excel(res, item_rows):
    out = io.BytesIO()
    cols = ["Code", "Material", "Unit", "Rate", "Opening", "Received", "Issue", "Store Wastage", "Closing", "Counted", "Closing Farak",
            "Recipe Need", "Farak", "Recipe Need ₹", "Issue ₹", "Farak ₹", "Status"]
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for sheet, df, color in (("1_Department", res["dept"], "4338CA"), ("2_RM_Hisaab", res["mat"][cols], "0F766E"),
                                 ("3_Roz_Ka_RM", res["day"], "0369A1"), ("4_Item_Production", item_rows, "D97706")):
            df.to_excel(xw, sheet_name=sheet, index=False)
            ws = xw.sheets[sheet]
            for ci, col in enumerate(df.columns, 1):
                h = ws.cell(1, ci)
                h.font = Font(name="Calibri", bold=True, color="FFFFFF")
                h.fill = PatternFill("solid", fgColor=color)
                h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                ws.column_dimensions[get_column_letter(ci)].width = 34 if col in ("Material", "Item") else 15
                if pd.api.types.is_numeric_dtype(df[col]):
                    for r in range(2, len(df) + 2):
                        ws.cell(r, ci).number_format = '"₹"#,##0' if "₹" in col else "#,##0.00"
            ws.row_dimensions[1].height = 30
            ws.freeze_panes = "C2"
            ws.auto_filter.ref = ws.dimensions
    return out.getvalue()


def on_rm_stock_edit(key):
    rm = st.session_state.rm
    for pos_, cols in (st.session_state.get(key) or {}).get("edited_rows", {}).items():
        row = rm["mat"][int(pos_)]
        for col, i in (("Rate", 3), ("Opening", 4), ("Gini Hui Closing", 5)):
            if col in cols:
                row[i] = to_float(cols[col], None if i == 5 else 0.0)
    rm_changed()


def on_rm_grid_save(key, base_names, day_iso, kind, section):
    """Save the grid: the shown day/type/department is replaced, so saving twice never doubles it."""
    rm = st.session_state.rm
    edits = (st.session_state.get(key) or {}).get("edited_rows", {})
    old = {}
    keep = []
    for r in rm["led"]:
        if r[0] == day_iso and r[1] == kind and (r[4] == section or kind in ("Received", "Wastage Store", "Wastage Floor")):
            old[r[2]] = old.get(r[2], 0.0) + r[3]
        else:
            keep.append(r)
    for i, cols in edits.items():
        if "Quantity" in cols:
            old[base_names[int(i)]] = to_float(cols["Quantity"], None)
    rows = [[day_iso, kind, n, q, section] for n, q in old.items() if q is not None and (q > 0 or kind == "Production")]
    rm["led"] = keep + rows
    rm_changed()
    st.session_state.flash_msg = ("success", f"✅ {kind} {day_iso[8:]}-{day_iso[5:7]}: {sum(1 for r in rows if r[3])} entry save ho gayi.")


def render_rm_tab():
    rm = st.session_state.get("rm")
    with st.expander("📥 THF RM System Excel upload karein", expanded=not rm):
        st.caption("Isme recipe, RM rate, production, issue, received aur damage sab hota hai. Nayi file purane RM data ki jagah le legi.")
        up = st.file_uploader("THF_RM_System file (.xlsx)", type=["xlsx"], key="rm_uploader")
        if up is not None and st.button("⚡ RM File Load Karein", type="primary", key="btn_rm_load"):
            try:
                with st.spinner("File padhi ja rahi hai..."):
                    st.session_state.rm = import_rm_system(up.getvalue())
                rm_changed()
                n = st.session_state.rm
                st.session_state.flash_msg = ("success", f"✅ RM file load ho gayi: {len(n['mat'])} material, {len(n['need'])} recipe, {len(n['led']):,} entry.")
                st.rerun()
            except Exception as e:
                st.error(f"RM file load nahi hui: {e}")
    if not rm:
        st.info("RM dashboard dekhne ke liye upar RM System ki Excel file upload karein.")
        return

    y, m = int(rm["month"][:4]), int(rm["month"][5:7])
    first = datetime.date(y, m, 1)
    last = (first + datetime.timedelta(days=32)).replace(day=1) - datetime.timedelta(days=1)
    span = st.slider("📅 Kaunsi tareekh ka hisaab?", min_value=first, max_value=last, value=(first, last), format="DD MMM", key=f"rm_span_{rm['month']}")
    d1, d2 = span[0].isoformat(), span[1].isoformat()
    memo = (st.session_state.get("rm_ver", 0), d1, d2)
    if st.session_state.get("_rm_res", (None,))[0] != memo:
        st.session_state._rm_res = (memo, rm_compute(rm, d1, d2))
    res = st.session_state._rm_res[1]
    mat, dept = res["mat"], res["dept"]
    need, used = float(mat["Recipe Need ₹"].sum()), float(mat["Issue ₹"].sum())

    st.markdown("##### 🏬 Store stock")
    rm_cards([
        ("Opening (kitna tha)", rm_inr(mat["Opening ₹"].sum()), "Khali hai: Stock tab mein bharein" if not mat["Opening"].any() else f"{int((mat['Opening'] > 0).sum())} material", "#2563EB,#1E40AF"),
        ("Received (kitna aaya)", rm_inr(mat["Received ₹"].sum()), f"{int((mat['Received'] > 0).sum())} material", "#059669,#065F46"),
        ("Issue (kitna diya)", rm_inr(used), f"{res['n_issue']} entry", "#D97706,#92400E"),
        ("Closing (kitna bacha)", rm_inr(mat["Closing ₹"].sum()), "Opening + aaya − issue − wastage", "#0F766E,#134E4A"),
    ])
    st.markdown("##### ⚖️ Recipe vs asli")
    rm_cards([
        ("Recipe se lagna chahiye", rm_inr(need), "Production + damage + trial × recipe", "#7C3AED,#4C1D95"),
        ("Asli mein laga (issue)", rm_inr(used), f"Zaroorat ka {used / need * 100:.1f}%" if need else "-", "#DB2777,#831843"),
        ("Farak (laga − chahiye)", rm_inr(used - need), "Issue poora bharne ke baad hi sahi" if used < need * 0.5 else "Issue ke hisaab se", "#DC2626,#7F1D1D"),
    ])
    st.markdown("##### 💔 Nuksaan")
    rm_cards([
        ("Damage", rm_inr(res["damage"]), "Bana hua maal", "#EA580C,#9A3412"),
        ("Trial", rm_inr(res["trial"]), "Trial mein laga RM", "#0891B2,#155E75"),
        ("RM Wastage", rm_inr(res["waste"]), "Store + floor", "#BE123C,#881337"),
        ("Total nuksaan", rm_inr(res["damage"] + res["trial"] + res["waste"]), f"Need ka {(res['damage'] + res['trial'] + res['waste']) / need * 100:.2f}%" if need else "-", "#475569,#1E293B"),
    ])
    note = st.container()
    if res["outside"]:
        note.warning(f"⚠️ {res['outside']} entry ki tareekh {first.strftime('%b %Y')} ki nahi hai, isliye wo yahan nahi gini. Excel mein tareekh sahi karke file dobara upload karein.")

    t1, t2, t3, t6, t4, t5 = st.tabs(["📊 Dashboard", "📦 Material Hisaab", "🔍 Item Ka RM", "🎤 Bol Kar Entry", "✍️ Roz Ki Entry", "🏬 Opening / Closing"])
    rs = lambda: st.column_config.NumberColumn(format="₹%.0f")  # noqa: E731
    with t1:
        a, b = st.columns(2)
        top = mat.nlargest(12, "Recipe Need ₹")
        if HAS_PLOTLY:
            f1 = px.bar(dept, y="Department", x=["Recipe Need ₹", "Issue ₹"], barmode="group", orientation="h", height=430,
                        title="Department: chahiye vs issue", color_discrete_sequence=["#7C3AED", "#F59E0B"])
            f1.update_layout(yaxis_autorange="reversed", yaxis_title="", xaxis_title="", legend_title="", legend_orientation="h")
            a.plotly_chart(f1, width="stretch")
            f2 = px.bar(top, y="Material", x="Recipe Need ₹", orientation="h", height=430, title="Sabse zyada lagne wale 12 material",
                        color_discrete_sequence=["#0D9488"])
            f2.update_layout(yaxis_autorange="reversed", yaxis_title="", xaxis_title="")
            b.plotly_chart(f2, width="stretch")
            if len(res["day"]):
                f3 = px.bar(res["day"], x="Tareekh", y=["Recipe Need ₹", "Issue ₹"], barmode="group", height=340,
                            title="Roz kitna RM chahiye tha vs kitna issue hua", color_discrete_sequence=["#6366F1", "#F59E0B"])
                f3.update_layout(yaxis_title="", xaxis_title="", legend_title="", legend_orientation="h")
                st.plotly_chart(f3, width="stretch")
        else:
            a.bar_chart(dept.set_index("Department")[["Recipe Need ₹", "Issue ₹"]])
            b.bar_chart(top.set_index("Material")["Recipe Need ₹"])
            if len(res["day"]):
                st.bar_chart(res["day"].set_index("Tareekh"))
        st.dataframe(dept, hide_index=True, width="stretch", column_config={
            "Production Qty": st.column_config.NumberColumn(format="%.0f"), **{c: rs() for c in dept.columns if "₹" in c}})
    with t2:
        c1, c2 = st.columns([0.6, 0.4])
        q = c1.text_input("🔍 Material ya code", key="rm_find", placeholder="jaise: maida, RM0279")
        only = c2.selectbox("Kya dikhayein?", ["Jo use hua ya stock mein hai", "Sab material", "🔴 Zyada laga", "🟠 Kam laga", "Issue entry baaki"], key="rm_only")
        show = mat[(mat[["Opening", "Received", "Issue", "Recipe Need"]] != 0).any(axis=1)] if only.startswith("Jo") else \
            mat if only == "Sab material" else mat[mat["Status"] == only]
        if q.strip():
            show = show[(show["Material"] + " " + show["Code"]).str.contains(q.strip(), case=False, regex=False)]
        st.dataframe(
            show.sort_values("Recipe Need ₹", ascending=False)[["Material", "Code", "Unit", "Opening", "Received", "Issue", "Store Wastage", "Closing",
                                                               "Counted", "Closing Farak", "Recipe Need", "Farak", "Farak ₹", "Status"]],
            hide_index=True, width="stretch", height=460,
            column_config={**{c: st.column_config.NumberColumn(format="%.2f") for c in
                              ("Opening", "Received", "Issue", "Store Wastage", "Closing", "Closing Farak", "Recipe Need", "Farak")},
                           "Counted": st.column_config.NumberColumn("Gini Hui Closing", format="%.2f"), "Farak ₹": rs()})
    with t3:
        names = [i[0] for i in rm["items"]]
        info = {i[0]: i for i in rm["items"]}
        made_q = res["made"][res["made"]["type"] == "Production"].groupby("name")["qty"].sum()
        it = st.selectbox("Item chunein", names, index=names.index("MILK BREAD") if "MILK BREAD" in names else 0, key="rm_item")
        default = float(made_q.get(it, 0.0)) or 1.0
        qty = st.number_input(f"Kitna banana hai ({info[it][3] or 'unit'})", min_value=0.0, value=default, step=1.0, key=f"rm_q_{it}_{d1}_{d2}",
                              help="Shuru mein is period ka asli production dikhta hai. Badal bhi sakte hain.")
        lines = pd.DataFrame([{"Material": rm["mat"][i][1], "Code": rm["mat"][i][0], "Unit": rm["mat"][i][2], "RM Chahiye": per * qty,
                               "Rate": rm["mat"][i][3], "Cost ₹": per * qty * rm["mat"][i][3]} for i, per in rm["need"].get(it, [])],
                             columns=["Material", "Code", "Unit", "RM Chahiye", "Rate", "Cost ₹"]).sort_values("Cost ₹", ascending=False)
        k1, k2, k3 = st.columns(3)
        k1.metric("Is period mein bana", f"{made_q.get(it, 0.0):,.0f}")
        k2.metric("RM cost / unit", f"₹{res['cost'].get(it, 0.0):,.2f}")
        k3.metric("Total RM cost", rm_inr(lines["Cost ₹"].sum()))
        if lines.empty:
            st.warning("Is item ki recipe file mein nahi hai.")
        st.dataframe(lines, hide_index=True, width="stretch", column_config={
            "RM Chahiye": st.column_config.NumberColumn(format="%.3f"), "Rate": st.column_config.NumberColumn(format="₹%.2f"),
            "Cost ₹": st.column_config.NumberColumn(format="₹%.2f")})
    with t6:
        render_spoken_entry(rm, first, last)
    with t4:
        g1, g2, g3 = st.columns(3)
        kind = g1.selectbox("Kya bharna hai?", RM_TYPES, key="rm_kind")
        day = g2.date_input("Tareekh", value=min(max(datetime.date.today(), first), last), min_value=first, max_value=last, key=f"rm_day_{rm['month']}", format="DD/MM/YYYY")
        has_sec = kind in RM_ITEM_TYPES or kind == "Issue"
        section = g3.selectbox("Department", dept["Department"].tolist(), key="rm_sec", disabled=not has_sec)
        section = section if has_sec else ""
        if kind in RM_ITEM_TYPES:
            base = [(i[0], i[1], i[3]) for i in rm["items"] if i[2] == section]
        else:
            used_idx = {i for n in rm["items"] if n[2] == section for i, _ in rm["need"].get(n[0], [])} if kind == "Issue" else set()
            order = sorted(range(len(rm["mat"])), key=lambda i: (i not in used_idx, i))
            base = [(rm["mat"][i][1], rm["mat"][i][0], rm["mat"][i][2]) for i in order]
        d_iso, have = day.isoformat(), {}
        for r in rm["led"]:
            if r[0] == d_iso and r[1] == kind and (r[4] == section or not has_sec):
                have[r[2]] = have.get(r[2], 0.0) + r[3]
        grid_df = pd.DataFrame({"Naam": [b_[0] for b_ in base], "Code": [b_[1] for b_ in base], "Unit": [b_[2] for b_ in base],
                                "Quantity": pd.Series([have.get(b_[0]) for b_ in base], dtype=float)})
        gkey = f"rm_grid_{kind}_{d_iso}_{section}_{st.session_state.get('rm_ver', 0)}"
        st.data_editor(grid_df, hide_index=True, width="stretch", height=430, key=gkey, disabled=["Naam", "Code", "Unit"],
                       column_config={"Quantity": st.column_config.NumberColumn(min_value=0.0, format="%.3f")})
        st.button("💾 Entry Save Karein", type="primary", key="btn_rm_grid", on_click=on_rm_grid_save,
                  args=(gkey, [b_[0] for b_ in base], d_iso, kind, section))
        st.caption("Quantity bhar kar Save dabayein. Usi din ki entry dobara kholne par purana number dikhega, wahin sudhar sakte hain.")
    with t5:
        st.caption("Opening = mahine ki 1 tareekh ka stock. Gini Hui Closing = mahine ke end mein gin kar. Dono turant save hote hain.")
        skey = f"rm_stock_{st.session_state.get('rm_ver', 0)}"
        stock = pd.DataFrame(rm["mat"], columns=["Code", "Material", "Unit", "Rate", "Opening", "Gini Hui Closing"])
        stock["Gini Hui Closing"] = pd.to_numeric(stock["Gini Hui Closing"], errors="coerce")
        st.data_editor(stock, hide_index=True, width="stretch", height=480, key=skey, on_change=on_rm_stock_edit, args=(skey,),
                       disabled=["Code", "Material", "Unit"],
                       column_config={"Rate": st.column_config.NumberColumn(min_value=0.0, format="₹%.2f"),
                                      "Opening": st.column_config.NumberColumn(min_value=0.0, format="%.3f"),
                                      "Gini Hui Closing": st.column_config.NumberColumn(min_value=0.0, format="%.3f")})
    rows = res["made"][res["made"]["type"] == "Production"].groupby(["section", "name"], as_index=False)["qty"].sum()
    rows["RM Cost ₹"] = rows["qty"] * rows["name"].map(res["cost"]).fillna(0.0)
    rows = rows.rename(columns={"section": "Department", "name": "Item", "qty": "Production"})
    if st.button("📄 RM Report Excel banayein", key="btn_rm_report"):
        st.session_state._rm_xl = (memo, rm_report_excel(res, rows))
    if st.session_state.get("_rm_xl", (None,))[0] == memo:
        st.download_button("⬇️ RM Report Download (.xlsx)", data=st.session_state._rm_xl[1], file_name=f"THF_RM_Report_{d1}_{d2}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", key="dl_rm_report")


# ================= BOL KAR ENTRY (keyboard mic, no AI key) =================
SAY_UNITS = {"kilo": 1.0, "kilos": 1.0, "kg": 1.0, "kgs": 1.0, "kilogram": 1.0, "किलो": 1.0, "gram": 0.001, "grams": 0.001, "gm": 0.001, "gms": 0.001,
             "ग्राम": 0.001, "g": 0.001, "litre": 1.0, "liter": 1.0, "ltr": 1.0, "l": 1.0, "लीटर": 1.0, "ml": 0.001, "pcs": 1.0, "pc": 1.0, "piece": 1.0,
             "pieces": 1.0, "पीस": 1.0, "packet": 1.0, "packets": 1.0, "pac": 1.0, "पैकेट": 1.0, "dozen": 12.0, "darjan": 12.0}
SAY_WEIGHT = {"kilo", "kilos", "kg", "kgs", "kilogram", "किलो", "gram", "grams", "gm", "gms", "ग्राम", "g", "litre", "liter", "ltr", "l", "लीटर", "ml"}
SAY_HINDI = {"मैदा": "maida", "चीनी": "sugar", "शक्कर": "sugar", "मक्खन": "butter", "बटर": "butter", "दूध": "milk", "तेल": "oil", "रिफाइंड": "refined",
             "नमक": "salt", "पनीर": "paneer", "काजू": "cashew", "बादाम": "almond", "पिस्ता": "pista", "घी": "ghee", "आटा": "atta", "क्रीम": "cream",
             "फ्रेश": "fresh", "यीस्ट": "yeast", "चॉकलेट": "chocolate", "वनीला": "vanilla", "प्रीमिक्स": "premix", "मिल्क": "milk", "ब्रेड": "bread"}
SAY_FILL = {"hai", "h", "aur", "ka", "ki", "ke", "closing", "opening", "stock", "bacha", "issue", "production", "bana", "bane", "tha", "है", "और"}


def say_candidates(text, names):
    """Best matching names for spoken words: [(name, score)], best first."""
    words = _tokens(text)
    flat = _squash(text)
    out = []
    for n in names:
        have = _tokens(n)
        ratio = difflib.SequenceMatcher(None, flat, _squash(n)).ratio()
        common = len(words & have) / len(words | have) if words | have else 0.0
        out.append((n, 1.0 if flat and flat == _squash(n) else max(ratio * 0.95, 0.55 * common + 0.45 * ratio)))
    return sorted(out, key=lambda t: -t[1])[:3]


def parse_spoken(text, rows):
    """'Butter 12 kilo, Maida 50 kg' -> table rows. rows = [(name, unit)]."""
    unit_of = dict(rows)
    text = re.sub(r"(?<=\d),(?=\d{2,3}\b)", "", str(text).translate(str.maketrans("०१२३४५६७८९", "0123456789")))
    unit_pat = "|".join(sorted(map(re.escape, SAY_UNITS), key=len, reverse=True))
    pat = re.compile(rf"([^\d,;\n]*[^\W\d_][^\d,;\n]*?)[\s:=\-]*(\d+(?:\.\d+)?)\s*({unit_pat})?(?![^\W\d_])", re.I)
    found = []
    for m in pat.finditer(text):
        said = " ".join(w for w in re.split(r"[\s.:=\-]+", m[1].strip()) if w and w.lower() not in SAY_FILL)
        if not said:
            continue
        said = " ".join(SAY_HINDI.get(w, w) for w in said.split())
        cand = say_candidates(said, list(unit_of))
        if not cand:
            continue
        (name, score), second = cand[0], (cand[1][1] if len(cand) > 1 else 0.0)
        u = (m[3] or "").lower()
        weight_base = unit_of[name].upper() in ("KGS", "KG", "LTR")
        note = "✅ Sahi" if score >= 0.999 else "🟢 Milta hai" if score >= 0.72 and score - second > 0.06 else "🟡 Pakka karein" if score >= 0.5 else "🔴 Naam nahi mila"
        if u and (u in SAY_WEIGHT) != weight_base:
            note = f"🔴 Unit dekhein: sheet mein {unit_of[name]} hai"
        found.append({"Save": note[0] in "✅🟢", "Aapne kaha": m[0].strip(" ,"), "Naam": name, "Quantity": round(float(m[2]) * SAY_UNITS.get(u, 1.0), 4),
                      "Unit": unit_of[name], "Jaanch": note})
    return pd.DataFrame(found, columns=["Save", "Aapne kaha", "Naam", "Quantity", "Unit", "Jaanch"])


def save_spoken(df, day_iso, kind, section_of, section):
    """Returns (saved, repeated names). A name said twice is refused, so nothing is guessed."""
    rm = st.session_state.rm
    df = df[df["Save"].fillna(False).astype(bool) & df["Naam"].notna() & pd.to_numeric(df["Quantity"], errors="coerce").notna()]
    twice = df["Naam"][df["Naam"].duplicated()].unique().tolist()
    if twice:
        return 0, twice
    vals = {n: float(q) for n, q in zip(df["Naam"], df["Quantity"])}
    if kind in ("Opening", "Gini Hui Closing"):
        for row in rm["mat"]:
            if row[1] in vals:
                row[4 if kind == "Opening" else 5] = vals[row[1]]
    else:
        sec = {n: section_of.get(n, section) for n in vals}
        rm["led"] = [r for r in rm["led"] if not (r[0] == day_iso and r[1] == kind and r[2] in vals and r[4] == sec[r[2]])]
        rm["led"] += [[day_iso, kind, n, q, sec[n]] for n, q in vals.items()]
    rm_changed()
    return len(vals), []


def render_spoken_entry(rm, first, last):
    st.markdown("**🎤 Bol kar entry**: neeche box mein tap karein, phone ke keyboard ka mic dabayein aur bolein.")
    c1, c2, c3 = st.columns(3)
    kind = c1.selectbox("Kiski entry?", ["Gini Hui Closing", "Opening"] + RM_TYPES, key="say_kind")
    day = c2.date_input("Tareekh ", value=min(max(datetime.date.today(), first), last), min_value=first, max_value=last,
                        key=f"say_day_{rm['month']}", format="DD/MM/YYYY", disabled=kind in ("Gini Hui Closing", "Opening"))
    secs = list(dict.fromkeys(i[2] for i in rm["items"] if i[2]))
    section = c3.selectbox("Department ", secs, key="say_sec", disabled=kind != "Issue")
    text = st.text_area("Bolein ya likhein", key="say_text", height=100, placeholder="Butter salted 12 kilo, Maida 50 kilo, Sugar 25 kilo")
    is_item = kind in RM_ITEM_TYPES
    rows = [(i[0], i[3]) for i in rm["items"]] if is_item else [(x[1], x[2]) for x in rm["mat"]]
    if not text.strip():
        return
    df = parse_spoken(text, rows)
    if df.empty:
        st.warning("Koi naam aur number samajh nahi aaya. Aise bolein: Maida 50 kilo, Sugar 25 kilo")
        return
    digest = f"{abs(hash((text, kind, day.isoformat(), section)))}_{st.session_state.get('rm_ver', 0)}"
    edited = st.data_editor(df, hide_index=True, width="stretch", key=f"say_grid_{digest}", disabled=["Aapne kaha", "Unit", "Jaanch"], column_config={
        "Naam": st.column_config.SelectboxColumn(options=[r[0] for r in rows], width="large"),
        "Quantity": st.column_config.NumberColumn(min_value=0.0, format="%.3f")})
    st.caption("🟡 aur 🔴 wali line apne aap save nahi hoti. Naam ya quantity theek karke uske aage 'Save' par tick karein.")
    if st.button("💾 Ye Entry Save Karein", type="primary", key="btn_say_save"):
        n, twice = save_spoken(edited, day.isoformat(), kind, {i[0]: i[2] for i in rm["items"]} if is_item else {}, section if kind == "Issue" else "")
        if twice:
            st.error("Ye naam do baar aaya hai, ek line ka tick hatayein: " + ", ".join(twice))
        else:
            st.session_state.flash_msg = ("success", f"✅ {n} entry save ho gayi ({kind}).") if n else ("warning", "Kisi line par tick nahi tha, kuch save nahi hua.")
            st.rerun()


# ================= EXCEL TOOLS: code lagana, professional format, dashboard =================
@st.cache_data(show_spinner=False, max_entries=6)
def xl_sheets(data, name):
    """All sheets as raw rows. Works for .xlsx, .xls and .csv."""
    if name.lower().endswith(".csv"):
        return {"CSV": pd.read_csv(io.BytesIO(data), header=None, dtype=object).values.tolist()}
    try:
        from python_calamine import CalamineWorkbook
        wb = CalamineWorkbook.from_filelike(io.BytesIO(data))
        return {s: wb.get_sheet_by_name(s).to_python(skip_empty_area=False) for s in wb.sheet_names}
    except ImportError:
        return {k: v.values.tolist() for k, v in pd.read_excel(io.BytesIO(data), sheet_name=None, header=None, dtype=object).items()}


def xl_table(rows, header_row):
    """Rows below header_row as a DataFrame with unique, readable column names."""
    head, seen, cols = rows[header_row - 1], {}, []
    for i, h in enumerate(head):
        c = re.sub(r"\s+", " ", _rm_text(h)) or f"Column {get_column_letter(i + 1)}"
        seen[c] = seen.get(c, 0) + 1
        cols.append(c if seen[c] == 1 else f"{c} ({seen[c]})")
    df = pd.DataFrame([list(r) + [None] * (len(cols) - len(r)) for r in rows[header_row:]], columns=cols)
    df = df.map(lambda v: None if v is None or (isinstance(v, float) and math.isnan(v)) or (isinstance(v, str) and not v.strip()) else v)
    df = df.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
    for c in df.columns:
        vals = df[c].dropna()
        if len(vals) and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in vals):
            df[c] = pd.to_numeric(df[c])
        elif any(isinstance(v, str) for v in vals) and any(not isinstance(v, str) for v in vals):
            df[c] = df[c].map(lambda v: None if v is None else _rm_text(v))
    return df


def guess_header(rows):
    best, score = 1, -1
    for i, r in enumerate(rows[:15]):
        s = len({_rm_text(v).lower() for v in r if isinstance(v, str) and v.strip()})
        if s > score:
            best, score = i + 1, s
    return best


def pick_table(label, key):
    up = st.file_uploader(label, type=["xlsx", "xls", "csv"], key=f"{key}_file")
    if up is None:
        return None, ""
    try:
        sheets = xl_sheets(up.getvalue(), up.name)
    except Exception as e:
        st.error(f"File padhi nahi ja saki: {e}")
        return None, ""
    names = [n for n, r in sheets.items() if r]
    if not names:
        st.warning("File khali hai.")
        return None, ""
    a, b = st.columns([0.65, 0.35])
    sheet = a.selectbox("Sheet", names, key=f"{key}_sheet_{up.name}")
    rows = sheets[sheet]
    head = b.number_input("Heading kis row mein hai?", 1, len(rows), min(guess_header(rows), len(rows)), key=f"{key}_head_{up.name}_{sheet}")
    df = xl_table(rows, int(head))
    if df.empty:
        st.warning("Is sheet mein heading ke neeche data nahi mila.")
        return None, ""
    return df, f"{up.name.rsplit('.', 1)[0]} - {sheet}"


def _size_free(name):
    """'SUJI RUSK 250GM' and 'SUJI RUSK' give the same text, so a name with several sizes or codes can be flagged."""
    t = re.sub(r"\[[^\]]*\]|\([^)]*\)", " ", _rm_text(name).lower())
    t = re.sub(r"\b\d+(\.\d+)?\s*(gms?|g|kgs?|ml|ltr|pcs?|inch)\b|\be/?l\b|\bsfg?\b", " ", t)
    return _squash(t)


def match_codes(target, name_col, source, key_col, take):
    """Bring columns from source into target by name: exact first, then a near name that is marked for checking."""
    exact, clash = {}, set()
    for i, v in enumerate(source[key_col]):
        k = _squash(_rm_text(v))
        if not k:
            continue
        if k in exact and [source.at[exact[k], c] for c in take] != [source.at[i, c] for c in take]:
            clash.add(k)
        exact.setdefault(k, i)
    groups = {}
    for i in exact.values():
        groups.setdefault(_size_free(source.at[i, key_col]), set()).add(tuple(_rm_text(source.at[i, c]) for c in take))
    clash |= {k for k, i in exact.items() if len(groups[_size_free(source.at[i, key_col])]) > 1}
    index = [(i, _tokens(_rm_text(source.at[i, key_col])), k) for k, i in exact.items()]
    memo, picks = {}, []
    for v in target[name_col]:
        k = _squash(_rm_text(v))
        if k not in memo:
            if not k:
                memo[k] = (None, "")
            elif k in exact:
                memo[k] = (exact[k], "🟡 Isi naam ke aur code bhi hain" if k in clash else "✅ Sahi")
            else:
                w, best = _tokens(_rm_text(v)), []
                for i, t, sk in index:
                    if w & t:
                        r_ = difflib.SequenceMatcher(None, k, sk).ratio()
                        best.append((0.5 * r_ + 0.5 * len(w & t) / len(w | t), i))
                best.sort(reverse=True)
                memo[k] = (best[0][1], "🟡 Milta-julta, dekh lein") if best and best[0][0] >= 0.62 else (None, "🔴 Nahi mila")
        picks.append(memo[k])
    out = target.copy()
    for c in take:
        col = c if c not in out.columns else f"{c} (naya)"
        out[col] = [source.at[i, c] if i is not None else None for i, _ in picks]
    out["Kisse milaya"] = [_rm_text(source.at[i, key_col]) if i is not None else "" for i, _ in picks]
    out["Jaanch"] = [s for _, s in picks]
    return out


def pro_excel(sheets, title):
    """Professionally formatted workbook: title, header, filters, freeze, stripes and live totals."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    line = Side(style="thin", color="D1D5DB")
    box = Border(left=line, right=line, top=line, bottom=line)
    for (name, df), color in zip(sheets.items(), ["1E3A8A", "0F766E", "7C2D12", "4C1D95"] * 5):
        ws = wb.create_sheet(re.sub(r"[\[\]:*?/\\]", " ", str(name))[:31] or "Sheet")
        ws.sheet_view.showGridLines = False
        n = max(len(df.columns), 1)
        ws.cell(1, 1, title).font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
        for c in range(1, n + 1):
            ws.cell(1, c).fill = PatternFill("solid", fgColor=color)
        ws.row_dimensions[1].height = 30
        ws.cell(2, 1, f"{len(df):,} line  |  {datetime.date.today().strftime('%d-%m-%Y')}").font = Font(name="Calibri", size=10, italic=True, color="6B7280")
        last = 3 + len(df)
        for ci, col in enumerate(df.columns, 1):
            h = ws.cell(3, ci, str(col))
            h.font, h.fill, h.border = Font(name="Calibri", bold=True, color="FFFFFF"), PatternFill("solid", fgColor=color), box
            h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            num = pd.api.types.is_numeric_dtype(df[col]) and not pd.api.types.is_bool_dtype(df[col])
            whole = num and bool((df[col].dropna() % 1 == 0).all())
            wide = len(str(col))
            for ri, v in enumerate(df[col].tolist(), 4):
                v = None if v is None or (isinstance(v, float) and math.isnan(v)) or v is pd.NaT else v
                if isinstance(v, str) and v[:1] in "=+-@":
                    cell = ws.cell(ri, ci)
                    cell.value, cell.data_type = v, "s"  # text from a file is never run as a formula
                else:
                    cell = ws.cell(ri, ci, v if v is None or isinstance(v, (str, int, float, bool, datetime.date)) else str(v))
                cell.border, cell.font = box, Font(name="Calibri", size=11)
                if num:
                    cell.number_format = "#,##0" if whole else "#,##0.00"
                elif isinstance(v, datetime.date):
                    cell.number_format = "dd-mm-yyyy"
                if ri % 2:
                    cell.fill = PatternFill("solid", fgColor="F3F4F6")
                wide = max(wide, min(len(str(v)) if v is not None else 0, 45))
            ws.column_dimensions[get_column_letter(ci)].width = max(10, wide + 3)
            low = str(col).lower()
            total_ok = num and len(df) and not re.search(r"code|rate|price|mrp|cost\s*/|%|s\.?\s*no|year|per\b|costing", low)
            t = ws.cell(last + 1, ci, f"=SUM({get_column_letter(ci)}4:{get_column_letter(ci)}{last})" if total_ok else ("TOTAL" if ci == 1 else None))
            t.font, t.fill, t.border = Font(name="Calibri", bold=True), PatternFill("solid", fgColor="DBEAFE"), box
            if total_ok:
                t.number_format = "#,##0" if whole else "#,##0.00"
        ws.row_dimensions[3].height = 32
        ws.freeze_panes = "B4"
        ws.auto_filter.ref = f"A3:{get_column_letter(n)}{max(last, 4)}"
        ws.page_setup.orientation, ws.page_setup.fitToHeight = "landscape", 0
        ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
        ws.print_title_rows = "3:3"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


XL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def render_excel_tools():
    job = st.radio("Kya karna hai?", ["🔗 Ek sheet se dusri mein code lagana", "🎨 Professional Excel banana", "📊 Kisi bhi Excel ka dashboard"], horizontal=True, key="xt_job")
    if job.startswith("🔗"):
        st.caption("Naam milakar code, rate ya koi bhi column laata hai. Jo pakka match nahi hota wo alag dikhata hai, chupchaap nahi bharta.")
        a, b = st.columns(2)
        with a:
            st.markdown("**1️⃣ Jis sheet mein code lagana hai**")
            tgt, tname = pick_table("File jisme code nahi hai", "xt_a")
        with b:
            st.markdown("**2️⃣ Jahan code likha hai**")
            src, _ = pick_table("Master file (code wali)", "xt_b")
        if tgt is None or src is None:
            return
        ncol = lambda cols: next((i for i, c in enumerate(cols) if re.search(r"name|item|material|description|product", c, re.I) and "code" not in c.lower()), 0)  # noqa: E731
        c1, c2, c3 = st.columns(3)
        tc, sc = list(tgt.columns), list(src.columns)
        name_col = c1.selectbox("Pehli file: naam ka column", tc, index=ncol(tc), key="xt_name")
        key_col = c2.selectbox("Master file: naam ka column", sc, index=ncol(sc), key="xt_key")
        rest = [c for c in sc if c != key_col]
        take = c3.multiselect("Kaunse column laane hain?", rest, default=[c for c in rest if "code" in c.lower()][:1], key="xt_take")
        if not take:
            st.info("Kam se kam ek column chunein, jaise Code.")
            return
        with st.spinner("Naam milaye ja rahe hain..."):
            out = match_codes(tgt, name_col, src, key_col, take)
        cnt = out["Jaanch"].str[0].value_counts()
        m1, m2, m3 = st.columns(3)
        m1.metric("✅ Sahi mile", int(cnt.get("✅", 0)))
        m2.metric("🟡 Aap dekh lein", int(cnt.get("🟡", 0)))
        m3.metric("🔴 Nahi mile", int(cnt.get("🔴", 0)))
        view = st.radio("Dikhayein", ["Sab", "🟡 Dekhne wale", "🔴 Nahi mile"], horizontal=True, key="xt_view")
        st.dataframe(out if view == "Sab" else out[out["Jaanch"].str.startswith(view[0])], hide_index=True, width="stretch", height=420)
        check = out[out["Jaanch"].str[:1].isin(["🟡", "🔴"])]
        st.download_button("⬇️ Code lagi hui Excel download", data=pro_excel({"Code Ke Saath": out, "Dekhne Wale": check}, tname), mime=XL_MIME,
                           file_name="Code_Ke_Saath.xlsx", type="primary", key="xt_dl")
        return
    df, name = pick_table("Excel ya CSV file", "xt_c")
    if df is None:
        return
    if job.startswith("🎨"):
        title = st.text_input("Upar kya heading likhni hai?", value=name, key=f"xt_title_{name}")
        st.dataframe(df.head(200), hide_index=True, width="stretch", height=360)
        st.download_button("⬇️ Professional Excel download", data=pro_excel({"Report": df}, title), mime=XL_MIME, file_name="Professional_Report.xlsx", type="primary", key="xt_pro")
        st.caption("Heading, filter, border, total aur print setting lagi hui nayi file banti hai. Aapki asli file nahi badalti. Purane formula ki jagah unke number aate hain.")
        return
    nums = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])]
    cats = [c for c in df.columns if c not in nums and 1 < df[c].nunique() <= max(60, len(df) // 2)]
    if not nums or not cats:
        st.warning("Dashboard ke liye kam se kam ek naam wala aur ek number wala column chahiye. Heading ki row upar check karein.")
        return
    c1, c2, c3 = st.columns(3)
    cat = c1.selectbox("Kiske hisaab se?", cats, key=f"xt_cat_{name}")
    val = c2.selectbox("Kaunsa number?", nums, index=len(nums) - 1, key=f"xt_val_{name}")
    how = c3.selectbox("Kaise?", ["Total", "Average", "Ginti"], key="xt_how")
    g = df.dropna(subset=[cat]).groupby(cat)[val]
    res = (g.sum() if how == "Total" else g.mean() if how == "Average" else g.count()).sort_values(ascending=False).reset_index()
    rm_cards([(f"{how}: {val}"[:40], f"{(df[val].sum() if how == 'Total' else df[val].mean() if how == 'Average' else df[val].count()):,.2f}".rstrip("0").rstrip("."), f"{len(df):,} line", "#7C3AED,#4C1D95"),
              (f"Alag {cat}"[:40], f"{df[cat].nunique():,}", "Kitni tarah ke", "#2563EB,#1E40AF"),
              ("Sabse upar", str(res.iloc[0, 0])[:22], f"{res.iloc[0, 1]:,.2f}", "#059669,#065F46")])
    top = res.head(15)
    if HAS_PLOTLY:
        fig = px.bar(top, y=top[cat].astype(str), x=val, orientation="h", height=max(320, 34 * len(top) + 90), title=f"{cat}: {how} {val} (top {len(top)})", color_discrete_sequence=["#7C3AED"])
        fig.update_layout(yaxis_autorange="reversed", yaxis_title="", yaxis_type="category")
        st.plotly_chart(fig, width="stretch")
    else:
        st.bar_chart(top.set_index(cat))
    st.dataframe(res, hide_index=True, width="stretch")
    st.download_button("⬇️ Summary Excel download", data=pro_excel({"Summary": res, "Poora Data": df}, name), mime=XL_MIME, file_name="Dashboard_Summary.xlsx", type="primary", key="xt_sum")


# ----------------- HERO HEADER -----------------
st.markdown(
    """
    <div class="hero-banner">
        <h1>🎨 NOVA-AI — PRICE LIST UPLOAD, RECIPE PHOTO/EXCEL & SUPER COLORFUL EXCEL STUDIO</h1>
        <p>Step 1: Rate List Upload Karein • Step 2: Recipe Excel Ya Photo Upload Karein • Step 3: Dropdown Se Dekhein Aur Excel Save Karein</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ----------------- SIDEBAR + MAIN TOP UPLOAD CARDS -----------------
with st.sidebar:
    st.markdown("## 📂 QUICK UPLOAD CENTER")
    sb_price = st.file_uploader("💰 1. Upload Rate List (.xlsx)", type=["xlsx", "xls", "csv"], key="sb_price_uploader")
    sb_recipes = st.file_uploader("📄 2. Upload Recipe Excel(s)", type=["xlsx", "xls"],
                                  accept_multiple_files=True, key="sb_recipe_uploader")
    sb_photo = st.file_uploader("📸 3. Upload Recipe Photo", type=["jpg", "jpeg", "png", "webp"], key="sb_photo_uploader")

u1, u2, u3 = st.columns(3)

with u1:
    st.markdown(
        '<div class="upload-card-1"><b>💰 STEP 1: RATE LIST UPLOAD KAREIN</b><br>'
        '<span style="font-size:12px;color:#065F46;">Apni Bakery Price List (.xlsx / .csv) yahan upload karein</span></div>',
        unsafe_allow_html=True,
    )
    main_price = st.file_uploader("Choose Rate List File (.xlsx / .csv)", type=["xlsx", "xls", "csv"], key="main_price_uploader")
    active_price_file = main_price or sb_price
    if active_price_file is not None:
        sig = (active_price_file.name, active_price_file.size)
        # Read the file only when a NEW file arrives, so edits in the rate-list table are not wiped on every click
        if sig != st.session_state.price_file_sig:
            try:
                if active_price_file.name.lower().endswith(".csv"):
                    active_price_file.seek(0)
                    p_df = pd.read_csv(active_price_file)
                else:
                    p_df = parse_price_list_file(active_price_file)
                lookup = set_price_list(p_df)
                st.session_state.price_file_sig = sig
                st.session_state.pl_ver += 1
                st.session_state.flash_msg = ("success", f"✅ Rate List Loaded: {len(p_df)} rows ({len(lookup)} items mapped)! Saari recipes ke rate update ho gaye.")
            except Exception as e_pl:
                st.error(f"Rate List read error: {e_pl}")
        else:
            st.caption(f"✅ Loaded: {active_price_file.name} ({len(st.session_state.price_lookup_dict)} items mapped)")

with u2:
    st.markdown(
        '<div class="upload-card-2"><b>📄 STEP 2: RECIPE EXCEL UPLOAD KAREIN</b><br>'
        '<span style="font-size:12px;color:#1E40AF;">1 ya multiple Recipe Excel files upload karke auto-convert karein</span></div>',
        unsafe_allow_html=True,
    )
    main_rec_xls = st.file_uploader("Choose Recipe Excel File(s) (.xlsx)", type=["xlsx", "xls"],
                                    accept_multiple_files=True, key="main_recipe_uploader")
    active_rec_files = main_rec_xls if main_rec_xls else sb_recipes
    if active_rec_files and st.button("⚡ Excel Recipes Load Karein", width="stretch"):
        cnt, replaced, loaded_now, no_yield = 0, 0, set(), []
        for rf in active_rec_files:
            try:
                rf.seek(0)
                xl = pd.ExcelFile(rf)
                for s in xl.sheet_names:
                    if "price" in s.lower() or "rate" in s.lower():
                        continue
                    for title_p, df_p, y_p, unit_p in parse_recipe_excel(rf, s, st.session_state.price_lookup_dict):
                        if title_p in st.session_state.recipe_book and title_p not in loaded_now:
                            replaced += 1
                        st.session_state.recipe_book[title_p] = new_entry(df_p, y_p, unit=unit_p)
                        loaded_now.add(title_p)
                        if not y_p:
                            no_yield.append(title_p)
                        cnt += 1
            except Exception as e_rx:
                st.error(f"'{rf.name}' read nahi ho payi: {e_rx}")
        st.session_state.ed_ver += 1
        st.success(f"🎉 {len(loaded_now)} Recipe(s) Dropdown Mein Add Ho Gayi!"
                   + (f" ({replaced} purani recipes naye data se update hui.)" if replaced else ""))
        if no_yield:
            st.warning(f"⚠️ {len(no_yield)} recipe(s) mein yield nahi mila, isliye 100 pcs maana gaya. "
                       "Sahi cost ke liye 'Recipe Edit' tab mein yield aur PC/KG bharein: "
                       + ", ".join(no_yield[:15]) + (" …" if len(no_yield) > 15 else ""))

with u3:
    st.markdown(
        '<div class="upload-card-3"><b>📸 STEP 3: RECIPE PHOTO UPLOAD KAREIN</b><br>'
        '<span style="font-size:12px;color:#92400E;">Photo se ingredients aur rates nikal kar Excel banayein</span></div>',
        unsafe_allow_html=True,
    )
    main_photo = st.file_uploader("Choose Recipe Slip Photo (JPG/PNG)", type=["jpg", "jpeg", "png", "webp"], key="main_photo_uploader")
    active_photo = main_photo or sb_photo

    # The secret key stays on the server; it is never sent to the browser
    api_key = get_secret_api_key()
    if api_key:
        st.caption("🔐 Gemini API key app ke Secrets se li ja rahi hai.")
    else:
        api_key = st.text_input("Gemini API Key (Photo OCR ke liye)", type="password")

    if active_photo and st.button("✨ Photo Se Recipe Excel Banayein", width="stretch"):
        if not api_key:
            st.warning("Photo OCR ke liye Gemini API Key enter karein.")
        else:
            with st.spinner("Photo se recipe padhi ja rahi hai..."):
                try:
                    t_img, y_img, df_img = extract_recipe_from_image(
                        active_photo.getvalue(), active_photo.type or "image/jpeg",
                        api_key, st.session_state.price_lookup_dict,
                    )
                    if df_img.empty:
                        st.warning("Photo mein koi ingredient nahi mila. Saaf photo ke saath dobara try karein.")
                    else:
                        st.session_state.recipe_book[t_img] = new_entry(df_img, y_img)
                        st.session_state.dd_recipe_selector = t_img
                        st.session_state.ed_ver += 1
                        st.success(f"🎨 '{t_img}' ({len(df_img)} items) Dropdown mein jud gaya!")
                except json.JSONDecodeError:
                    st.error("AI ka jawab samajh nahi aaya. Ek baar aur try karein.")
                except Exception as ex:
                    st.error(f"Photo OCR Error: {ex}")

if "rm" not in st.session_state:
    st.session_state.rm = load_store_rm()
    rm_changed()

with st.container():  # always present, so a message never moves the tabs below and resets them
    if st.session_state.flash_msg:
        kind, msg = st.session_state.flash_msg
        (st.success if kind == "success" else st.warning)(msg)
        st.session_state.flash_msg = None

st.markdown("---")

# ----------------- GLOBAL SETTINGS + EXCEL DOWNLOAD -----------------
book = st.session_state.recipe_book
if not book:
    book["NEW RECIPE"] = new_entry(pd.DataFrame([{}]), 100)
recipe_options = list(book.keys())

g1, g2, g3 = st.columns([0.22, 0.22, 0.56])
mrp_mult_ui = g1.number_input("MRP Multiplier (x Cost)", 1.5, 8.0, 4.0, 0.5, key="mrp_mult")
oh_pct_ui = g2.number_input("Overhead / Wastage (%)", 0.0, 30.0, 5.0, 0.5, key="oh_pct")
with g3:
    st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
    try:
        st.download_button(
            label=f"💾 SAARI {len(book)} RECIPES KA SUPER COLORFUL DROPDOWN EXCEL (.xlsx)",
            data=generate_super_colorful_excel(book, st.session_state.price_list_df,
                                               mrp_mult=mrp_mult_ui, oh_pct=oh_pct_ui / 100.0),
            file_name=f"THF_Super_Colorful_Recipe_Master_{datetime.date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch", type="primary",
        )
    except Exception as e_xl:
        st.error(f"Excel banane mein error: {e_xl}")

tab_view, tab_rm, tab_tools, tab_edit, tab_plan, tab_rates = st.tabs(
    ["📖 Recipe Viewer", "📦 RM Dashboard", "🧰 Excel Tools", "✏️ Recipe Edit", "🏭 Production Planner", "💰 Rate List"])

MONEY = lambda: st.column_config.NumberColumn(format="₹%.2f")  # noqa: E731

# ----------------- TAB 1: RECIPE VIEWER -----------------
ALL_OPTION = "🌟 SAARI RECIPES EK SAATH DEKHEIN"
with tab_view:
    if st.session_state.get("view_selector") not in [ALL_OPTION] + recipe_options:
        st.session_state.view_selector = ALL_OPTION
    view_choice = st.selectbox(
        f"👇 DROPDOWN SE RECIPE CHUNEIN ({len(recipe_options)} recipes):",
        [ALL_OPTION] + recipe_options, key="view_selector",
    )

    if view_choice == ALL_OPTION:
        summaries = {n: recipe_summary(book[n], mrp_mult_ui, oh_pct_ui) for n in recipe_options}
        port = pd.DataFrame([{
            "Recipe": n, "Unit": s["u"].upper(), "Yield": s["yield"], "Ingredients": s["n_ing"],
            "Batch Wt (KG)": s["weight"], "Cost + OH": s["cost_oh"], "Cost / Unit": s["cost_pc"],
            "MRP / Unit": s["mrp_pc"], "Selling Price / Unit": s["sell_pc"], "Margin %": s["margin_pct"],
            "Kcal / 100g": s["kcal_100g"],
        } for n, s in summaries.items()])

        t1, t2, t3, t4 = st.columns(4)
        t1.metric("Kul Recipes", len(port))
        t2.metric("Sabse Zyada Margin", port.loc[port["Margin %"].idxmax(), "Recipe"] if len(port) else "-")
        t3.metric("Average Margin", f"{port['Margin %'].mean():.1f}%" if len(port) else "-")
        t4.metric("Kul Batch Cost", f"₹{port['Cost + OH'].sum():,.2f}")

        f1, f2 = st.columns([0.6, 0.4])
        search = f1.text_input("🔍 Recipe dhundhein", key="view_search", placeholder="jaise: baklava")
        sort_by = f2.selectbox("↕️ Sort karein", ["Naam (A-Z)", "Margin % (kam se zyada)", "Cost / Unit (zyada se kam)",
                                                 "Selling Price / Unit (zyada se kam)"], key="view_sort")
        shown = port[port["Recipe"].str.contains(search.strip(), case=False, regex=False)] if search.strip() else port
        sort_map = {"Naam (A-Z)": ("Recipe", True), "Margin % (kam se zyada)": ("Margin %", True),
                    "Cost / Unit (zyada se kam)": ("Cost / Unit", False),
                    "Selling Price / Unit (zyada se kam)": ("Selling Price / Unit", False)}
        s_col, s_asc = sort_map[sort_by]
        shown = shown.sort_values(s_col, ascending=s_asc)

        st.dataframe(
            shown, hide_index=True, width="stretch",
            column_config={
                "Batch Wt (KG)": st.column_config.NumberColumn(format="%.3f"),
                "Cost + OH": MONEY(), "Cost / Unit": MONEY(), "MRP / Unit": MONEY(), "Selling Price / Unit": MONEY(),
                "Margin %": st.column_config.ProgressColumn("Margin %", format="%.1f%%", min_value=0, max_value=100),
                "Kcal / 100g": st.column_config.NumberColumn(format="%.1f"),
            },
        )
        low = shown[shown["Margin %"] < 50]["Recipe"].tolist()
        if low:
            st.warning("📉 In recipes ka margin 50% se kam hai, price check karein: " + ", ".join(low))

        if len(shown) and HAS_PLOTLY:
            fig_all = px.bar(shown, x="Recipe", y=["Cost / Unit", "Selling Price / Unit"], barmode="group",
                             title="💰 Har Recipe: Cost / Unit vs Selling Price / Unit", height=380,
                             color_discrete_sequence=["#D97706", "#059669"])
            fig_all.update_layout(yaxis_title="₹ per PC ya KG", legend_title="")
            st.plotly_chart(fig_all, width="stretch")
        elif len(shown):
            st.bar_chart(shown.set_index("Recipe")[["Cost / Unit", "Selling Price / Unit"]])

        st.markdown("#### 📚 Har Recipe Ki Poori Detail")
        for n in shown["Recipe"]:
            s = summaries[n]
            with st.expander(f"🍰 {n}  |  {fmt_yield(s['yield'], s['unit'])}  |  Cost/{s['u']} ₹{s['cost_pc']:,.2f}  |  "
                             f"Price/{s['u']} ₹{s['sell_pc']:,.2f}  |  Margin {s['margin_pct']:.0f}%"):
                df_n = costed_rows(book[n])
                st.dataframe(df_n[["Category", "Ingredient", "Item_Code", "Quantity_KG", "Rate_Per_KG", "Total_Cost"]],
                             hide_index=True, width="stretch", column_config=ING_VIEW_CONFIG)
                st.button("✏️ Is recipe ko edit karein", key=f"goedit_{book[n]['uid']}",
                          on_click=go_edit, args=(n,), help="Phir upar '✏️ Recipe Edit' tab kholein")

    else:
        entry = book[view_choice]
        s = recipe_summary(entry, mrp_mult_ui, oh_pct_ui)
        st.markdown(f"### 🍰 {view_choice}")
        render_kpis(s, mrp_mult_ui, oh_pct_ui)
        st.markdown("")

        vdf = costed_rows(entry)
        left, right = st.columns([0.58, 0.42])
        with left:
            if vdf.empty:
                st.info("Is recipe mein abhi koi ingredient nahi hai. '✏️ Recipe Edit' tab mein bharein.")
            for cat, g in vdf.groupby("Category", sort=False):
                st.markdown(f"**🔸 {cat}** — ₹{g['Total_Cost'].sum():,.2f}  ({g['Quantity_KG'].sum():.3f} KG)")
                st.dataframe(g[["Ingredient", "Item_Code", "Quantity_KG", "Rate_Per_KG", "Total_Cost"]],
                             hide_index=True, width="stretch", column_config=ING_VIEW_CONFIG)
        with right:
            if not vdf.empty and vdf["Total_Cost"].sum() > 0:
                if HAS_PLOTLY:
                    fig_pie = px.pie(vdf, names="Ingredient", values="Total_Cost", hole=0.45,
                                     title="💰 Cost Mein Kiska Kitna Hissa", height=360,
                                     color_discrete_sequence=px.colors.qualitative.Bold)
                    fig_pie.update_traces(textposition="inside", textinfo="percent+label")
                    fig_pie.update_layout(showlegend=False)
                    st.plotly_chart(fig_pie, width="stretch")
                else:
                    st.bar_chart(vdf.set_index("Ingredient")["Total_Cost"])
            st.button("✏️ Is recipe ko edit karein", key="goedit_single",
                      on_click=go_edit, args=(view_choice,), help="Phir upar '✏️ Recipe Edit' tab kholein")

        # ---- Pricing & profit calculator ----
        st.markdown("#### 💹 Pricing & Profit Calculator")
        sp_key = f"sp_{entry['uid']}"
        if not entry.get("sell_price") or sp_key not in st.session_state:
            st.session_state[sp_key] = round(float(entry.get("sell_price") or s["mrp_pc"]), 2)
        p1, p2, p3 = st.columns([0.35, 0.35, 0.3])
        p1.number_input(f"Aapka Selling Price / {s['u']} (₹)", min_value=0.0, step=1.0, key=sp_key,
                        on_change=on_sell_price, args=(view_choice, sp_key),
                        help="Badal kar Enter dabayein. Ye price save ho jayega aur Planner mein bhi use hoga.")
        target_fc = p2.slider("Target Food Cost %", 10, 60, 30, 1, key="target_fc",
                              help="Bakery mein aam taur par 25–35% food cost rakha jaata hai.")
        with p3:
            st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
            st.button("↩️ Auto MRP par wapas", on_click=on_reset_price, args=(view_choice,),
                      disabled=not entry.get("sell_price"), width="stretch")

        sp = float(st.session_state[sp_key])
        cost_pc = s["cost_pc"]
        profit_pc = sp - cost_pc
        food_cost = cost_pc / sp * 100 if sp > 0 else 0.0
        suggested = cost_pc / (target_fc / 100.0)
        m1, m2, m3, m4 = st.columns(4)
        m1.metric(f"Profit / {s['u']}", f"₹{profit_pc:,.2f}")
        m2.metric("Profit Margin", f"{(profit_pc / sp * 100 if sp > 0 else 0):.1f}%")
        m3.metric("Food Cost %", f"{food_cost:.1f}%", delta=f"{food_cost - target_fc:+.1f}% target se", delta_color="inverse")
        m4.metric(f"{target_fc}% food cost par price", f"₹{suggested:,.2f}")
        if sp <= 0:
            st.info("Selling price daalein.")
        elif profit_pc < 0:
            st.error(f"🚨 Is price par har {s['u']} par ₹{-profit_pc:,.2f} ka nuksaan hai!")
        elif food_cost <= target_fc:
            st.success(f"✅ Food cost target ({target_fc}%) ke andar hai. Batch ({fmt_yield(s['yield'], s['unit'])}) par profit: ₹{profit_pc * s['yield']:,.2f}")
        else:
            st.warning(f"⚠️ Food cost target se zyada hai. {target_fc}% ke liye price kam se kam ₹{suggested:,.2f} rakhein.")

        # ---- Nutrition panel ----
        st.markdown("#### 🥗 Nutrition (andaza)")
        n1, n2, n3, n4, n5 = st.columns(5)
        n1.metric(f"Weight / {s['u']}", f"{s['g_pc']:.1f} g")
        n2.metric(f"Kcal / {s['u']}", f"{s['per_pc']['kcal']:.0f}", f"{s['per100']['kcal']:.0f} / 100g", delta_color="off")
        n3.metric(f"Protein / {s['u']}", f"{s['per_pc']['protein']:.1f} g", f"{s['per100']['protein']:.1f} g / 100g", delta_color="off")
        n4.metric(f"Fat / {s['u']}", f"{s['per_pc']['fat']:.1f} g", f"{s['per100']['fat']:.1f} g / 100g", delta_color="off")
        n5.metric(f"Carbs / {s['u']}", f"{s['per_pc']['carbs']:.1f} g", f"{s['per100']['carbs']:.1f} g / 100g", delta_color="off")
        note = "Ye values aam ingredient data se nikale gaye andaze hain, lab test nahi."
        if s["unknown_nutr"]:
            note += " In ingredients ka data nahi mila, isliye average maana gaya: " + ", ".join(s["unknown_nutr"])
        st.caption(note)

# ----------------- TAB: RM DASHBOARD -----------------
with tab_rm:
    render_rm_tab()

# ----------------- TAB: EXCEL TOOLS -----------------
with tab_tools:
    render_excel_tools()

# ----------------- TAB 2: RECIPE EDIT -----------------
with tab_edit:
    if st.session_state.get("dd_recipe_selector") not in recipe_options:
        st.session_state.dd_recipe_selector = recipe_options[0]
    selected_recipe = st.selectbox("👇 EDIT KARNE KE LIYE RECIPE CHUNEIN:", recipe_options, key="dd_recipe_selector")

    a1, a2, a3 = st.columns(3)
    with a1.popover("➕ Nayi recipe banayein", width="stretch"):
        st.session_state.setdefault("new_recipe_yield", 100.0)
        st.text_input("Recipe ka naam", key="new_recipe_name", placeholder="jaise: KAJU KATLI")
        st.selectbox("Unit", ["pc", "kg"], format_func=str.upper, key="new_recipe_unit")
        st.number_input("Batch Yield (PC ya KG)", min_value=0.01, step=1.0, key="new_recipe_yield")
        st.button("Banayein", type="primary", on_click=on_new_recipe, key="btn_new_recipe")
    a2.button("📄 Duplicate (copy) banayein", on_click=on_duplicate, args=(selected_recipe,),
              width="stretch", help="Variation banane ke liye, jaise kam sugar wala version")
    with a3.popover("🗑️ Recipe delete karein", width="stretch"):
        st.write(f"**{selected_recipe}** hamesha ke liye hat jayegi.")
        st.button("Haan, delete karo", type="primary", on_click=on_delete, args=(selected_recipe,), key="btn_confirm_delete")

    cur_entry = book[selected_recipe]
    uid = cur_entry.setdefault("uid", uuid.uuid4().hex[:8])
    unit = clean_unit(cur_entry.get("unit"))
    name_key, unit_key, yield_key = f"name_{uid}", f"unit_{uid}", f"yield_{uid}_{unit}"
    if st.session_state.get(name_key) != selected_recipe:
        st.session_state[name_key] = selected_recipe
    st.session_state[unit_key] = unit
    st.session_state[yield_key] = clean_yield(cur_entry.get("yield_pcs", 100), unit)

    ed_col1, ed_col3, ed_col2 = st.columns([0.6, 0.15, 0.25])
    ed_col1.text_input("Recipe Name (badal kar Enter dabayein)", key=name_key,
                       on_change=on_rename, args=(selected_recipe, name_key))
    ed_col3.selectbox("Unit", ["pc", "kg"], format_func=str.upper, key=unit_key,
                      on_change=on_unit, args=(selected_recipe, unit_key))
    ed_col2.number_input("Batch Yield (KG)" if unit == "kg" else "Batch Yield (Pieces)",
                         min_value=0.01 if unit == "kg" else 1, step=0.1 if unit == "kg" else 1, key=yield_key,
                         on_change=on_yield, args=(selected_recipe, yield_key))

    editor_key = f"editor_{uid}_{st.session_state.ed_ver}"
    st.data_editor(
        cur_entry["df"],
        num_rows="dynamic", hide_index=True, width="stretch",
        key=editor_key, on_change=on_recipe_edit, args=(selected_recipe, editor_key),
        column_config={
            "Category": st.column_config.TextColumn("Category"),
            "Ingredient": st.column_config.TextColumn("Ingredient"),
            "Item_Code": st.column_config.TextColumn("Rate List Code"),
            "Quantity_KG": st.column_config.NumberColumn("Weight (KG)", min_value=0.0, format="%.3f"),
            "Rate_Per_KG": st.column_config.NumberColumn("Rate / KG (₹)", min_value=0.0, format="₹%.2f"),
        },
    )
    st.caption("Table mein badlav turant save hote hain aur Viewer, Planner aur Excel sab mein dikhte hain. "
               "Nayi row ke liye table ke neeche ➕ dabayein.")
    render_kpis(recipe_summary(cur_entry, mrp_mult_ui, oh_pct_ui), mrp_mult_ui, oh_pct_ui)

# ----------------- TAB 3: PRODUCTION PLANNER -----------------
with tab_plan:
    st.markdown("#### 🏭 Production Planner — kitna maal banana hai?")
    st.caption("Recipes aur quantity (PC ya KG) chunein. App har recipe ki quantity scale karke poori raw material kharid list, "
               "cost aur expected profit bata dega.")
    st.session_state.plan_recipes = [r for r in st.session_state.get("plan_recipes", []) if r in recipe_options]
    plan_sel = st.multiselect("Aaj kaun si recipes banani hain?", recipe_options, key="plan_recipes",
                              placeholder="Recipes chunein...")

    if not plan_sel:
        st.info("👆 Upar se ek ya zyada recipes chunein.")
    else:
        qty = {}
        q_cols = st.columns(min(len(plan_sel), 4))
        for i, n in enumerate(plan_sel):
            e = book[n]
            kg = clean_unit(e.get("unit")) == "kg"
            k = f"plan_qty_{e['uid']}_{'kg' if kg else 'pc'}"
            st.session_state.setdefault(k, clean_yield(e["yield_pcs"], e.get("unit")))
            qty[n] = q_cols[i % len(q_cols)].number_input(
                f"{n} ({'KG' if kg else 'pcs'})", min_value=0.0 if kg else 0, step=0.5 if kg else 10, key=k)

        summary_rows, detail_parts = [], []
        for n in plan_sel:
            e = book[n]
            s = recipe_summary(e, mrp_mult_ui, oh_pct_ui)
            factor = qty[n] / s["yield"]
            d = costed_rows(e)
            d["Quantity_KG"] = d["Quantity_KG"] * factor
            d["Total_Cost"] = d["Total_Cost"] * factor
            d.insert(0, "Recipe", n)
            detail_parts.append(d)
            cost_total = s["cost_oh"] * factor
            sales = s["sell_pc"] * qty[n]
            summary_rows.append({
                "Recipe": n, "Unit": s["u"].upper(), "Qty": qty[n], "Batches": round(factor, 2),
                "Total Wt (KG)": s["weight"] * factor, "Cost + OH (₹)": cost_total,
                "Cost / Unit (₹)": s["cost_pc"], "Price / Unit (₹)": s["sell_pc"],
                "Sales Value (₹)": sales, "Profit (₹)": sales - cost_total,
            })
        plan_df = pd.DataFrame(summary_rows)
        detail = pd.concat(detail_parts, ignore_index=True) if detail_parts else pd.DataFrame()

        if detail.empty:
            rm_df = pd.DataFrame(columns=["Ingredient", "Item_Code", "Quantity_KG", "Rate_Per_KG", "Total_Cost", "Used In"])
        else:
            detail["_key"] = detail["Ingredient"].str.upper()
            rm_df = (detail.groupby("_key", as_index=False)
                     .agg(Item_Code=("Item_Code", "first"), Quantity_KG=("Quantity_KG", "sum"),
                          Total_Cost=("Total_Cost", "sum"),
                          **{"Used In": ("Recipe", lambda x: ", ".join(sorted(set(x))))})
                     .rename(columns={"_key": "Ingredient"}))
            rm_df["Rate_Per_KG"] = rm_df.apply(lambda r: r["Total_Cost"] / r["Quantity_KG"] if r["Quantity_KG"] > 0 else 0.0, axis=1)
            rm_df = rm_df[["Ingredient", "Item_Code", "Quantity_KG", "Rate_Per_KG", "Total_Cost", "Used In"]] \
                .sort_values("Total_Cost", ascending=False)
            detail = detail.drop(columns="_key")

        k1, k2, k3, k4 = st.columns(4)
        by_unit = plan_df.groupby("Unit")["Qty"].sum()
        k1.metric("Kul Maal", " + ".join(fmt_yield(v, u) for u, v in by_unit.items()))
        k2.metric("Raw Material Kharid", f"₹{rm_df['Total_Cost'].sum():,.2f}")
        k3.metric("Expected Sales", f"₹{plan_df['Sales Value (₹)'].sum():,.2f}")
        k4.metric("Expected Profit", f"₹{plan_df['Profit (₹)'].sum():,.2f}")

        st.markdown("**📋 Production Summary**")
        st.dataframe(plan_df, hide_index=True, width="stretch", column_config={
            "Total Wt (KG)": st.column_config.NumberColumn(format="%.3f"),
            **{c: MONEY() for c in ["Cost + OH (₹)", "Cost / Unit (₹)", "Price / Unit (₹)", "Sales Value (₹)", "Profit (₹)"]},
        })

        st.markdown("**🛒 Raw Material Kharid List (saari recipes mila kar)**")
        st.dataframe(rm_df, hide_index=True, width="stretch", column_config={
            "Quantity_KG": st.column_config.NumberColumn("Quantity (KG)", format="%.3f"),
            "Rate_Per_KG": st.column_config.NumberColumn("Rate / KG", format="₹%.2f"),
            "Total_Cost": st.column_config.NumberColumn("Cost", format="₹%.2f"),
        })
        missing_plan = rm_df[rm_df["Rate_Per_KG"] <= 0]["Ingredient"].tolist()
        if missing_plan:
            st.warning("⚠️ In items ka rate 0 hai, isliye kharid cost poori nahi hai: " + ", ".join(missing_plan))

        with st.expander("👩‍🍳 Kitchen Sheet — har recipe ki scaled quantity"):
            for n in plan_sel:
                part = detail[detail["Recipe"] == n] if not detail.empty else detail
                st.markdown(f"**{n}** — {fmt_yield(qty[n], book[n].get('unit'))}")
                if part.empty:
                    st.caption("Koi ingredient nahi.")
                else:
                    st.dataframe(part[["Category", "Ingredient", "Quantity_KG", "Total_Cost"]], hide_index=True,
                                 width="stretch", column_config=ING_VIEW_CONFIG)

        st.download_button(
            "📥 Production Plan + Kharid List Excel Download",
            data=plan_to_excel(
                plan_df,
                rm_df.rename(columns={"Quantity_KG": "Quantity KG", "Rate_Per_KG": "Rate / KG (₹)", "Total_Cost": "Cost (₹)"}),
                detail.rename(columns={"Quantity_KG": "Quantity KG", "Rate_Per_KG": "Rate / KG (₹)", "Total_Cost": "Cost (₹)"}),
            ),
            file_name=f"THF_Production_Plan_{datetime.date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch", type="primary",
        )

# ----------------- TAB 4: RATE LIST -----------------
with tab_rates:
    st.markdown("#### 🔗 Jin Ingredients Ka Rate Nahi Mila")
    unmatched = {}
    for n, e in book.items():
        for ing in usable_rows(e["df"]).query("Rate_Per_KG <= 0")["Ingredient"]:
            key = re.sub(r"\s+", " ", ing.strip().lower())
            unmatched.setdefault(key, {"name": ing.strip(), "recipes": set()})["recipes"].add(n)
    if not unmatched:
        st.success("✅ Saari recipes ke har ingredient ka rate mil gaya hai.")
    else:
        st.caption(f"{len(unmatched)} ingredient(s) ka rate 0 hai. Har ek ke aage rate list ka sahi item chunein "
                   "(ye yaad rakha jayega), ya agar rate list mein hai hi nahi to manual rate daalein. "
                   "Phir neeche wala button dabayein.")
        if not st.session_state.price_lookup_dict:
            st.info("Abhi rate list upload nahi hui hai, isliye sirf manual rate daal sakte hain.")
        map_base = pd.DataFrame([{
            "Ingredient": v["name"],
            "Recipes": f"{len(v['recipes'])}: " + ", ".join(sorted(v["recipes"])[:3]) + (" …" if len(v["recipes"]) > 3 else ""),
            "Rate List Item": None,
            "Manual Rate / KG (₹)": None,
        } for v in sorted(unmatched.values(), key=lambda v: -len(v["recipes"]))])
        map_base["Manual Rate / KG (₹)"] = map_base["Manual Rate / KG (₹)"].astype(float)
        map_base["Rate List Item"] = map_base["Rate List Item"].astype(object)
        st.session_state.map_base = map_base
        map_key = f"map_editor_{st.session_state.map_ver}"
        st.data_editor(
            map_base, hide_index=True, width="stretch", key=map_key,
            disabled=["Ingredient", "Recipes"],
            column_config={
                "Rate List Item": st.column_config.SelectboxColumn(
                    "Rate List Item (chunein)", options=sorted({k.upper() for k in st.session_state.price_lookup_dict}),
                    width="large"),
                "Manual Rate / KG (₹)": st.column_config.NumberColumn(min_value=0.0, format="₹%.2f"),
            },
        )
        st.button("✅ Mapping Save Karke Rates Lagayein", type="primary", on_click=on_save_mapping, args=(map_key,))

    if st.session_state.custom_alias:
        with st.expander(f"📝 Aapki saved mappings ({len(st.session_state.custom_alias)})"):
            st.dataframe(pd.DataFrame([{"Recipe Ingredient": k.upper(), "Rate List Item": v.upper()}
                                       for k, v in st.session_state.custom_alias.items()]),
                         hide_index=True, width="stretch")
            st.button("🗑️ Saari mapping hatayein", on_click=on_clear_mapping)

    st.markdown("---")
    st.markdown("#### 💰 Uploaded Rate List Sheet (Live Editable)")
    pl_key = f"rate_list_editor_{st.session_state.pl_ver}"
    st.data_editor(
        st.session_state.price_list_df,
        num_rows="dynamic", hide_index=True, width="stretch", height=420,
        key=pl_key, on_change=on_price_edit, args=(pl_key,),
    )
    st.caption("Rate list mein badlav karte hi saari recipes ke matching rates update ho jaate hain.")

# ----------------- SIDEBAR: BACKUP & RESTORE -----------------
with st.sidebar:
    st.markdown("---")
    st.markdown("## 💾 BACKUP & RESTORE")
    st.caption("Recipes apne aap save hoti hain, par app reboot hone par server ki file mit sakti hai. "
               "Isliye roz ek backup download kar lein.")
    st.download_button(
        "⬇️ Backup Download (.json)",
        data=state_to_json(book, st.session_state.price_list_df),
        file_name=f"nova_recipes_backup_{datetime.date.today().strftime('%Y%m%d')}.json",
        mime="application/json", width="stretch",
    )
    st.file_uploader("♻️ Backup file chunein", type=["json"], key="restore_uploader")
    st.button("♻️ Backup Restore Karein", on_click=on_restore, width="stretch",
              help="Abhi ki saari recipes backup wali recipes se badal jayengi.")

autosave(book, st.session_state.price_list_df)

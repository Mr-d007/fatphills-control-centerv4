from __future__ import annotations

import json
import re
from io import BytesIO, StringIO
from pathlib import Path
from typing import Iterable, Optional

import pandas as pd
import streamlit as st

APP_DIR = Path(__file__).parent

st.set_page_config(
    page_title="Fat Phill's Control Center",
    page_icon="🍔",
    layout="wide",
)

# -----------------------------
# Helpers
# -----------------------------

def clean_col(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(name).strip().lower())


def find_col(columns: Iterable[str], candidates: Iterable[str]) -> Optional[str]:
    clean_map = {clean_col(c): c for c in columns}
    for candidate in candidates:
        exact = clean_col(candidate)
        if exact in clean_map:
            return clean_map[exact]
    for col in columns:
        c = clean_col(col)
        for candidate in candidates:
            cand = clean_col(candidate)
            if cand and cand in c:
                return col
    return None


def parse_number(series: pd.Series, default: float = 0.0) -> pd.Series:
    if series is None:
        return pd.Series(dtype="float64")
    direct = pd.to_numeric(series, errors="coerce")
    if len(series) == 0:
        return pd.Series(dtype="float64")
    if direct.notna().mean() > 0.7:
        return direct.fillna(default)

    cleaned = (
        series.astype(str)
        .str.replace("€", "", regex=False)
        .str.replace("EUR", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.replace("\u00a0", "", regex=False)
        .str.replace("'", "", regex=False)
    )

    def fix_value(value: str) -> str:
        value = value.strip()
        if value in {"", "nan", "None"}:
            return str(default)
        # European style: 1.234,56
        if "," in value and "." in value:
            if value.rfind(",") > value.rfind("."):
                return value.replace(".", "").replace(",", ".")
            return value.replace(",", "")
        # European decimal: 12,50
        if "," in value:
            return value.replace(",", ".")
        return value

    return pd.to_numeric(cleaned.map(fix_value), errors="coerce").fillna(default)


def parse_datetime(series: pd.Series) -> pd.Series:
    if series is None:
        return pd.Series(dtype="datetime64[ns]")
    parsed = pd.to_datetime(series, errors="coerce", dayfirst=True)
    if len(series) and parsed.isna().mean() > 0.5:
        parsed = pd.to_datetime(series, errors="coerce", dayfirst=False)
    return parsed


def parse_date_and_time(date_series: pd.Series | None, time_series: pd.Series | None) -> pd.Series:
    if date_series is None and time_series is None:
        return pd.Series(dtype="datetime64[ns]")
    if date_series is not None and time_series is not None:
        combo = date_series.astype(str).str.strip() + " " + time_series.astype(str).str.strip()
        parsed = parse_datetime(combo)
        if parsed.notna().any():
            return parsed
    if date_series is not None:
        return parse_datetime(date_series)
    return parse_datetime(time_series)


def read_table(uploaded_file) -> Optional[pd.DataFrame]:
    if uploaded_file is None:
        return None
    name = uploaded_file.name.lower()
    raw = uploaded_file.getvalue()

    if name.endswith((".xlsx", ".xls")):
        try:
            df = pd.read_excel(BytesIO(raw))
            df.columns = [str(c).strip() for c in df.columns]
            return df
        except Exception as exc:
            st.error(f"Excel kon niet gelezen worden: {exc}")
            return None

    encodings = ["utf-8-sig", "utf-8", "latin1", "cp1252"]
    separators = [None, ";", ",", "\t", "|"]
    last_error = None
    best_df = None
    best_score = -1

    for enc in encodings:
        try:
            text = raw.decode(enc)
        except Exception as exc:
            last_error = exc
            continue
        for sep in separators:
            try:
                if sep is None:
                    df = pd.read_csv(StringIO(text), sep=None, engine="python")
                else:
                    df = pd.read_csv(StringIO(text), sep=sep)
                df.columns = [str(c).strip() for c in df.columns]
                score = len(df.columns) + min(len(df), 1000) / 1000
                if len(df.columns) > best_score:
                    best_score = len(df.columns)
                    best_df = df
                if len(df.columns) > 1 and len(df) > 0:
                    return df
            except Exception as exc:
                last_error = exc

    if best_df is not None:
        return best_df
    st.error(f"Bestand kon niet gelezen worden. Fout: {last_error}")
    return None


def euro(value) -> str:
    try:
        return f"€{float(value):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return "€0,00"


def safe_selectbox(label: str, columns: list[str], default_col: Optional[str], key: str):
    options = ["Niet gebruiken"] + columns
    index = 0
    if default_col in columns:
        index = options.index(default_col)
    selected = st.selectbox(label, options, index=index, key=key)
    return None if selected == "Niet gebruiken" else selected


def first_existing_columns(df: pd.DataFrame, n: int = 30) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()
    return df.head(n)


# -----------------------------
# Normalizers
# -----------------------------

STANDARD_POS_COLUMNS = [
    "source_system",
    "location",
    "datetime",
    "date",
    "hour",
    "order_id",
    "product",
    "category",
    "quantity",
    "amount",
    "vat",
    "payment_method",
    "items",
]

STANDARD_SHIFT_COLUMNS = [
    "source_system",
    "location",
    "date",
    "employee",
    "role",
    "start",
    "end",
    "hours",
    "hourly_wage",
    "labor_cost",
]

POS_CANDIDATES = {
    "datetime": ["Date", "Datum", "Datetime", "Created", "CreatedAt", "OrderTime", "Time", "Tijd", "TransactionDate", "BusinessDate", "SaleDate"],
    "date_only": ["Date", "Datum", "BusinessDate", "SaleDate", "TransactionDate", "Dag"],
    "time_only": ["Time", "Tijd", "Uur", "Hour", "StartTime"],
    "order_id": ["OrderNo", "Order", "OrderId", "Receipt", "Ticket", "Bon", "Bonnummer", "TransactionId", "Transactie", "Check", "Factuur", "SaleId"],
    "amount": ["Amount", "LineTotal", "Total", "Price", "NetAmount", "GrossAmount", "Omzet", "Bedrag", "Totaal", "Verkoop", "Incl", "Excl", "Sales"],
    "vat": ["VAT", "BTW", "Tax", "Belasting"],
    "product": ["Product", "Item", "ItemName", "Article", "Artikel", "PLUName", "Naam", "Description", "Omschrijving", "ProductName", "MenuItem"],
    "category": ["Category", "Categorie", "Group", "ProductGroup", "MenuGroup", "Afdeling", "Hoofdgroep", "Department", "Family"],
    "payment_method": ["PaymentMethod", "Payment", "Betaalmethode", "Tender", "PayMethod", "Methode", "PaymentType"],
    "items": ["Items", "Modifiers", "Options", "ComboItems", "Details", "Opties", "Remark", "Opmerking"],
    "quantity": ["Quantity", "Qty", "Aantal", "Count", "Aantal verkocht", "Pieces"],
    "location": ["Location", "Store", "Site", "Vestiging", "Filiaal", "Shop", "Restaurant"],
}


def auto_pos_mapping(df: pd.DataFrame) -> dict[str, Optional[str]]:
    cols = list(df.columns)
    return {key: find_col(cols, candidates) for key, candidates in POS_CANDIDATES.items()}


def normalize_pos(
    df: pd.DataFrame,
    source_system: str,
    default_location: str,
    mapping: Optional[dict[str, Optional[str]]] = None,
    amount_is_unit_price: bool = False,
) -> pd.DataFrame:
    mapping = mapping or auto_pos_mapping(df)

    out = pd.DataFrame(index=df.index)
    out["source_system"] = source_system
    out["location"] = df[mapping["location"]].astype(str) if mapping.get("location") else default_location

    if mapping.get("datetime"):
        dt = parse_datetime(df[mapping["datetime"]])
    else:
        date_series = df[mapping["date_only"]] if mapping.get("date_only") else None
        time_series = df[mapping["time_only"]] if mapping.get("time_only") else None
        dt = parse_date_and_time(date_series, time_series)

    out["datetime"] = dt
    out["date"] = out["datetime"].dt.date
    out["hour"] = out["datetime"].dt.hour
    out["order_id"] = df[mapping["order_id"]].astype(str) if mapping.get("order_id") else df.index.astype(str)
    out["product"] = df[mapping["product"]].astype(str) if mapping.get("product") else "Onbekend product"
    out["category"] = df[mapping["category"]].astype(str) if mapping.get("category") else "Onbekend"
    out["quantity"] = parse_number(df[mapping["quantity"]], 1) if mapping.get("quantity") else 1
    out["amount"] = parse_number(df[mapping["amount"]], 0) if mapping.get("amount") else 0
    if amount_is_unit_price:
        out["amount"] = out["amount"] * out["quantity"]
    out["vat"] = parse_number(df[mapping["vat"]], 0) if mapping.get("vat") else 0
    out["payment_method"] = df[mapping["payment_method"]].astype(str) if mapping.get("payment_method") else "Onbekend"
    out["items"] = df[mapping["items"]].fillna("").astype(str) if mapping.get("items") else ""
    return out[STANDARD_POS_COLUMNS]


def manual_mapping_ui(df: pd.DataFrame, source_label: str, key_prefix: str, default_location: str):
    columns = list(df.columns)
    defaults = auto_pos_mapping(df)

    st.write(f"Kolommen gevonden in {source_label}:")
    st.code(", ".join(columns[:80]))

    with st.expander(f"Handmatige kolomkoppeling voor {source_label}", expanded=True):
        st.write("Koppel minimaal datum/tijd, ordernummer, product, aantal en bedrag. De app vult alvast zo veel mogelijk automatisch in.")
        c1, c2, c3 = st.columns(3)
        with c1:
            datetime_col = safe_selectbox("Datum en tijd samen", columns, defaults.get("datetime"), f"{key_prefix}_datetime")
            date_only_col = safe_selectbox("Datum los", columns, defaults.get("date_only"), f"{key_prefix}_dateonly")
            time_only_col = safe_selectbox("Tijd los", columns, defaults.get("time_only"), f"{key_prefix}_timeonly")
            order_col = safe_selectbox("Ordernummer / bonnummer", columns, defaults.get("order_id"), f"{key_prefix}_order")
        with c2:
            product_col = safe_selectbox("Product / artikel", columns, defaults.get("product"), f"{key_prefix}_product")
            category_col = safe_selectbox("Categorie / groep", columns, defaults.get("category"), f"{key_prefix}_category")
            quantity_col = safe_selectbox("Aantal", columns, defaults.get("quantity"), f"{key_prefix}_quantity")
            amount_col = safe_selectbox("Bedrag / omzet", columns, defaults.get("amount"), f"{key_prefix}_amount")
        with c3:
            vat_col = safe_selectbox("BTW", columns, defaults.get("vat"), f"{key_prefix}_vat")
            payment_col = safe_selectbox("Betaalmethode", columns, defaults.get("payment_method"), f"{key_prefix}_payment")
            items_col = safe_selectbox("Opties / modifiers", columns, defaults.get("items"), f"{key_prefix}_items")
            location_col = safe_selectbox("Vestiging", columns, defaults.get("location"), f"{key_prefix}_location")
            amount_is_unit = st.checkbox("Bedrag is stuksprijs, vermenigvuldig met aantal", value=False, key=f"{key_prefix}_unitprice")

    mapping = {
        "datetime": datetime_col,
        "date_only": date_only_col,
        "time_only": time_only_col,
        "order_id": order_col,
        "product": product_col,
        "category": category_col,
        "quantity": quantity_col,
        "amount": amount_col,
        "vat": vat_col,
        "payment_method": payment_col,
        "items": items_col,
        "location": location_col,
    }
    return mapping, amount_is_unit


def normalize_shiftbase(df: pd.DataFrame, default_location: str = "Alle locaties") -> pd.DataFrame:
    cols = df.columns
    mapping = {
        "date": find_col(cols, ["Date", "Datum", "ShiftDate", "PlanningDate", "Dag"]),
        "employee": find_col(cols, ["Employee", "Medewerker", "Name", "Naam", "User", "Personeel"]),
        "role": find_col(cols, ["Role", "Functie", "Department", "Team", "Rol"]),
        "start": find_col(cols, ["Start", "StartTime", "Begintijd", "From", "Van"]),
        "end": find_col(cols, ["End", "EndTime", "Eindtijd", "To", "Tot"]),
        "hours": find_col(cols, ["Hours", "Uren", "Duration", "Gewerkte uren", "Duur"]),
        "hourly_wage": find_col(cols, ["HourlyWage", "Uurloon", "Wage", "CostPerHour", "Loon"]),
        "labor_cost": find_col(cols, ["LaborCost", "Loonkosten", "Cost", "Kosten"]),
        "location": find_col(cols, ["Location", "Vestiging", "Store", "Department", "Filiaal"]),
    }

    out = pd.DataFrame(index=df.index)
    out["source_system"] = "Shiftbase"
    out["location"] = df[mapping["location"]].astype(str) if mapping["location"] else default_location
    out["date"] = parse_datetime(df[mapping["date"]]).dt.date if mapping["date"] else pd.NaT
    out["employee"] = df[mapping["employee"]].astype(str) if mapping["employee"] else "Onbekend"
    out["role"] = df[mapping["role"]].astype(str) if mapping["role"] else "Onbekend"
    out["start"] = df[mapping["start"]].astype(str) if mapping["start"] else ""
    out["end"] = df[mapping["end"]].astype(str) if mapping["end"] else ""
    out["hours"] = parse_number(df[mapping["hours"]], 0) if mapping["hours"] else 0
    out["hourly_wage"] = parse_number(df[mapping["hourly_wage"]], 0) if mapping["hourly_wage"] else 0
    if mapping["labor_cost"]:
        out["labor_cost"] = parse_number(df[mapping["labor_cost"]], 0)
    else:
        out["labor_cost"] = out["hours"] * out["hourly_wage"]
    return out[STANDARD_SHIFT_COLUMNS]


# -----------------------------
# Agents
# -----------------------------

def combine_frames(frames: list[pd.DataFrame]) -> pd.DataFrame:
    frames = [f for f in frames if f is not None and not f.empty]
    if not frames:
        return pd.DataFrame(columns=STANDARD_POS_COLUMNS)
    return pd.concat(frames, ignore_index=True)


def order_level(pos_df: pd.DataFrame) -> pd.DataFrame:
    if pos_df.empty:
        return pd.DataFrame()
    return (
        pos_df.groupby(["source_system", "location", "order_id"], dropna=False)
        .agg(
            order_time=("datetime", "min"),
            date=("date", "min"),
            hour=("hour", "min"),
            total=("amount", "sum"),
            qty=("quantity", "sum"),
            products=("product", lambda x: list(x.dropna().astype(str))),
            categories=("category", lambda x: list(x.dropna().astype(str))),
            items=("items", lambda x: " | ".join(x.dropna().astype(str))),
        )
        .reset_index()
    )


def contains_any(text: str, words: list[str]) -> bool:
    text = str(text).lower()
    return any(word in text for word in words)


def find_upsell_opportunities(orders: pd.DataFrame) -> pd.DataFrame:
    rows = []
    if orders.empty:
        return pd.DataFrame(rows)

    for _, row in orders.iterrows():
        product_text = " | ".join(row.get("products", [])).lower()
        category_text = " | ".join(row.get("categories", [])).lower()
        full_text = f"{product_text} | {category_text} | {row.get('items', '')}".lower()

        has_burger = contains_any(full_text, ["burger", "cheeseburger", "chicken burger", "philly", "smash"])
        has_fries = contains_any(full_text, ["fries", "friet", "loaded fries", "patat"])
        has_drink = contains_any(full_text, ["cola", "fanta", "sprite", "water", "shake", "red bull", "drink", "beverage", "drank", "ice tea"])
        has_sauce = contains_any(full_text, ["sauce", "saus", "mayo", "truffle", "bbq", "garlic", "ranch", "ketchup"])
        has_combo = contains_any(full_text, ["combo", "menu", "make it", "meal", "deal"])

        advies = []
        if has_burger and not has_combo and not has_fries:
            advies.append("Bied een menu-upgrade met fries aan.")
        if has_burger and not has_drink:
            advies.append("Bied een drankje of shake aan.")
        if (has_burger or has_fries) and not has_sauce:
            advies.append("Bied één saus aan, bijvoorbeeld Fat Phill sauce of truffle mayo.")
        if has_fries and not has_burger and float(row.get("total", 0) or 0) < 10:
            advies.append("Vraag of ze er een burger of chicken side bij willen.")

        if advies:
            rows.append(
                {
                    "Locatie": row.get("location"),
                    "Kassa": row.get("source_system"),
                    "Order": row.get("order_id"),
                    "Bonwaarde": row.get("total"),
                    "Advies": " ".join(advies),
                }
            )
    return pd.DataFrame(rows)


def make_roster_pressure(pos_df: pd.DataFrame, shift_df: pd.DataFrame) -> pd.DataFrame:
    if pos_df.empty:
        return pd.DataFrame()
    hourly = (
        pos_df.groupby(["location", "date", "hour"], dropna=False)
        .agg(omzet=("amount", "sum"), orders=("order_id", "nunique"))
        .reset_index()
    )
    if shift_df.empty:
        threshold = hourly["orders"].quantile(0.85) if not hourly.empty else 0
        hourly["advies"] = hourly["orders"].apply(
            lambda x: "Piekuur, sterkste mensen plannen" if x >= threshold else "Normaal, prep en pauzes plannen"
        )
        return hourly

    daily_shift = (
        shift_df.groupby(["location", "date"], dropna=False)
        .agg(geplande_uren=("hours", "sum"), loonkosten=("labor_cost", "sum"), medewerkers=("employee", "nunique"))
        .reset_index()
    )
    daily_sales = (
        pos_df.groupby(["location", "date"], dropna=False)
        .agg(omzet=("amount", "sum"), orders=("order_id", "nunique"))
        .reset_index()
    )
    merged = daily_sales.merge(daily_shift, on=["location", "date"], how="left")
    merged["labor_pct"] = (merged["loonkosten"] / merged["omzet"] * 100).round(1)
    merged["omzet_per_uur"] = (merged["omzet"] / merged["geplande_uren"]).round(2)
    return merged


def build_day_report(pos_df: pd.DataFrame, shift_df: pd.DataFrame, orders: pd.DataFrame) -> str:
    total_revenue = pos_df["amount"].sum() if "amount" in pos_df else 0
    total_orders = pos_df["order_id"].nunique() if "order_id" in pos_df else 0
    avg_order = orders["total"].mean() if not orders.empty and "total" in orders else 0

    if not pos_df.empty:
        best_product = pos_df.groupby("product")["quantity"].sum().sort_values(ascending=False).index[0]
        hourly_orders = pos_df.dropna(subset=["hour"]).groupby("hour")["order_id"].nunique().sort_values(ascending=False)
        best_hour = hourly_orders.index[0] if not hourly_orders.empty else "Onbekend"
    else:
        best_product = "Onbekend"
        best_hour = "Onbekend"

    by_location = pos_df.groupby("location")["amount"].sum().sort_values(ascending=False) if not pos_df.empty else pd.Series(dtype="float64")
    loc_lines = "\n".join([f"- {loc}: {euro(val)}" for loc, val in by_location.items()]) or "- Nog geen locatie-data"

    labor_line = ""
    if not shift_df.empty:
        labor_cost = shift_df["labor_cost"].sum()
        labor_pct = labor_cost / total_revenue * 100 if total_revenue else 0
        labor_line = f"\nLoonkosten uit Shiftbase: {euro(labor_cost)} ({labor_pct:.1f}% van omzet)"

    hour_text = f"{int(best_hour):02d}:00" if isinstance(best_hour, (int, float)) and pd.notna(best_hour) else str(best_hour)

    return f"""Dagrapport Fat Phill's Control Center

Omzet totaal: {euro(total_revenue)}
Orders: {total_orders}
Gemiddelde bon: {euro(avg_order)}
Best verkocht product: {best_product}
Drukste uur: {hour_text}

Omzet per locatie:
{loc_lines}{labor_line}

Acties:
1. Push menu-upgrade bij losse burgers.
2. Laat personeel standaard één saus of drankje aanbieden.
3. Zet je sterkste mensen op de piekuren.
4. Vergelijk Amstel en Gorinchem op gemiddelde bon, niet alleen op omzet.
5. Upload Shiftbase uren voor loonkostenpercentage en roosteradvies.
"""


# -----------------------------
# UI
# -----------------------------

st.title("Fat Phill's Control Center")
st.caption("Browser-app voor OneSix, Arcelec en Shiftbase. Versie 4 heeft flexibele Arcelec-kolomkoppeling.")

with st.sidebar:
    st.header("Databronnen")
    st.write("Upload je exports. OneSix is voor Amstel, Arcelec voor Gorinchem, Shiftbase voor rooster en uren.")
    onesix_file = st.file_uploader("OneSix CSV of Excel, Amstel", type=["csv", "xlsx", "xls"], key="onesix")
    arcelec_file = st.file_uploader("Arcelec CSV of Excel, Gorinchem", type=["csv", "xlsx", "xls"], key="arcelec")
    shiftbase_file = st.file_uploader("Shiftbase CSV of Excel", type=["csv", "xlsx", "xls"], key="shiftbase")
    st.divider()
    st.caption("Geen echte kassadata of API tokens in GitHub zetten. Upload data alleen in de draaiende app.")

raw_onesix = read_table(onesix_file)
raw_arcelec = read_table(arcelec_file)
raw_shiftbase = read_table(shiftbase_file)

frames = []

if raw_onesix is not None:
    with st.expander("OneSix preview en kolommen", expanded=False):
        st.write(f"Rijen: {len(raw_onesix)}, kolommen: {len(raw_onesix.columns)}")
        st.dataframe(first_existing_columns(raw_onesix), use_container_width=True)
    frames.append(normalize_pos(raw_onesix, "OneSix", "Amstel"))

if raw_arcelec is not None:
    st.warning("Arcelec is geladen. Controleer hieronder of de kolommen goed gekoppeld zijn, want Arcelec exports verschillen per installatie.")
    with st.expander("Arcelec ruwe preview", expanded=True):
        st.write(f"Rijen: {len(raw_arcelec)}, kolommen: {len(raw_arcelec.columns)}")
        st.dataframe(first_existing_columns(raw_arcelec), use_container_width=True)
    arcelec_mapping, arcelec_unit_price = manual_mapping_ui(raw_arcelec, "Arcelec", "arcelec", "Gorinchem")
    frames.append(normalize_pos(raw_arcelec, "Arcelec", "Gorinchem", arcelec_mapping, arcelec_unit_price))

pos_df = combine_frames(frames)
shift_df = normalize_shiftbase(raw_shiftbase) if raw_shiftbase is not None else pd.DataFrame(columns=STANDARD_SHIFT_COLUMNS)

if raw_shiftbase is not None:
    with st.expander("Shiftbase preview", expanded=False):
        st.write(f"Rijen: {len(raw_shiftbase)}, kolommen: {len(raw_shiftbase.columns)}")
        st.dataframe(first_existing_columns(raw_shiftbase), use_container_width=True)

if pos_df.empty:
    st.info("Upload minimaal één kassa-export om te starten. OneSix werkt automatisch. Arcelec werkt via de kolomkoppeling.")
    with st.expander("Welke bestanden horen in GitHub?"):
        st.write("Upload app.py, requirements.txt, README.md, agents.json, de map .streamlit en eventueel de map samples.")
        st.write("Upload niet je echte kassadata, API tokens of het zip-bestand zelf.")
    st.stop()

# Clean impossible rows lightly
pos_df["amount"] = pd.to_numeric(pos_df["amount"], errors="coerce").fillna(0)
pos_df["quantity"] = pd.to_numeric(pos_df["quantity"], errors="coerce").fillna(1)
orders = order_level(pos_df)

# Data quality box
with st.expander("Datakwaliteit controleren", expanded=False):
    quality = pd.DataFrame([
        {"Controle": "Aantal kassaregels", "Waarde": len(pos_df)},
        {"Controle": "Aantal orders", "Waarde": pos_df["order_id"].nunique()},
        {"Controle": "Regels zonder datum/tijd", "Waarde": int(pos_df["datetime"].isna().sum())},
        {"Controle": "Regels zonder product", "Waarde": int((pos_df["product"].astype(str).str.lower().isin(["", "nan", "onbekend product"])).sum())},
        {"Controle": "Regels met bedrag 0", "Waarde": int((pos_df["amount"] == 0).sum())},
    ])
    st.dataframe(quality, use_container_width=True)
    st.write("Als Arcelec vreemde omzet toont, check vooral of 'Bedrag' en 'Aantal' goed gekoppeld zijn.")

col1, col2, col3, col4, col5 = st.columns(5)
col1.metric("Omzet", euro(pos_df["amount"].sum()))
col2.metric("Orders", f"{pos_df['order_id'].nunique():,}".replace(",", "."))
col3.metric("Gem. bon", euro(orders["total"].mean() if not orders.empty else 0))
col4.metric("Locaties", pos_df["location"].nunique())
col5.metric("Shiftbase uren", f"{shift_df['hours'].sum():.1f}" if not shift_df.empty else "Nog geen data")

tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "Dashboard",
    "Locatie Agent",
    "Upsell Agent",
    "Rooster Agent",
    "Dagrapport Agent",
    "Koppelingen",
])

with tab1:
    st.subheader("Omzet per dag")
    daily = pos_df.groupby("date", dropna=False).agg(omzet=("amount", "sum"), orders=("order_id", "nunique")).reset_index()
    if not daily.empty and daily["date"].notna().any():
        st.line_chart(daily.dropna(subset=["date"]).set_index("date")[["omzet"]])
    else:
        st.info("Geen datum gevonden. Koppel de datumkolom bij Arcelec.")

    st.subheader("Top producten")
    top_products = (
        pos_df.groupby(["product", "category"], dropna=False)
        .agg(omzet=("amount", "sum"), aantal=("quantity", "sum"), orders=("order_id", "nunique"))
        .sort_values("aantal", ascending=False)
        .head(30)
    )
    st.dataframe(top_products, use_container_width=True)

    st.subheader("Genormaliseerde data preview")
    st.dataframe(pos_df.head(300), use_container_width=True)

with tab2:
    st.subheader("Amstel vs Gorinchem")
    by_location = pos_df.groupby(["location", "source_system"], dropna=False).agg(
        omzet=("amount", "sum"),
        orders=("order_id", "nunique"),
        producten=("product", "nunique"),
    ).reset_index()
    avg_by_location = orders.groupby(["location", "source_system"], dropna=False).agg(gem_bon=("total", "mean")).reset_index() if not orders.empty else pd.DataFrame()
    if not avg_by_location.empty:
        by_location = by_location.merge(avg_by_location, on=["location", "source_system"], how="left")
    st.dataframe(by_location, use_container_width=True)

    st.subheader("Omzet per uur")
    hourly = pos_df.groupby(["location", "hour"], dropna=False).agg(omzet=("amount", "sum"), orders=("order_id", "nunique")).reset_index()
    st.dataframe(hourly.sort_values(["location", "hour"]), use_container_width=True)

with tab3:
    upsell = find_upsell_opportunities(orders)
    st.subheader("Orders met extra verkoopkans")
    st.metric("Aantal kansen", len(upsell))
    st.dataframe(upsell.head(500), use_container_width=True)

    st.subheader("Training voor personeel")
    st.write("1. Bij losse burger: vraag of de klant er een menu van wil maken.")
    st.write("2. Bij burger of fries: bied één saus aan, niet vijf dingen tegelijk.")
    st.write("3. Bij grote bestellingen: check of drankjes compleet zijn.")
    st.write("4. Hou het natuurlijk en kort: 'Wil je daar friet of een drankje bij?' is genoeg.")

with tab4:
    st.subheader("Shiftbase rooster en uren")
    if shift_df.empty:
        st.warning("Nog geen Shiftbase export geüpload.")
    else:
        st.dataframe(shift_df.head(200), use_container_width=True)

    st.subheader("Personeelsdruk")
    pressure = make_roster_pressure(pos_df, shift_df)
    st.dataframe(pressure, use_container_width=True)

with tab5:
    st.subheader("Dagrapport")
    report = build_day_report(pos_df, shift_df, orders)
    st.text_area("Rapport om te kopiëren", value=report, height=380)

with tab6:
    st.subheader("Koppelingen")
    status = pd.DataFrame([
        {"Systeem": "OneSix", "Locatie": "Amstel", "Nu": "CSV of Excel upload", "Later": "Automatische export of API"},
        {"Systeem": "Arcelec", "Locatie": "Gorinchem", "Nu": "CSV of Excel upload met kolomkoppeling", "Later": "API, database export of leverancier koppeling"},
        {"Systeem": "Shiftbase", "Locatie": "Alle", "Nu": "CSV of Excel upload", "Later": "Public API token"},
    ])
    st.dataframe(status, use_container_width=True)

    st.write("Voor live koppelingen hebben we later API toegang nodig. Tot die tijd werkt deze app veilig met uploads.")

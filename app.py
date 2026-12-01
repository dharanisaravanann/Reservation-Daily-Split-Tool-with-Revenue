import re
from io import BytesIO

import pandas as pd
import streamlit as st

# ---------------- CONFIG ----------------

REQUIRED_COLUMNS = ["Reservation Number", "Arrival", "Departure", "Booking Date"]

TEMPLATE_COLUMNS = [
    "Reservation Number",
    "Apartment",
    "Guest Name",
    "Channel",
    "Arrival",
    "Departure",
    "Booking Date",
    "Base Revenue",
    "Total Revenue",
    "Room Revenue",
    "SC on Room Revenue",
    "VAT on Room Rev",
    "VAT on SC",
    "Cleaning Fees Without VAT",
    "VAT on Cleaning Fees",
    "Tourism Dirham Fees",
    "Cleaning Fees",
]

# Input money column -> output column name
MONEY_COLUMNS = {
    "Base Revenue": "Base Revenue per Night",
    "Total Revenue": "Total Revenue per Night",
    "Room Revenue": "Room Revenue per Night",
    "SC on Room Revenue": "Service Charge per Night",
    "VAT on Room Rev": "VAT on Room Revenue per Night",
    "VAT on SC": "VAT on Service Charge per Night",
    "Cleaning Fees Without VAT": "Cleaning Fees (Excl VAT) per Night",
    "VAT on Cleaning Fees": "VAT on Cleaning Fees per Night",
    "Tourism Dirham Fees": "Tourism Dirham Fees per Night",
    "Cleaning Fees": "Cleaning Fees per Night",
}

OUTPUT_COLUMNS = [
    "Reservation Number",
    "Apartment",
    "Guest Name",
    "Sub Channel",
    "Date",
    "Booking Date",
    "Nights",
    *MONEY_COLUMNS.values(),
]

EXCEL_EPOCH = pd.Timestamp("1899-12-30")


# ---------------- HELPERS ----------------

def clean_column_names(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = (
        df.columns.astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
    )
    return df


def to_money(series: pd.Series) -> tuple[pd.Series, pd.Series]:
    """
    Convert a column to numbers, accepting text like "1,000", "AED 1,000.50" or "(50)".
    Returns (numbers, mask of cells that had a value but could not be read).
    """
    if pd.api.types.is_numeric_dtype(series):
        return series.fillna(0.0).astype(float), pd.Series(False, index=series.index)

    text = series.astype("string").str.strip()
    negative = text.str.match(r"^\(.*\)$", na=False)
    cleaned = text.str.replace(r"[^0-9.\-]", "", regex=True)
    numbers = pd.to_numeric(cleaned, errors="coerce")
    numbers = numbers.where(~negative, -numbers.abs())

    unreadable = numbers.isna() & text.notna() & (text != "")
    return numbers.fillna(0.0).astype(float), unreadable


def to_excel_serial(dates: pd.Series) -> pd.Series:
    return (pd.to_datetime(dates, errors="coerce") - EXCEL_EPOCH).dt.days


def build_template_excel() -> bytes:
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        pd.DataFrame(columns=TEMPLATE_COLUMNS).to_excel(
            writer, sheet_name="Template", index=False
        )
    return buffer.getvalue()


# ---------------- CORE LOGIC ----------------

def split_reservations_daily(df: pd.DataFrame):
    """
    Returns (daily_df, skipped_df, unreadable_money_df).

    - 1 row per night (Arrival up to the night before Departure)
    - Money columns split evenly across nights, rounded to 2dp,
      with any rounding remainder added to the last night so totals still match
    - Rows that can't be split are returned in skipped_df, with a reason
    """
    df = clean_column_names(df)

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {', '.join(missing)}")

    df["_row"] = range(2, len(df) + 2)  # Excel row number (row 1 = headers)

    for col in ["Arrival", "Departure", "Booking Date"]:
        df[col] = pd.to_datetime(df[col], dayfirst=True, errors="coerce")

    # Money columns -> numbers, remembering anything we couldn't read
    money_cols = [c for c in MONEY_COLUMNS if c in df.columns]
    unreadable_rows = []
    for col in money_cols:
        original = df[col].copy()
        df[col], bad = to_money(df[col])
        for idx in df.index[bad]:
            unreadable_rows.append(
                {
                    "Excel Row": df.at[idx, "_row"],
                    "Reservation Number": df.at[idx, "Reservation Number"],
                    "Column": col,
                    "Value": original.at[idx],
                }
            )

    # Work out which rows can't be split
    nights = (df["Departure"] - df["Arrival"]).dt.days
    reason = pd.Series(pd.NA, index=df.index, dtype="object")
    reason[df["Arrival"].isna()] = "Arrival date missing or unreadable"
    reason[reason.isna() & df["Departure"].isna()] = "Departure date missing or unreadable"
    reason[reason.isna() & (nights == 0)] = "0 nights (Arrival = Departure)"
    reason[reason.isna() & (nights < 0)] = "Departure is before Arrival"

    skipped = df.loc[reason.notna(), ["_row", "Reservation Number"]].copy()
    skipped["Reason"] = reason[reason.notna()]
    if money_cols:
        skipped["Total value not split"] = df.loc[reason.notna(), money_cols].sum(axis=1)
    skipped = skipped.rename(columns={"_row": "Excel Row"}).reset_index(drop=True)

    # Keep valid rows and expand to one row per night
    good = df.loc[reason.isna()].copy()
    good["_nights"] = nights[reason.isna()].astype(int)
    good["_line"] = range(len(good))
    good["_stay"] = [
        pd.date_range(a, periods=n, freq="D")
        for a, n in zip(good["Arrival"], good["_nights"])
    ]
    daily = good.explode("_stay").reset_index(drop=True)

    # Split money evenly, round, push remainder to last night
    is_last = ~daily["_line"].duplicated(keep="last")
    for col in money_cols:
        line_total = daily[col].round(2)
        per_night = (daily[col] / daily["_nights"]).round(2)
        remainder = (line_total - per_night * daily["_nights"]).round(2)
        daily[col] = (per_night + remainder.where(is_last, 0.0)).round(2)

    daily["Date"] = to_excel_serial(daily["_stay"])
    daily["Booking Date"] = to_excel_serial(daily["Booking Date"])
    daily["Nights"] = 1

    daily = daily.rename(columns={"Channel": "Sub Channel", **MONEY_COLUMNS})
    daily = daily[[c for c in OUTPUT_COLUMNS if c in daily.columns]]

    return daily, skipped, pd.DataFrame(unreadable_rows)


def build_output_excel(original: pd.DataFrame, daily: pd.DataFrame) -> bytes:
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        original.to_excel(writer, sheet_name="Original Data", index=False)
        daily.to_excel(writer, sheet_name="Reservations Daily Split", index=False)
    return buffer.getvalue()


# ---------------- APP ----------------

st.set_page_config(page_title="Reservation Daily Split", page_icon="🗓️", layout="centered")

st.title("🗓️ Reservation Daily Split")
st.caption(
    "Turn reservation-level bookings into one row per night, with revenue and fees "
    "split evenly across nights and dates as Excel date values."
)

with st.expander("Need the right format? Download the template"):
    st.write(
        f"Required columns: **{', '.join(REQUIRED_COLUMNS)}**. "
        "Revenue and fee columns are optional and split automatically if present."
    )
    st.download_button(
        "Download Excel template",
        data=build_template_excel(),
        file_name="reservations_template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        icon="📄",
    )

uploaded_file = st.file_uploader("Upload your reservations file", type=["xlsx"])

if uploaded_file is None:
    st.info("Upload an Excel file (.xlsx) to get started.")
    st.stop()

try:
    df_input = clean_column_names(pd.read_excel(uploaded_file))
    df_daily, df_skipped, df_unreadable = split_reservations_daily(df_input)
except ValueError as e:
    st.error(str(e))
    st.stop()
except Exception as e:
    st.error(f"Couldn't read this file: {e}")
    st.stop()

# Summary
c1, c2, c3 = st.columns(3)
c1.metric("Reservations", f"{len(df_input) - len(df_skipped):,}")
c2.metric("Nights", f"{len(df_daily):,}")
if "Total Revenue per Night" in df_daily.columns:
    c3.metric("Total Revenue", f"{df_daily['Total Revenue per Night'].sum():,.2f}")
else:
    c3.metric("Skipped rows", f"{len(df_skipped):,}")

# Warnings
if not df_skipped.empty:
    st.warning(
        f"{len(df_skipped)} row(s) couldn't be split and are **not** in the daily output."
    )
    st.dataframe(df_skipped, hide_index=True, use_container_width=True)

if not df_unreadable.empty:
    st.warning(
        f"{len(df_unreadable)} money value(s) couldn't be read and were treated as 0."
    )
    st.dataframe(df_unreadable, hide_index=True, use_container_width=True)

# Previews
tab_daily, tab_original = st.tabs(["Daily split", "Original data"])
with tab_daily:
    st.dataframe(df_daily.head(50), hide_index=True, use_container_width=True)
    if len(df_daily) > 50:
        st.caption(f"Showing first 50 of {len(df_daily):,} rows.")
with tab_original:
    st.dataframe(df_input.head(50), hide_index=True, use_container_width=True)

st.download_button(
    "Download Excel (Original + Daily Split)",
    data=build_output_excel(df_input, df_daily),
    file_name="reservations_daily_split.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
    icon="📥",
    use_container_width=True,
)

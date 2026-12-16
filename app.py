"""Streamlit dashboard for exact Excel bill-amount matching.

Run with:
    pip install -r requirements.txt
    streamlit run app.py

The uploaded file is read into memory and is never modified.
"""

from __future__ import annotations

import base64
import hashlib
import re
import threading
import time
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

from excel_export import build_workbook
from matching_engine import (
    MATCHING_ENGINE_VERSION,
    count_valid_bills,
    filter_matchable_rows,
    match_repeated_groups,
    parse_money,
)

_APP_DIR = Path(__file__).resolve().parent
_LOGO_PATH = _APP_DIR / "assets" / "paymk_logo.png"
MAX_AUTO_SECONDS = 180


_WHATSAPP_LOGO = Path(
    r"C:\Users\yogib\AppData\Local\Packages\5319275A.WhatsAppDesktop_cv1g1gvanyjgm"
    r"\LocalState\sessions\DBDCFF66BAABC90FAA56A59877258AA9C2110322"
    r"\transfers\2026-50\file_0000000031d0820bb947f5820bb372c2.png"
)


def _brand_logo_path() -> Path | None:
    if _LOGO_PATH.is_file():
        return _LOGO_PATH
    if _WHATSAPP_LOGO.is_file():
        return _WHATSAPP_LOGO
    return None


def _parse_bill_sizes(text: str) -> tuple[int, ...]:
    raw = "" if text is None else str(text).strip()
    if not raw:
        raise ValueError("Enter how many bills you want in each group.")
    sizes: list[int] = []
    for piece in re.split(r"[,;\s]+|\bor\b", raw, flags=re.IGNORECASE):
        token = piece.strip()
        if not token:
            continue
        if not token.isdigit():
            raise ValueError(f"Bill count '{token}' is not a whole number.")
        size = int(token)
        if size < 1 or size > 20:
            raise ValueError("Bill count must be from 1 to 20.")
        if size not in sizes:
            sizes.append(size)
    if not sizes:
        raise ValueError("Enter a bill count, such as 5 or 6,7.")
    return tuple(sizes)


def _auto_time_limit(row_count: int) -> int:
    rows = max(1, int(row_count))
    return min(MAX_AUTO_SECONDS, max(60, 30 + rows // 5))


def _progress_caption(message: str, fraction: float, time_limit: int, *, elapsed: float | None = None) -> str:
    fraction = min(max(fraction, 0.0), 1.0)
    percent = int(fraction * 100)
    remaining = max(0, int((1.0 - fraction) * time_limit))
    elapsed_bit = f" · {int(elapsed)}s elapsed" if elapsed is not None else ""
    return f"{message} · {percent}%{elapsed_bit} · ~{remaining}s left"


def _render_brand_logo(logo_path: Path, *, sidebar: bool = False) -> None:
    encoded = base64.b64encode(logo_path.read_bytes()).decode("ascii")
    brand_class = "paymk-brand paymk-brand--sidebar" if sidebar else "paymk-brand"
    logo_class = "paymk-logo paymk-logo--sidebar" if sidebar else "paymk-logo"
    st.markdown(
        f'<div class="{brand_class}"><img class="{logo_class}" src="data:image/png;base64,{encoded}" alt="Paymk.live" /></div>',
        unsafe_allow_html=True,
    )


def _valid_amount_cells(table: pd.DataFrame, column: str) -> int:
    sample = table[column].head(min(800, len(table)))
    return sum(1 for value in sample if parse_money(value)[2] is None)


def _drop_export_metadata(table: pd.DataFrame) -> pd.DataFrame:
    if table.empty:
        return table
    frame = table.copy()
    first = frame.iloc[:, 0].astype(str).str.strip().str.lower()
    keep = ~first.str.contains("left out records", na=False)
    for index in frame.index:
        row = frame.loc[index]
        lead = str(row.iloc[0]).strip().upper()
        values = [str(value).strip().upper() for value in row.tolist() if value is not None and str(value).strip()]
        if lead == "KNO" and any(value == "AMOUNT" for value in values):
            keep.loc[index] = False
    return frame.loc[keep].reset_index(drop=True)


def _fix_kno_export_shift(table: pd.DataFrame) -> pd.DataFrame:
    names = {str(column): column for column in table.columns}
    if not {"Group", "KNO", "Amount"}.issubset(names):
        return table
    group_col = names["Group"]
    kno_col = names["KNO"]
    amount_col = names["Amount"]
    sample = table.head(min(80, len(table)))
    kno_valid = _valid_amount_cells(sample, kno_col)
    amount_valid = _valid_amount_cells(sample, amount_col)
    text_amount = sample[amount_col].astype(str).str.contains(r"[A-Za-z]", regex=True).mean() > 0.4
    numeric_group = sample[group_col].astype(str).str.replace(".", "", regex=False).str.isdigit().mean() > 0.4
    if kno_valid >= max(5, amount_valid * 2) and text_amount and numeric_group:
        repaired = pd.DataFrame(
            {
                "KNO": table[group_col],
                "Amount": table[kno_col],
                "Description": table[amount_col],
            }
        )
        if "Description" in names:
            desc_col = names["Description"]
            repaired["Description"] = table[desc_col].where(table[desc_col].notna(), repaired["Description"])
        return repaired
    return table


def load_excel(data: bytes, filename: str) -> pd.DataFrame:
    """Read the first worksheet of an .xlsx file into a cleaned table."""
    lowered = filename.strip().lower()
    if lowered.endswith(".xls") and not lowered.endswith(".xlsx"):
        raise ValueError(
            "This file is in the legacy .xls format. Open it in Excel, save it as .xlsx, and upload that file."
        )
    if not lowered.endswith(".xlsx"):
        raise ValueError("Upload an Excel .xlsx file.")
    try:
        table = pd.read_excel(BytesIO(data), sheet_name=0, engine="openpyxl")
    except Exception as exc:
        raise ValueError(
            "The file could not be read as an Excel workbook. Upload a valid .xlsx file."
        ) from exc
    if _headers_are_values(table.columns):
        try:
            table = pd.read_excel(BytesIO(data), sheet_name=0, header=None, engine="openpyxl")
        except Exception as exc:
            raise ValueError(
                "The file could not be read as an Excel workbook. Upload a valid .xlsx file."
            ) from exc
        table.columns = ["Amount"] if table.shape[1] == 1 else [f"Column {i + 1}" for i in range(table.shape[1])]
    table = _normalize_table(table)
    table = _drop_export_metadata(table)
    table = _fix_kno_export_shift(table)
    return _name_three_data_columns(table)


def main() -> None:
    logo_path = _brand_logo_path()
    st.set_page_config(
        page_title="Paymk.live — Bill Grouping",
        page_icon=str(logo_path) if logo_path else None,
        layout="wide",
        initial_sidebar_state="expanded",
    )
    st.markdown(
        """
        <style>
        :root {
            --text: #0f172a;
            --muted: #64748b;
            --blue: #2563eb;
            --blue-hover: #1d4ed8;
            --violet: #7c3aed;
            --cyan: #0891b2;
            --emerald: #059669;
            --border: #e2e8f0;
            --card: #ffffff;
            --grad-main: linear-gradient(145deg, #eef2ff 0%, #e0f2fe 38%, #fae8ff 72%, #ecfdf5 100%);
        }
        .stApp, [data-testid="stAppViewContainer"], .main, [data-testid="stMain"] {
            background: var(--grad-main) !important;
            background-attachment: fixed !important;
            color: var(--text) !important;
        }
        header[data-testid="stHeader"] {
            background: transparent !important;
            backdrop-filter: none;
        }
        [data-testid="stToolbar"],
        [data-testid="stToolbarActions"],
        [data-testid="stMainMenu"],
        [data-testid="stHeaderActionElements"],
        .stDeployButton,
        footer {
            display: none !important;
            visibility: hidden !important;
        }
        section[data-testid="stSidebar"] {
            background-color: rgba(255, 255, 255, 0.9) !important;
        }
        .block-container {
            padding: clamp(1rem, 3vw, 2rem) clamp(0.85rem, 4vw, 1.75rem) clamp(2rem, 5vw, 3rem);
            max-width: min(820px, calc(100vw - 1.25rem));
            width: 100%;
            background: rgba(255, 255, 255, 0.88);
            backdrop-filter: blur(14px);
            border: 1px solid rgba(255, 255, 255, 0.95);
            border-radius: clamp(12px, 2vw, 20px);
            box-shadow: 0 16px 48px rgba(79, 70, 229, 0.1), 0 4px 16px rgba(8, 145, 178, 0.08);
        }
        [data-testid="stHorizontalBlock"] {
            flex-wrap: wrap !important;
            gap: 0.65rem 0.75rem;
        }
        @media (max-width: 720px) {
            [data-testid="stHorizontalBlock"] > div[data-testid="column"] {
                flex: 1 1 100% !important;
                min-width: 100% !important;
                width: 100% !important;
            }
        }
        @media (min-width: 721px) and (max-width: 900px) {
            [data-testid="stMetric"] {
                min-height: 4.5rem;
            }
        }
        h1, h2, h3, h4 {font-weight: 650 !important;}
        h1 {
            letter-spacing: -0.03em; margin-bottom: 0.5rem;
            font-size: clamp(1.35rem, 4vw, 2rem) !important;
            line-height: 1.2 !important;
            background: linear-gradient(92deg, #1d4ed8 0%, #7c3aed 48%, #0891b2 100%);
            -webkit-background-clip: text;
            background-clip: text;
            color: transparent !important;
        }
        h2 {
            font-size: clamp(1.1rem, 3vw, 1.45rem) !important;
            color: #1e3a8a !important;
        }
        h3, h4 { color: var(--text) !important; }
        p, li, span, [data-testid="stMarkdownContainer"] p,
        [data-testid="stMarkdownContainer"] strong {color: var(--text) !important;}
        .stCaption, small {color: var(--muted) !important;}
        label, [data-testid="stWidgetLabel"] p {color: var(--text) !important; font-weight: 500 !important;}
        div[data-testid="stMetric"] {
            background: var(--card); border: 1px solid var(--border);
            border-radius: 12px; padding: 0.5rem 0.65rem;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.04);
        }
        [data-testid="stHorizontalBlock"] > [data-testid="column"]:nth-child(1) div[data-testid="stMetric"] {
            border-top: 3px solid #3b82f6;
            background: linear-gradient(160deg, #eff6ff, #ffffff);
        }
        [data-testid="stHorizontalBlock"] > [data-testid="column"]:nth-child(2) div[data-testid="stMetric"] {
            border-top: 3px solid #8b5cf6;
            background: linear-gradient(160deg, #f5f3ff, #ffffff);
        }
        [data-testid="stHorizontalBlock"] > [data-testid="column"]:nth-child(3) div[data-testid="stMetric"] {
            border-top: 3px solid #06b6d4;
            background: linear-gradient(160deg, #ecfeff, #ffffff);
        }
        [data-testid="stHorizontalBlock"] > [data-testid="column"]:nth-child(4) div[data-testid="stMetric"] {
            border-top: 3px solid #10b981;
            background: linear-gradient(160deg, #ecfdf5, #ffffff);
        }
        div[data-testid="stMetric"] label {color: var(--muted) !important;}
        div[data-testid="stMetric"] [data-testid="stMetricValue"] {color: var(--text) !important;}
        .stButton > button[kind="primary"],
        [data-testid="baseButton-primary"] {
            background: linear-gradient(135deg, #2563eb 0%, #7c3aed 100%) !important;
            color: #ffffff !important;
            border: none !important;
            border-radius: 10px !important;
            padding: 0.55rem 1.25rem !important;
            font-weight: 600 !important;
            box-shadow: 0 6px 20px rgba(99, 102, 241, 0.35);
            transition: transform 0.15s ease, box-shadow 0.15s ease, filter 0.15s ease;
        }
        [data-testid="stDownloadButton"] > button[kind="primary"] {
            background: linear-gradient(135deg, #0891b2 0%, #059669 100%) !important;
            color: #ffffff !important;
            border: none !important;
            border-radius: 10px !important;
            font-weight: 600 !important;
            box-shadow: 0 6px 20px rgba(5, 150, 105, 0.3);
        }
        .stButton > button[kind="primary"]:hover,
        [data-testid="baseButton-primary"]:hover {
            filter: brightness(1.05);
            box-shadow: 0 8px 24px rgba(99, 102, 241, 0.45);
        }
        [data-testid="stDownloadButton"] > button[kind="primary"]:hover {
            filter: brightness(1.05);
            box-shadow: 0 8px 24px rgba(5, 150, 105, 0.4);
        }
        .stButton > button[kind="secondary"] {
            border-radius: 10px !important;
            border: 1px solid #c7d2fe !important;
            color: #3730a3 !important;
            background: #f8fafc !important;
        }
        [data-testid="stFileUploader"] {
            border: 2px dashed #a5b4fc;
            border-radius: 12px;
            padding: 0.5rem;
            background: linear-gradient(180deg, #f8fafc, #ffffff);
        }
        [data-testid="stFileUploader"] label,
        [data-testid="stFileUploader"] small,
        [data-testid="stFileUploader"] span,
        [data-testid="stFileUploader"] p {
            color: var(--text) !important;
        }
        [data-testid="stFileUploader"] section,
        [data-testid="stFileUploaderDropzone"] {
            background: var(--card) !important;
            border-color: var(--border) !important;
        }
        [data-testid="stFileUploaderDropzone"] span,
        [data-testid="stFileUploaderDropzone"] small {
            color: var(--muted) !important;
        }
        [data-testid="stFileUploader"] button {
            background: linear-gradient(135deg, #2563eb, #4f46e5) !important;
            color: #fff !important;
            border: none !important;
        }
        [data-baseweb="input"] input, [data-baseweb="textarea"] textarea,
        div[data-testid="stNumberInput"] input,
        div[data-testid="stSelectbox"] div[data-baseweb="select"] > div {
            border-radius: 8px !important;
            color: var(--text) !important;
            background-color: #f8fafc !important;
            border: 1px solid #cbd5e1 !important;
        }
        div[data-testid="stDataFrame"] {
            background: var(--card);
            border-radius: 8px;
            overflow-x: auto;
            max-width: 100%;
        }
        .stButton > button, [data-testid="stDownloadButton"] > button {
            min-height: 2.75rem;
        }
        div[data-testid="stProgress"] > div {
            background-color: #dbeafe !important;
            border-radius: 999px !important;
            overflow: hidden;
        }
        div[data-testid="stProgress"] > div > div > div,
        div[data-testid="stProgress"] > div > div {
            background: linear-gradient(90deg, #15803d 0%, #22c55e 55%, #4ade80 100%) !important;
            border-radius: 999px !important;
        }
        div[data-testid="stProgress"] label,
        div[data-testid="stProgress"] [data-testid="stMarkdownContainer"] p {
            color: #14532d !important;
            font-weight: 600 !important;
        }
        .intro-panel {
            margin: 0 0 1.25rem 0;
            padding: 1rem 1.1rem;
            border-radius: 14px;
            border: 1px solid #c7d2fe;
            background: linear-gradient(135deg, rgba(239, 246, 255, 0.95), rgba(245, 243, 255, 0.92));
            box-shadow: 0 8px 24px rgba(99, 102, 241, 0.08);
            line-height: 1.55;
            color: #1e293b;
            font-size: 0.98rem;
        }
        .intro-panel strong { color: #3730a3; }
        .process-note {
            margin: 0.75rem 0 1rem 0;
            padding: 0.85rem 1rem;
            border-radius: 12px;
            border-left: 4px solid #7c3aed;
            background: linear-gradient(90deg, #f5f3ff, #faf5ff);
            color: #4c1d95;
            font-size: 0.93rem;
            line-height: 1.5;
        }
        button[data-baseweb="tab"] {color: var(--muted) !important;}
        button[data-baseweb="tab"][aria-selected="true"] {
            color: #5b21b6 !important;
            border-bottom: 3px solid #7c3aed !important;
            font-weight: 600 !important;
        }
        [data-testid="stAlertContainer"] { border-radius: 12px !important; }
        [data-testid="stAlertContentInfo"] {
            background: linear-gradient(135deg, #2563eb 0%, #4f46e5 100%) !important;
            border: 1px solid #6366f1 !important;
            border-radius: 12px !important;
        }
        [data-testid="stAlertContentInfo"] p,
        [data-testid="stAlertContentInfo"] div,
        [data-testid="stAlertContentInfo"] span,
        [data-testid="stAlertContentInfo"] [data-testid="stMarkdownContainer"],
        [data-testid="stAlertContentInfo"] [data-testid="stMarkdownContainer"] p {
            color: #ffffff !important;
        }
        [data-testid="stAlertContentSuccess"] {
            background: linear-gradient(135deg, #059669, #0d9488) !important;
            border-radius: 12px !important;
        }
        [data-testid="stAlertContentSuccess"] p,
        [data-testid="stAlertContentSuccess"] [data-testid="stMarkdownContainer"] p {
            color: #ffffff !important;
        }
        [data-testid="stAlertContentWarning"] {
            background: linear-gradient(135deg, #d97706, #ca8a04) !important;
            border-radius: 12px !important;
        }
        [data-testid="stAlertContentWarning"] p,
        [data-testid="stAlertContentWarning"] [data-testid="stMarkdownContainer"] p {
            color: #ffffff !important;
        }
        [data-testid="stAlertContentError"] {
            background: linear-gradient(135deg, #dc2626, #e11d48) !important;
            border-radius: 12px !important;
        }
        [data-testid="stAlertContentError"] p,
        [data-testid="stAlertContentError"] [data-testid="stMarkdownContainer"] p {
            color: #ffffff !important;
        }
        [data-testid="stAlert"] {
            border-radius: 12px;
            background: linear-gradient(135deg, #2563eb, #4f46e5) !important;
            border: 1px solid #6366f1 !important;
        }
        [data-testid="stAlert"] p, [data-testid="stAlert"] div,
        [data-testid="stAlert"] span,
        [data-testid="stAlert"] [data-testid="stMarkdownContainer"] p {
            color: #ffffff !important;
        }
        div[data-baseweb="notification"] {
            background: linear-gradient(135deg, #2563eb, #4f46e5) !important;
            border: 1px solid #6366f1 !important;
        }
        div[data-baseweb="notification"] div,
        div[data-baseweb="notification"] p,
        div[data-baseweb="notification"] span {
            color: #ffffff !important;
        }
        hr {
            margin: 1.5rem 0;
            border: none;
            height: 2px;
            background: linear-gradient(90deg, #93c5fd, #c4b5fd, #67e8f9, #6ee7b7);
            border-radius: 2px;
        }
        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #0f172a 0%, #1e3a8a 55%, #312e81 100%) !important;
            border-right: 1px solid rgba(148, 163, 184, 0.35);
        }
        section[data-testid="stSidebar"] label,
        section[data-testid="stSidebar"] p,
        section[data-testid="stSidebar"] span,
        section[data-testid="stSidebar"] small,
        section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p {
            color: #e2e8f0 !important;
        }
        section[data-testid="stSidebar"] .stCaption { color: #94a3b8 !important; }
        .paymk-brand {
            display: flex;
            justify-content: center;
            align-items: center;
            width: 100%;
            margin: 0 auto 0.75rem;
            padding: 0.5rem 0.35rem;
            border-radius: 12px;
            background: rgba(15, 23, 42, 0.35);
            overflow: visible;
        }
        .paymk-brand--sidebar { margin-bottom: 0.5rem; }
        .paymk-logo {
            width: min(100%, 520px);
            max-width: 94vw;
            height: auto;
            object-fit: contain;
            object-position: center;
            display: block;
        }
        .paymk-logo--sidebar {
            width: 100%;
            max-width: 96px;
        }
        .main-hero {
            margin: 0.25rem 0 1.1rem 0;
            padding: 1.15rem 1.35rem;
            border-radius: 16px;
            border: 1px solid #c7d2fe;
            background: linear-gradient(135deg, rgba(255,255,255,0.96), rgba(239,246,255,0.94));
            box-shadow: 0 12px 36px rgba(79, 70, 229, 0.1);
        }
        .main-hero h1 { margin-top: 0 !important; margin-bottom: 0.35rem !important; }
        @media (max-width: 480px) {
            .paymk-logo {
                width: min(100%, 360px);
                max-width: 96vw;
            }
            .block-container {
                max-width: 100%;
                border-radius: 12px;
                box-shadow: 0 8px 24px rgba(79, 70, 229, 0.08);
            }
            .paymk-brand { border-radius: 12px; }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    with st.sidebar:
        if logo_path:
            _render_brand_logo(logo_path, sidebar=True)
        st.markdown("##### सेटिंग्स")
        uploaded = st.file_uploader("Excel file", type=["xlsx", "xls"], accept_multiple_files=False)
        bill_count_text = st.text_input(
            "Bill count",
            value="",
            placeholder="5 या 6,7",
            help="Har group mein kitne bills",
        )
        target_total = st.number_input("Group total (₹)", min_value=0.01, step=1.0, value=10000.0, format="%.2f")
        submitted = st.button("Run grouping", type="primary", use_container_width=True)

    st.markdown(
        '<div class="main-hero"><h1>Bill Grouping</h1>'
        "<p>Ek hi baar mein <strong>maximum groups</strong> — same Excel, same settings par hamesha same result.</p></div>",
        unsafe_allow_html=True,
    )

    if uploaded is None:
        st.info("बाएँ पैनल से Excel अपलोड करें, bill count और amount भरें, फिर **Run grouping** दबाएँ।")
        return

    fresh_bytes = uploaded.getvalue()
    if fresh_bytes:
        st.session_state["excel_bytes"] = fresh_bytes
        st.session_state["excel_name"] = uploaded.name
    file_bytes = st.session_state.get("excel_bytes") or fresh_bytes
    excel_name = st.session_state.get("excel_name") or uploaded.name
    if not file_bytes:
        st.error("Excel फ़ाइल दुबारा चुनें — upload buffer खाली है।")
        return
    file_digest = hashlib.sha256(file_bytes).hexdigest()
    file_token = (file_digest, excel_name)
    if st.session_state.get("file_token") != file_token:
        st.session_state["file_token"] = file_token
        st.session_state.pop("pack", None)
        st.session_state.pop("run_key", None)

    with st.spinner("Excel load ho rahi hai…"):
        try:
            table = load_excel(file_bytes, excel_name)
        except ValueError as exc:
            st.error(str(exc))
            return

    columns = [str(column) for column in table.columns]
    amount_column = _amount_column(table, columns)
    valid_count = count_valid_bills(table, amount_column)
    bill_column = _find_kno_column(table, columns, amount_column)
    customer_column = _optional_column(columns, ("customer", "client", "party"), amount_column)
    date_column = _optional_column(columns, ("date",), amount_column)

    m1, m2, m3 = st.columns(3)
    m1.metric("Rows", f"{len(table):,}")
    m2.metric("Valid amounts", f"{valid_count:,}")
    m3.metric("File", excel_name)

    if submitted:
        pack = None
        try:
            bill_sizes = _parse_bill_sizes(bill_count_text)
            bill_count = min(bill_sizes)
        except ValueError as exc:
            st.error(str(exc))
            bill_count = 0
        amount, paise, money_error = parse_money(target_total)
        if money_error or paise is None or paise <= 0:
            st.error(f"Group total valid nahi hai: {money_error or 'invalid'}")
            bill_count = 0
        run_key = (MATCHING_ENGINE_VERSION, file_token, bill_sizes, int(paise) if paise else 0)
        if (
            bill_count
            and valid_count >= bill_count
            and st.session_state.get("run_key") == run_key
            and st.session_state.get("pack") is not None
        ):
            st.info("Same file और same settings — पिछला final result दिखाया जा रहा है।")
        elif bill_count and valid_count < bill_count:
            st.error(
                f"Only {valid_count:,} rows have a valid amount; you need at least {bill_count} for one group. "
                "Check the Amount column or the sheet."
            )
        elif bill_count:
            st.session_state.pop("pack", None)
            match_table, skipped, _invalid = filter_matchable_rows(table, amount_column)
            pack = _run_match(
                match_table,
                excel_name,
                bill_column,
                amount_column,
                customer_column,
                date_column,
                bill_count,
                bill_sizes,
                float(target_total),
                _auto_time_limit(len(match_table)),
            )
        if pack is not None:
            st.session_state["pack"] = pack
            st.session_state["run_key"] = run_key

    pack = st.session_state.get("pack")
    if pack is not None:
        _show_results(pack)


def _run_match(
    table,
    source_name,
    bill_column,
    amount_column,
    customer_column,
    date_column,
    bill_count,
    bill_sizes,
    target_total,
    time_limit,
):
    amount, paise, error = parse_money(target_total)
    if error or amount is None or paise is None or paise <= 0:
        st.error(f"Group total is not valid: {error or 'Invalid amount'}.")
        return None

    holder: dict = {"fraction": 0.02, "message": "Starting"}
    errors: list[BaseException] = []

    def progress(fraction: float, message: str) -> None:
        holder["fraction"] = fraction
        holder["message"] = message

    def worker() -> None:
        try:
            result = match_repeated_groups(
                table,
                bill_column,
                amount_column,
                bill_count,
                amount,
                paise,
                bill_counts=bill_sizes if len(bill_sizes) > 1 else None,
                time_limit_seconds=time_limit,
                progress=progress,
            )
            holder["pack"] = {
                "result": result,
                "customer_column": customer_column,
                "date_column": date_column,
                "source_name": source_name,
            }
        except Exception as exc:
            errors.append(exc)

    time_limit = min(MAX_AUTO_SECONDS, max(1, int(time_limit)))
    worker_thread = threading.Thread(target=worker, daemon=True)
    worker_thread.start()
    started_at = time.time()
    progress_bar = st.progress(
        0.02, text=_progress_caption("Starting", 0.02, time_limit, elapsed=0)
    )
    while worker_thread.is_alive():
        message = str(holder.get("message", "Matching"))
        fraction = float(holder.get("fraction", 0.1))
        display_fraction = min(max(fraction, 0.02), 0.99)
        elapsed = time.time() - started_at
        progress_bar.progress(
            display_fraction,
            text=_progress_caption(message, display_fraction, time_limit, elapsed=elapsed),
        )
        time.sleep(0.15)
    worker_thread.join()
    progress_bar.empty()
    if errors:
        exc = errors[0]
        if isinstance(exc, ValueError) and "At least" in str(exc) and "valid bills" in str(exc):
            st.error("Not enough valid amount rows. Check the Amount column and try again.")
        else:
            st.error(str(exc) if isinstance(exc, ValueError) else f"Matching stopped: {exc}")
        return None
    return holder.get("pack")


def _show_results(pack: dict) -> None:
    result = pack["result"]
    st.divider()
    matched_bills = len(result.matched_row_indices)
    left = len(result.unmatched_row_indices)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Groups", len(result.groups))
    c2.metric("Bills grouped", matched_bills)
    c3.metric("Remaining", left)
    c4.metric("Time", f"{result.solve_seconds:.1f}s")

    if result.groups:
        st.success(result.matching_status)
    else:
        st.warning(result.matching_status)
    if result.timed_out:
        st.warning(
            "Time limit reach ho gayi — ho sakta hai aur groups ban sakte hon. "
            "Same settings dubara Run karne par pehle wala cached result hi dikhega (naya random solve nahi)."
        )
    group_sig = hashlib.sha256(
        repr([tuple(sorted(g.row_indices)) for g in sorted(result.groups, key=lambda g: g.group_id)]).encode()
    ).hexdigest()[:12]
    st.caption(
        f"Result ID: {group_sig} · solver limit {int(result.time_limit_seconds)}s · "
        "Same Excel + same bill count + same amount = हमेशा same groups."
    )
    preview = _grouping_preview_frame(result)
    if not preview.empty:
        st.subheader("Excel preview (download se pehle)")
        st.dataframe(preview, use_container_width=True, height=420)
    workbook = build_workbook(
        result,
        customer_column=pack.get("customer_column"),
        date_column=pack.get("date_column"),
        source_name=pack.get("source_name", ""),
    )
    st.download_button(
        "Download Excel",
        data=workbook,
        file_name="bill_amount_matching.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )


def _grouping_preview_frame(result) -> pd.DataFrame:
    table = result.table
    amount_column = result.amount_column
    bill_column = result.bill_column or ""
    rows: list[dict[str, object]] = []
    for group in sorted(result.groups, key=lambda item: item.group_id):
        running = 0.0
        for index in sorted(group.row_indices):
            row = table.iloc[int(index)]
            amount = result.amounts_by_row.get(index, row[amount_column])
            kno = ""
            if bill_column and bill_column in table.columns:
                kno = row[bill_column]
            rows.append(
                {
                    "Group": group.group_id,
                    "KNO": kno,
                    "Amount": float(amount) if amount is not None else None,
                    "Line": "bill",
                }
            )
            running += float(amount)
        rows.append(
            {
                "Group": group.group_id,
                "KNO": "",
                "Amount": round(running, 2),
                "Line": "group total",
            }
        )
    if not rows:
        return pd.DataFrame(columns=["Group", "KNO", "Amount", "Line"])
    frame = pd.DataFrame(rows)
    return frame[["Group", "KNO", "Amount", "Line"]]


def _name_three_data_columns(table: pd.DataFrame) -> pd.DataFrame:
    if table.shape[1] != 3:
        return table
    names = [str(name) for name in table.columns]
    unnamed_like = all(name.startswith("Unnamed") or name.startswith("Column ") for name in names)
    if not unnamed_like and not {"KNO", "Amount"}.issubset({n.upper() for n in names}):
        return table
    amount_index = _score_amount_columns(table, names)
    other_indexes = [index for index in range(3) if index != amount_index]
    kno_index = max(other_indexes, key=lambda index: table.iloc[:, index].astype(str).nunique())
    desc_index = next(index for index in other_indexes if index != kno_index)
    rename = {
        table.columns[desc_index]: "Description",
        table.columns[kno_index]: "KNO",
        table.columns[amount_index]: "Amount",
    }
    return table.rename(columns=rename)


def _normalize_table(table: pd.DataFrame) -> pd.DataFrame:
    frame = table.dropna(how="all").copy()
    keep = []
    for column in frame.columns:
        header = str(column).strip() or "Unnamed"
        if header.startswith("Unnamed") and frame[column].isna().all():
            continue
        keep.append(column)
    if not keep:
        raise ValueError("The Excel file has no columns.")
    frame = frame.loc[:, keep]
    names: list[str] = []
    seen: dict[str, int] = {}
    for column in frame.columns:
        header = str(column).strip() or "Unnamed"
        count = seen.get(header, 0) + 1
        seen[header] = count
        names.append(header if count == 1 else f"{header} ({count})")
    frame.columns = names
    frame = frame.reset_index(drop=True)
    if len(frame) == 0:
        raise ValueError("The Excel file has no data rows.")
    return frame


def _headers_are_values(columns) -> bool:
    names = [str(column).strip() for column in columns]
    if not names:
        return False
    hits = 0
    for name in names:
        _amount, _paise, error = parse_money(name)
        if error is None and name.lower() not in {"amount", "total", "amt"}:
            hits += 1
    return hits == len(names)


def _amount_column(table: pd.DataFrame, columns: list[str]) -> str:
    if len(columns) == 1:
        st.caption(f"Amount column: {columns[0]}")
        return columns[0]
    scored_index = _score_amount_columns(table, columns)
    min_valid = max(3, len(table) // 20)
    if "Amount" in columns and _valid_amount_cells(table, "Amount") >= min_valid:
        st.caption("Amount column: Amount")
        return "Amount"
    chosen = columns[scored_index]
    if _valid_amount_cells(table, chosen) >= min_valid:
        st.caption(f"Amount column: {chosen}")
        return chosen
    keyword_index = _guess_index(columns, ("amount", "amt", "total"))
    default_index = keyword_index if keyword_index > 0 or "amount" in columns[keyword_index].lower() else scored_index
    return st.selectbox("Amount column", columns, index=default_index)


def _score_amount_columns(table: pd.DataFrame, columns: list[str]) -> int:
    best_index = 0
    best_score = -1
    sample = table.head(800)
    for index, column in enumerate(columns):
        score = 0
        large_ids = 0
        for raw in sample[column].tolist():
            _amount, paise, error = parse_money(raw)
            if error is not None or paise is None or paise <= 0:
                continue
            if paise > 100_000_000:
                large_ids += 1
                continue
            if paise <= 50_000_000:
                score += 2
            else:
                score += 1
        score -= large_ids
        if score > best_score:
            best_score = score
            best_index = index
    return best_index


def _find_kno_column(table: pd.DataFrame, columns: list[str], amount_column: str) -> str | None:
    for column in columns:
        if column == amount_column:
            continue
        lowered = column.lower().strip()
        if lowered in {"kno", "k no", "k.no", "k number", "consumer no", "account no"} or "kno" in lowered:
            return column

    def _label_column(name: str) -> bool:
        lowered = name.lower()
        return "description" in lowered or lowered in {"desc", "group", "name", "party"}

    others = [column for column in columns if column != amount_column and not _label_column(column)]
    if not others:
        return None
    if len(others) == 1:
        return others[0]
    return max(others, key=lambda column: table[column].nunique(dropna=False))


def _optional_column(columns: list[str], keywords: tuple[str, ...], amount_column: str) -> str | None:
    index = _guess_index(columns, keywords)
    if keywords[0] not in columns[index].lower() and not any(word in columns[index].lower() for word in keywords):
        return None
    if columns[index] == amount_column:
        return None
    return columns[index]


def _guess_index(columns: list[str], keywords: tuple[str, ...]) -> int:
    lowered = [column.lower() for column in columns]
    for keyword in keywords:
        for index, name in enumerate(lowered):
            if keyword in name:
                return index
    return 0


def _optional_index(columns: list[str], keywords: tuple[str, ...]) -> int:
    lowered = [column.lower() for column in columns]
    for keyword in keywords:
        for index, name in enumerate(lowered):
            if keyword in name:
                return index + 1
    return 0


if __name__ == "__main__":
    main()

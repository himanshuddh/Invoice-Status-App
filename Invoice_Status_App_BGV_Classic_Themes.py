# =============================================================================
# INVOICE STATUS APPLICATION
# Complete Streamlit application for TA and Orix invoice workbooks.
# =============================================================================

# %% 01. IMPORTS AND CONFIGURATION
import io
import re
from typing import Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st

APP_TITLE = "Invoice Status"
MAX_ROWS = 5000
st.set_page_config(page_title=APP_TITLE, page_icon="🧾", layout="wide")

# %% 02. THEME AND CUSTOM STYLING
# Theme selector: BGV Classic (default), Modern Dark, and Clean Light.
THEME_OPTIONS = ["BGV Classic", "Modern Dark", "Clean Light"]

if "theme" not in st.session_state:
    st.session_state.theme = "BGV Classic"

st.sidebar.title("🧾 Invoice Status")
st.sidebar.caption("HR Operations Portal")

with st.sidebar.popover("🎨 Theme", use_container_width=True):
    theme = st.selectbox(
        "Choose appearance",
        THEME_OPTIONS,
        index=THEME_OPTIONS.index(st.session_state.theme)
        if st.session_state.theme in THEME_OPTIONS else 0,
        key="theme_selector",
        help="Choose the visual style of the Invoice Status portal.",
    )
st.session_state.theme = theme

# Adjustable content width.
page_width = st.sidebar.slider(
    "Page Width (pixels)",
    min_value=1000,
    max_value=1900,
    value=1500,
    step=50,
    help="Adjust the maximum width of the main application content.",
)

if theme == "BGV Classic":
    page_bg = "#F4EEDC"
    panel_bg = "#F7F1E2"
    card_bg = "#FFFDF7"
    text_color = "#172B50"
    muted_color = "#65718A"
    border_color = "#D8C99D"
    input_bg = "#FFFDF7"
    accent = "#18366F"
    hover_accent = "#254B91"
    header_bg = "#172B55"
    gold = "#D7B85C"
elif theme == "Modern Dark":
    page_bg = "#0B1120"
    panel_bg = "#111C32"
    card_bg = "#17243B"
    text_color = "#F1F5F9"
    muted_color = "#94A3B8"
    border_color = "#263852"
    input_bg = "#111C32"
    accent = "#2563EB"
    hover_accent = "#1D4ED8"
    header_bg = "#111C32"
    gold = "#3B82F6"
else:
    page_bg = "#F5F8FC"
    panel_bg = "#FFFFFF"
    card_bg = "#FFFFFF"
    text_color = "#172033"
    muted_color = "#64748B"
    border_color = "#DCE4EF"
    input_bg = "#FFFFFF"
    accent = "#2457A6"
    hover_accent = "#173F80"
    header_bg = "#EAF1FA"
    gold = "#9CB7DD"

st.markdown(
    f"""
    <style>
    .stApp {{
        background: {page_bg};
        color: {text_color};
    }}
    [data-testid="stSidebar"] {{
        background: {panel_bg};
        border-right: 2px solid {border_color};
    }}
    [data-testid="stHeader"] {{
        background: transparent;
    }}
    .block-container {{
        max-width: {page_width}px;
        padding-top: 1.25rem;
        padding-bottom: 2rem;
        padding-left: 1.6rem;
        padding-right: 1.6rem;
    }}
    h1, h2, h3, h4, h5, p, label, span {{
        color: {text_color};
    }}
    [data-testid="stCaptionContainer"] p {{
        color: {muted_color};
    }}
    [data-testid="stMetric"] {{
        background: {card_bg};
        border: 1px solid {border_color};
        border-top: 3px solid {gold};
        padding: 15px;
        border-radius: 10px;
    }}
    [data-testid="stDataFrame"],
    [data-testid="stTable"] {{
        border: 1px solid {border_color};
        border-radius: 9px;
        overflow: hidden;
    }}
    div[data-baseweb="select"] > div,
    div[data-baseweb="input"] > div,
    div[data-baseweb="textarea"] > div {{
        background: {input_bg};
        border: 1px solid {border_color};
        border-radius: 8px;
        color: {text_color};
    }}
    div[data-baseweb="select"] * {{
        color: {text_color};
    }}
    div.stButton > button,
    div.stDownloadButton > button,
    div.stFormSubmitButton > button {{
        background: {accent};
        color: #FFFFFF !important;
        border: 1px solid {gold};
        border-radius: 8px;
        font-weight: 650;
        padding: 0.48rem 1rem;
        box-shadow: 0 2px 5px rgba(20, 35, 65, 0.12);
        transition: all 0.15s ease-in-out;
    }}
    div.stButton > button:hover,
    div.stDownloadButton > button:hover,
    div.stFormSubmitButton > button:hover {{
        background: {hover_accent};
        color: #FFFFFF !important;
        border-color: {gold};
        transform: translateY(-1px);
    }}
    [data-testid="stFileUploader"] {{
        background: {card_bg};
        border: 1px solid {border_color};
        border-radius: 10px;
        padding: 10px;
    }}
    [data-testid="stExpander"] {{
        background: {card_bg};
        border: 1px solid {border_color};
        border-radius: 9px;
    }}
    input, textarea {{
        color: {text_color} !important;
    }}
    hr {{
        border-color: {border_color};
    }}
    /* Keep form controls and labels readable in all three themes. */
    [data-testid="stWidgetLabel"] p {{
        color: {text_color} !important;
        font-weight: 600;
    }}
    </style>
    """,
    unsafe_allow_html=True,
)

# %% 03. WORKBOOK AND COLUMN CONFIGURATION
CATEGORY_CONFIG = {
    "ta": {
        "label": "TA Invoices",
        "sheet_pattern": r"(^|[^a-z])ta([^a-z]|$)|travel",
        "header_alias_groups": [
            ["seller", "sellername", "vendor"],
            ["invoicenumber", "invoiceno", "invoicenum"],
            ["invoicedate", "invdate", "dateofinvoice", "billdate"],
            ["totalamount", "totalamt", "totalinvoiceamount", "invoiceamount",
             "invoicevalue", "totalvalue", "amount", "total"],
            ["empcode", "employeecode", "empid"],
            ["empname", "employeename"],
            ["companyname", "company"],
            ["tenurecompleted", "tenuredays", "tenure"],
            ["employeestatus", "empstatus"],
            ["paymentstatus"],
        ],
        "link_aliases": ["invoicenumber", "invoiceno", "invoicenum"],
    },
    "orix": {
        "label": "Orix Invoices",
        "sheet_pattern": r"orix",
        "header_alias_groups": [
            ["company"], ["chargename", "charge"], ["username", "user"],
            ["invoicenumber", "invoiceno", "invoicenum"], ["invoicedate"],
            ["expensemonth"], ["billamount"], ["invoicestatus"],
            ["remarks", "remark"],
        ],
        "link_aliases": ["invoicenumber", "invoiceno", "invoicenum"],
    },
}

FILTER_ALIAS_GROUPS = [
    ["companyname", "company"],
    ["seller", "sellername", "vendor"],
    ["employeestatus", "empstatus"],
    ["paymentstatus"],
    ["invoicestatus"],
]

# %% 04. GENERAL DATA HELPERS
def normalize(value) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def make_unique_column_names(names: List[str]) -> List[str]:
    """Return unique, readable column labels without dropping any columns."""
    result = []
    used = set()
    counts = {}

    for position, value in enumerate(names, start=1):
        base = str(value).strip()
        if not base or base.lower() == "nan":
            base = f"Column {position}"

        if base not in used:
            candidate = base
            counts[base] = 1
        else:
            counts[base] = counts.get(base, 1) + 1
            candidate = f"{base}_{counts[base]}"
            while candidate in used:
                counts[base] += 1
                candidate = f"{base}_{counts[base]}"

        used.add(candidate)
        result.append(candidate)

    return result


def find_column(headers: List[str], aliases: List[str]) -> int:
    normalized_headers = [normalize(item) for item in headers]
    normalized_aliases = [normalize(item) for item in aliases]

    for alias in normalized_aliases:
        if alias in normalized_headers:
            return normalized_headers.index(alias)

    for alias in normalized_aliases:
        if len(alias) >= 4:
            for index, header in enumerate(normalized_headers):
                if alias in header:
                    return index
    return -1


def safe_number(value) -> float:
    text = re.sub(r"[^0-9.\-]", "", str(value))
    try:
        return float(text) if text else 0.0
    except ValueError:
        return 0.0


def match_sheets(sheet_names: List[str]) -> Dict[str, str]:
    """Match known TA/Orix worksheet names without assigning unrelated sheets."""
    mapping = {}
    used = set()
    for key, config in CATEGORY_CONFIG.items():
        for sheet_name in sheet_names:
            if sheet_name not in used and re.search(
                config["sheet_pattern"], sheet_name, re.IGNORECASE
            ):
                mapping[key] = sheet_name
                used.add(sheet_name)
                break
    return mapping


# %% 05. EXCEL WORKBOOK READING
def read_workbook(uploaded_file) -> Tuple[Dict[str, pd.DataFrame], bytes]:
    raw_bytes = uploaded_file.getvalue()
    filename = uploaded_file.name.lower()

    if filename.endswith(".csv"):
        sheets = {
            "CSV Data": pd.read_csv(io.BytesIO(raw_bytes), dtype=str).fillna("")
        }
    else:
        excel_file = pd.ExcelFile(io.BytesIO(raw_bytes))
        sheets = {
            sheet: pd.read_excel(
                excel_file, sheet_name=sheet, dtype=str
            ).fillna("")
            for sheet in excel_file.sheet_names
        }
    return sheets, raw_bytes


# %% 06. PREPARE CATEGORY DATA
def prepare_category(key: str, source: pd.DataFrame, sheet_name: str) -> dict:
    config = CATEGORY_CONFIG[key]
    frame = source.copy().fillna("")
    # Make source labels unique before any column-based processing.
    frame.columns = make_unique_column_names(list(frame.columns))

    if frame.empty:
        headers = list(frame.columns)
        return {
            "key": key, "sheet": sheet_name, "data": frame,
            "headers": headers, "display_columns": headers,
            "filter_columns": [], "editable_columns": [],
            "link_column": headers[0] if headers else None,
        }

    # Detect the actual header row within the first ten rows.
    best_row = 0
    best_score = -1
    for row_index in range(min(10, len(frame))):
        possible_headers = [str(value) for value in frame.iloc[row_index].tolist()]
        score = sum(
            find_column(possible_headers, aliases) >= 0
            for aliases in config["header_alias_groups"]
        )
        if score > best_score:
            best_score = score
            best_row = row_index

    raw_headers = []
    for index, value in enumerate(frame.iloc[best_row].tolist()):
        text = str(value).strip()
        raw_headers.append(
            text if text and text.lower() != "nan" else f"Column {index + 1}"
        )

    # Excel files sometimes repeat header labels. Keep every column, but
    # rename repeated labels as Name_2, Name_3, etc. before assigning them.
    new_headers = make_unique_column_names(raw_headers)

    frame = frame.iloc[best_row + 1:].copy()
    frame.columns = new_headers
    frame = frame.reset_index(drop=True).fillna("")
    frame = frame.astype(str)

    # Add commonly used optional fields if they are absent.
    optional_fields = (
        ["Paid on Date", "Transaction Number", "Remarks"]
        if key == "ta" else ["Paid on", "Transaction Number"]
    )
    for optional in optional_fields:
        if find_column(list(frame.columns), [optional]) < 0:
            frame[optional] = ""

    headers = list(frame.columns)
    display_columns = headers[:]  # Show every source column in the data table.

    filter_columns = []
    for aliases in FILTER_ALIAS_GROUPS:
        index = find_column(headers, aliases)
        if index >= 0 and headers[index] not in filter_columns:
            filter_columns.append(headers[index])

    editable_columns = []
    if key == "ta":
        for aliases in [["paymentstatus"], ["employeestatus", "empstatus"]]:
            index = find_column(headers, aliases)
            if index >= 0:
                editable_columns.append(headers[index])

    link_index = find_column(headers, config["link_aliases"])
    link_column = headers[link_index] if link_index >= 0 else (
        headers[0] if headers else None
    )

    return {
        "key": key,
        "sheet": sheet_name,
        "data": frame,
        "headers": headers,
        "display_columns": display_columns,
        "filter_columns": filter_columns,
        "editable_columns": editable_columns,
        "link_column": link_column,
    }


# %% 07. SESSION STATE
def initialize_state():
    defaults = {
        "workbook": {},
        "filename": "",
        "categories": {},
        "active_page": "ta",
        "search_text": "",
        "search_column": "All Columns",
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


initialize_state()

# %% 08. EXCEL UPLOAD
st.sidebar.divider()
uploaded_file = st.sidebar.file_uploader(
    "Upload Excel invoice file",
    type=["xlsx", "xlsm", "xls", "csv"],
)

if uploaded_file is not None and uploaded_file.name != st.session_state.filename:
    try:
        all_sheets, _ = read_workbook(uploaded_file)
        sheet_mapping = match_sheets(list(all_sheets.keys()))
        new_categories = {}

        for category_key, sheet_name in sheet_mapping.items():
            new_categories[category_key] = prepare_category(
                category_key, all_sheets[sheet_name], sheet_name
            )

        if not new_categories and len(all_sheets) == 1:
            only_sheet = next(iter(all_sheets))
            st.warning(
                f"No TA/Orix sheet name was detected. "
                f"Available worksheet: {only_sheet}"
            )
        else:
            st.session_state.workbook = all_sheets
            st.session_state.categories = new_categories
            st.session_state.filename = uploaded_file.name
            st.session_state.active_page = next(iter(new_categories), "ta")
            st.sidebar.success("Workbook loaded successfully.")
            st.rerun()
    except Exception as exc:
        st.sidebar.error(f"Could not read workbook: {exc}")

if st.session_state.categories:
    st.sidebar.success("Excel workbook is ready.")
    st.sidebar.caption(f"File: {st.session_state.filename}")
else:
    st.sidebar.info("Upload your Excel workbook to begin.")

# %% 09. SEARCH AND FILTER LOGIC
def apply_search_and_filters(
    category: dict, search_text: str, search_column: str, filter_values: dict
) -> pd.DataFrame:
    data = category["data"].copy()
    headers = category["headers"]

    query = str(search_text).strip().lower()
    if query:
        columns = headers if search_column == "All Columns" else [search_column]
        mask = pd.Series(False, index=data.index)
        for column in columns:
            if column in data.columns:
                mask |= data[column].astype(str).str.lower().str.contains(
                    re.escape(query), na=False
                )
        data = data[mask]

    for column, chosen_value in filter_values.items():
        if chosen_value != "All" and column in data.columns:
            data = data[data[column].astype(str) == chosen_value]
    return data


# %% 10. INVOICE DETAIL AND UPDATE FORM
def invoice_details(category: dict, row_index: int):
    data = category["data"]
    if row_index not in data.index:
        return

    row = data.loc[row_index]
    invoice_label = str(row.get(category["link_column"], row_index))

    with st.expander(f"Invoice Details — {invoice_label}", expanded=True):
        with st.form(f"edit_invoice_{category['key']}_{row_index}"):
            updated_values = {}

            for column in category["headers"]:
                current_value = str(row.get(column, ""))
                if column in category["editable_columns"]:
                    if normalize(column) == "paymentstatus":
                        choices = [
                            "Upload Pending", "Uploaded", "Under Approval",
                            "Credit Note Adjusted", "Credit Note Received",
                        ]
                    else:
                        choices = ["Replacement", "Tenure Completed"]

                    existing_values = category["data"][column].astype(str).tolist()
                    options = [""] + sorted(
                        set(choices + existing_values) - {""}, key=str.lower
                    )
                    if current_value not in options:
                        options.insert(1, current_value)
                    updated_values[column] = st.selectbox(
                        column,
                        options,
                        index=options.index(current_value) if current_value in options else 0,
                    )
                else:
                    updated_values[column] = st.text_input(
                        column, value=current_value
                    )

            submitted = st.form_submit_button("Save Invoice Changes", type="primary")

        if submitted:
            for column, value in updated_values.items():
                category["data"].at[row_index, column] = value
            st.session_state.categories[category["key"]] = category
            st.success("Invoice updated. Download the workbook to retain your changes.")
            st.rerun()


# %% 11. ADD TA CANDIDATE
def add_candidate(category: dict):
    headers = category["headers"]

    field_definitions = [
        (["seller", "sellername", "vendor"], "Seller"),
        (["invoicenumber", "invoiceno", "invoicenum"], "Invoice No"),
        (["totalamount", "totalamt", "invoiceamount", "amount", "total"], "Total Amount"),
        (["paymentstatus"], "Payment Status"),
        (["empcode", "employeecode", "empid"], "Emp-Code"),
        (["empname", "employeename"], "Emp-Name"),
        (["employeestatus", "empstatus"], "Employee Status"),
        (["remarks", "remark"], "Remarks"),
    ]

    with st.form("add_ta_candidate_form", clear_on_submit=True):
        values = {}
        for aliases, label in field_definitions:
            index = find_column(headers, aliases)
            if index < 0:
                continue

            column = headers[index]
            if label == "Payment Status":
                options = [
                    "", "Upload Pending", "Uploaded", "Under Approval",
                    "Credit Note Adjusted", "Credit Note Received",
                ]
                values[column] = st.selectbox(label, options)
            elif label == "Employee Status":
                values[column] = st.selectbox(
                    label, ["", "Replacement", "Tenure Completed"]
                )
            else:
                values[column] = st.text_input(label)

        submitted = st.form_submit_button("Add Candidate", type="primary")

    if submitted:
        seller_index = find_column(headers, ["seller", "sellername", "vendor"])
        invoice_index = find_column(headers, ["invoicenumber", "invoiceno", "invoicenum"])
        employee_index = find_column(headers, ["empname", "employeename"])

        required_columns = [
            headers[index] for index in
            [seller_index, invoice_index, employee_index] if index >= 0
        ]
        missing_required = [
            column for column in required_columns if not str(values.get(column, "")).strip()
        ]

        if len(required_columns) < 3 or missing_required:
            st.error("Seller, Invoice No and Emp-Name are required.")
        else:
            new_row = {column: "" for column in headers}
            new_row.update(values)
            category["data"] = pd.concat(
                [category["data"], pd.DataFrame([new_row])],
                ignore_index=True,
            ).fillna("")
            st.session_state.categories["ta"] = category
            st.success("Candidate added. Download the updated workbook to keep it.")
            st.rerun()


# %% 12. TA SUMMARY
def tenure_status(row: pd.Series, headers: List[str]) -> str:
    tenure_index = find_column(headers, ["tenurecompleted", "tenuredays", "tenure"])
    status_index = find_column(headers, ["employeestatus", "empstatus"])

    tenure_text = str(row.iloc[tenure_index]) if tenure_index >= 0 else ""
    if re.search(r"\d", tenure_text):
        days = safe_number(tenure_text)
        if re.search(r"month|\bmo\b", tenure_text, re.I):
            days *= 30
        elif re.search(r"year|\byr\b", tenure_text, re.I):
            days *= 365
        return "Tenure Completed" if days >= 90 else "Replacement"

    status_text = str(row.iloc[status_index]).lower() if status_index >= 0 else ""
    if "replac" in status_text:
        return "Replacement"
    if "tenure" in status_text:
        return "Tenure Completed"
    return "No Tenure Data"


def show_ta_summary(category: dict):
    data = category["data"]
    headers = category["headers"]

    seller_index = find_column(headers, ["seller", "sellername", "vendor"])
    invoice_index = find_column(headers, ["invoicenumber", "invoiceno", "invoicenum"])
    amount_index = find_column(headers, ["totalamount", "totalamt", "invoiceamount", "amount", "total"])
    employee_code_index = find_column(headers, ["empcode", "employeecode", "empid"])
    employee_name_index = find_column(headers, ["empname", "employeename"])

    if seller_index < 0:
        st.warning("TA summary requires a Seller column.")
        return

    seller_column = headers[seller_index]
    summary_rows = []

    for seller, group in data.groupby(seller_column, dropna=False):
        invoice_count = (
            group.iloc[:, invoice_index].replace("", pd.NA).nunique()
            if invoice_index >= 0 else 0
        )
        total_amount = (
            group.iloc[:, amount_index].map(safe_number).sum()
            if amount_index >= 0 else 0
        )

        if employee_code_index >= 0 and employee_name_index >= 0:
            employee_count = group[
                (group.iloc[:, employee_code_index] != "") |
                (group.iloc[:, employee_name_index] != "")
            ].shape[0]
        else:
            employee_count = 0

        statuses = group.apply(
            lambda record: tenure_status(record, headers), axis=1
        ).value_counts()

        summary_rows.append({
            "Seller": seller or "(blank)",
            "Invoices": invoice_count,
            "Invoice Amount": total_amount,
            "Employees": employee_count,
            "Tenure Completed": statuses.get("Tenure Completed", 0),
            "Replacement": statuses.get("Replacement", 0),
            "No Tenure Data": statuses.get("No Tenure Data", 0),
        })

    summary = pd.DataFrame(summary_rows)
    if summary.empty:
        st.info("No TA invoice records available.")
        return

    summary = summary.sort_values("Seller", key=lambda values: values.str.lower())
    metric_columns = st.columns(5)
    metric_columns[0].metric("Sellers", len(summary))
    metric_columns[1].metric("Invoices", int(summary["Invoices"].sum()))
    metric_columns[2].metric("Employees", int(summary["Employees"].sum()))
    metric_columns[3].metric("Tenure Completed", int(summary["Tenure Completed"].sum()))
    metric_columns[4].metric("Replacement", int(summary["Replacement"].sum()))
    st.dataframe(summary, use_container_width=True, hide_index=True)


# %% 13. ORIX MONTHLY SUMMARY
def parse_expense_month(value) -> Optional[pd.Timestamp]:
    parsed = pd.to_datetime(str(value), errors="coerce", dayfirst=True)
    if pd.isna(parsed):
        return None
    return pd.Timestamp(parsed.year, parsed.month, 1)


def show_orix_summary(category: dict):
    data = category["data"].copy()
    headers = category["headers"]

    user_index = find_column(headers, ["username", "user"])
    month_index = find_column(headers, ["expensemonth"])
    amount_index = find_column(headers, ["billamount", "amount"])
    company_index = find_column(headers, ["company"])

    if min(user_index, month_index, amount_index) < 0:
        st.warning("Orix summary requires User Name, Expense Month and Bill Amount columns.")
        return

    if company_index >= 0:
        companies = sorted(
            [value for value in data.iloc[:, company_index].astype(str).unique() if value],
            key=str.lower,
        )
        if companies:
            selected_company = st.selectbox(
                "Company", ["All Companies"] + companies, key="orix_summary_company"
            )
            if selected_company != "All Companies":
                data = data[data.iloc[:, company_index].astype(str) == selected_company]

    data["_User"] = data.iloc[:, user_index].replace("", "(blank)")
    data["_Month"] = data.iloc[:, month_index].map(parse_expense_month)
    data["_Amount"] = data.iloc[:, amount_index].map(safe_number)
    data = data.dropna(subset=["_Month"])

    if data.empty:
        st.info("No Orix invoices found for this selection.")
        return

    pivot = pd.pivot_table(
        data,
        index="_User",
        columns="_Month",
        values="_Amount",
        aggfunc="sum",
        fill_value=0,
        margins=True,
        margins_name="Grand Total",
    )
    pivot.columns = [
        column.strftime("%b-%y") if isinstance(column, pd.Timestamp) else column
        for column in pivot.columns
    ]
    st.dataframe(
        pivot.reset_index().rename(columns={"_User": "User Name"}),
        use_container_width=True,
    )


# %% 14. REBUILD EXCEL WORKBOOK FOR DOWNLOAD
def build_excel_download() -> bytes:
    output = io.BytesIO()
    original_sheets = st.session_state.workbook or {}
    categories = st.session_state.categories or {}

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        written_sheets = set()

        for sheet_name, original_data in original_sheets.items():
            replacement = next(
                (
                    category["data"]
                    for category in categories.values()
                    if category["sheet"] == sheet_name
                ),
                original_data,
            )
            replacement.to_excel(
                writer, sheet_name=str(sheet_name)[:31], index=False
            )
            written_sheets.add(sheet_name)

        for category in categories.values():
            if category["sheet"] not in written_sheets:
                category["data"].to_excel(
                    writer, sheet_name=category["sheet"][:31], index=False
                )

    return output.getvalue()


# %% 15. MAIN PAGE AND SINGLE-ROW FILTER CONTROLS
st.title("Invoice Status")
st.caption("HR Operations Portal · Invoice Tracking and Management")

if not st.session_state.categories:
    st.info("Upload your Excel invoice workbook from the left sidebar to get started.")
else:
    page_options = {}
    if "ta" in st.session_state.categories:
        page_options["TA Invoices"] = "ta"
        page_options["TA Summary"] = "tasum"
    if "orix" in st.session_state.categories:
        page_options["Orix Invoices"] = "orix"
        page_options["Orix Summary"] = "orixsum"

    reverse_options = {value: label for label, value in page_options.items()}
    if st.session_state.active_page not in reverse_options:
        st.session_state.active_page = next(iter(page_options.values()))

    # Put Page, Search, Search In and available filters in one horizontal row.
    max_filter_count = max(
        (len(item["filter_columns"]) for item in st.session_state.categories.values()),
        default=0,
    )
    top_widths = [1.35, 2.0, 1.6] + [1.35] * max_filter_count
    top_controls = st.columns(top_widths)

    with top_controls[0]:
        selected_page_label = st.selectbox(
            "Page",
            list(page_options.keys()),
            index=list(page_options.values()).index(st.session_state.active_page),
            key="main_page_selector",
        )

    active_page = page_options[selected_page_label]
    st.session_state.active_page = active_page

    if active_page in st.session_state.categories:
        category = st.session_state.categories[active_page]
        filter_columns = category["filter_columns"]

        with top_controls[1]:
            st.text_input(
                "Search",
                key="search_text",
                placeholder="Search invoices...",
            )

        search_options = ["All Columns"] + category["headers"]
        current_search = st.session_state.search_column
        if current_search not in search_options:
            current_search = "All Columns"
            st.session_state.search_column = current_search

        with top_controls[2]:
            selected_search_column = st.selectbox(
                "Search In",
                search_options,
                index=search_options.index(current_search),
                key="search_column_selector",
            )
            st.session_state.search_column = selected_search_column

        chosen_filters = {}
        for index, column in enumerate(filter_columns):
            with top_controls[index + 3]:
                options = sorted(
                    [
                        value for value in category["data"][column]
                        .astype(str).unique() if value.strip()
                    ],
                    key=str.lower,
                )
                chosen_filters[column] = st.selectbox(
                    column,
                    ["All"] + options,
                    key=f"top_filter_{active_page}_{normalize(column)}",
                )

        st.subheader(CATEGORY_CONFIG[active_page]["label"])
        st.caption(
            f"Source worksheet: {category['sheet']} · "
            f"{len(category['data'])} records"
        )

        filtered_data = apply_search_and_filters(
            category,
            st.session_state.search_text,
            st.session_state.search_column,
            chosen_filters,
        )

        st.write(
            f"**{len(filtered_data)} records found.** "
            "Select a record below to view or update its details."
        )

        if active_page == "ta":
            with st.expander("＋ Add Candidate", expanded=False):
                add_candidate(category)

        if not filtered_data.empty:
            # Select only existing, uniquely named columns for Streamlit/Arrow.
            visible_columns = [
                column for column in category["display_columns"]
                if column in filtered_data.columns
            ]
            table_data = filtered_data.loc[:, visible_columns].copy()
            table_data.columns = make_unique_column_names(list(table_data.columns))
            st.dataframe(
                table_data.head(MAX_ROWS),
                use_container_width=True,
                hide_index=True,
                height=480,
            )

            row_options = list(filtered_data.index)
            selected_row = st.selectbox(
                "Open Invoice Details",
                row_options,
                format_func=lambda row_id: str(
                    filtered_data.loc[row_id, category["link_column"]]
                ) if category["link_column"] else str(row_id),
                key=f"selected_invoice_{active_page}",
            )
            invoice_details(category, int(selected_row))
        else:
            st.info("No invoice records match the selected search and filters.")

    elif active_page == "tasum" and "ta" in st.session_state.categories:
        st.subheader("TA Invoice Summary")
        show_ta_summary(st.session_state.categories["ta"])

    elif active_page == "orixsum" and "orix" in st.session_state.categories:
        st.subheader("Orix Monthly Summary")
        show_orix_summary(st.session_state.categories["orix"])


# %% 16. DOWNLOAD UPDATED WORKBOOK
if st.session_state.categories:
    st.divider()
    st.subheader("Save Updated Workbook")
    st.caption(
        "Download the updated Excel workbook after adding or editing records. "
        "The uploaded original file is not overwritten."
    )
    try:
        excel_bytes = build_excel_download()
        original_name = st.session_state.filename or "Invoice_Status.xlsx"
        base_name = re.sub(r"\.[^.]+$", "", original_name)
        st.download_button(
            "⬇ Download Updated Excel",
            data=excel_bytes,
            file_name=f"{base_name}_updated.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    except Exception as exc:
        st.error(f"Could not prepare the Excel download: {exc}")


# %% 17. FOOTER
st.sidebar.divider()
st.sidebar.caption("Invoice Status · Python / Streamlit")
st.sidebar.caption("Download your updated workbook before ending the session.")


# =============================================================================
# INVOICE STATUS APPLICATION
# Python + Streamlit application for TA and Orix invoice management.
# =============================================================================


# %% 01. IMPORTS AND CONFIGURATION
# Purpose: Import libraries and configure the Streamlit application.

import io
import re
from typing import Dict, List, Optional

import pandas as pd
import streamlit as st


APP_TITLE = "Invoice Status"
MAX_ROWS = 5000

EXPECTED_SHEETS = {
    "ta": "TA Invoices",
    "orix": "Orix Invoices",
}

st.set_page_config(
    page_title=APP_TITLE,
    page_icon="🧾",
    layout="wide"
)


# %% 02. APPLICATION STYLING
# Purpose: Apply a clean white theme and improve table readability.

st.markdown("""
<style>
.stApp {
    background-color: #f7f9fc;
    color: #172033;
}
[data-testid="stSidebar"] {
    background-color: #ffffff;
    border-right: 1px solid #e5eaf1;
}
.block-container {
    padding-top: 1.5rem;
    padding-bottom: 2rem;
}
[data-testid="stMetric"] {
    background: #ffffff;
    border: 1px solid #e1e7ef;
    padding: 12px;
    border-radius: 10px;
}
[data-testid="stDataFrame"] {
    border: 1px solid #e1e7ef;
    border-radius: 8px;
}
div.stButton > button,
div.stDownloadButton > button,
div.stFormSubmitButton > button {
    border-radius: 8px;
}
h1, h2, h3 {
    color: #172b4d;
}
</style>
""", unsafe_allow_html=True)


# %% 03. COLUMN ALIASES AND CATEGORY SETTINGS
# Purpose: Identify important columns even when Excel headers have variations.

TA_COLUMN_ALIASES = [
    ["seller", "sellername", "vendor"],
    ["invoiceno", "invoicenumber", "invoicenum"],
    ["monthofexpense", "expensemonth"],
    ["invoicedate", "invdate", "dateofinvoice"],
    ["totalamt", "totalamount", "invoiceamount", "totalinvoiceamount"],
    ["paymentstatus"],
    ["empcode", "employeecode", "empid"],
    ["empname", "employeename"],
    ["companyname", "company"],
    ["joiningdate", "dateofjoining"],
    ["leavingdate", "dateofleaving"],
    ["tenurecompleted", "tenuredays", "tenure"],
    ["employeestatus", "empstatus"],
    ["adjustedagainst"],
    ["remarks", "remark"],
    ["paidondate", "paiddate"],
    ["transactionnumber", "transactionno", "utrnumber"],
]

TA_EDITABLE_ALIASES = [
    ["paymentstatus"],
    ["employeestatus"],
    ["remarks"],
]

FILTER_ALIASES = [
    ["companyname", "company"],
    ["seller", "sellername", "vendor"],
    ["employeestatus", "empstatus"],
    ["paymentstatus"],
]


# %% 04. GENERAL HELPER FUNCTIONS
# Purpose: Normalize headers, find columns and safely convert numeric values.

def normalize(value) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value).lower().strip())


def find_column(headers: List[str], aliases: List[str]) -> int:
    normalized = [normalize(h) for h in headers]

    for alias in aliases:
        key = normalize(alias)
        if key in normalized:
            return normalized.index(key)

    for alias in aliases:
        key = normalize(alias)
        if len(key) >= 4:
            for index, header in enumerate(normalized):
                if key in header:
                    return index

    return -1


def safe_number(value) -> float:
    text = re.sub(r"[^0-9.\-]", "", str(value))
    try:
        return float(text) if text else 0.0
    except ValueError:
        return 0.0


def unique_headers(values) -> List[str]:
    """Create non-empty, unique column names."""
    result = []
    used = {}

    for index, value in enumerate(values):
        name = str(value).strip()

        if not name or name.lower() == "nan":
            name = f"Column {index + 1}"

        if name in used:
            used[name] += 1
            name = f"{name}_{used[name]}"
        else:
            used[name] = 1

        result.append(name)

    return result


# %% 05. HEADER ROW DETECTION
# Purpose: Detect the actual header row in an Excel worksheet.

def detect_header_row(raw_df: pd.DataFrame, category: str) -> int:
    if raw_df.empty:
        return 0

    best_row = 0
    best_score = -1

    aliases = (
        TA_COLUMN_ALIASES
        if category == "ta"
        else [
            ["company"],
            ["username", "user"],
            ["invoiceno", "invoicenumber"],
            ["invoicedate"],
            ["expensemonth"],
            ["billamount"],
            ["invoicestatus"],
        ]
    )

    for row_index in range(min(15, len(raw_df))):
        values = [
            normalize(value)
            for value in raw_df.iloc[row_index].tolist()
        ]

        score = 0
        for group in aliases:
            if find_column(values, group) >= 0:
                score += 1

        non_empty = sum(1 for value in values if value)
        score += min(non_empty, 5) * 0.1

        if score > best_score:
            best_score = score
            best_row = row_index

    return best_row


# %% 06. EXCEL WORKBOOK READING
# Purpose: Read both expected worksheets without assuming their header position.

def read_workbook(uploaded_file):
    raw_bytes = uploaded_file.getvalue()

    excel = pd.ExcelFile(io.BytesIO(raw_bytes))
    available_sheets = excel.sheet_names

    missing = [
        sheet for sheet in EXPECTED_SHEETS.values()
        if sheet not in available_sheets
    ]

    if missing:
        raise ValueError(
            "Required worksheet(s) not found: "
            + ", ".join(missing)
            + ". Please check the exact Excel sheet names."
        )

    categories = {}
    original_sheets = {}

    for key, sheet_name in EXPECTED_SHEETS.items():
        raw_df = pd.read_excel(
            excel,
            sheet_name=sheet_name,
            header=None,
            dtype=str
        ).fillna("")

        original_sheets[sheet_name] = raw_df

        if raw_df.empty:
            categories[key] = {
                "key": key,
                "sheet": sheet_name,
                "data": pd.DataFrame(),
                "headers": [],
                "display_columns": [],
                "editable_columns": [],
                "filter_columns": [],
                "link_column": None,
            }
            continue

        header_row = detect_header_row(raw_df, key)

        headers = unique_headers(raw_df.iloc[header_row].tolist())

        data = raw_df.iloc[header_row + 1:].copy()
        data.columns = headers
        data = data.reset_index(drop=True)

        # Remove completely empty records.
        data = data.replace("nan", "").fillna("")
        data = data[
            data.astype(str).apply(
                lambda row: any(value.strip() for value in row),
                axis=1
            )
        ].reset_index(drop=True)

        categories[key] = prepare_category(
            key,
            data,
            sheet_name
        )

    return categories, original_sheets, raw_bytes


# %% 07. CATEGORY DATA PREPARATION
# Purpose: Keep every Excel column visible and identify editable/filter columns.

def prepare_category(
    key: str,
    data: pd.DataFrame,
    sheet_name: str
) -> dict:

    headers = list(data.columns)

    editable_columns = []
    filter_columns = []

    if key == "ta":
        for aliases in TA_EDITABLE_ALIASES:
            index = find_column(headers, aliases)
            if index >= 0:
                editable_columns.append(headers[index])

    for aliases in FILTER_ALIASES:
        index = find_column(headers, aliases)
        if index >= 0:
            filter_columns.append(headers[index])

    link_index = find_column(
        headers,
        ["invoiceno", "invoicenumber", "invoicenum"]
    )

    if link_index < 0:
        link_index = 0 if headers else -1

    link_column = headers[link_index] if link_index >= 0 else None

    # Display every column, not just a selected subset.
    display_columns = headers.copy()

    return {
        "key": key,
        "sheet": sheet_name,
        "data": data.copy(),
        "headers": headers,
        "display_columns": display_columns,
        "editable_columns": editable_columns,
        "filter_columns": filter_columns,
        "link_column": link_column,
    }


# %% 08. SESSION STATE INITIALIZATION
# Purpose: Preserve uploaded data and edits during Streamlit reruns.

def initialize_state():
    defaults = {
        "categories": {},
        "original_sheets": {},
        "raw_excel": None,
        "filename": "",
        "active_category": "ta",
        "search_text": "",
    }

    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


initialize_state()


# %% 09. SIDEBAR AND EXCEL UPLOAD
# Purpose: Upload the workbook and navigate between the two invoice sheets.

st.sidebar.title("Invoice Status")
st.sidebar.caption("HR Operations Portal")

upload = st.sidebar.file_uploader(
    "Upload Excel invoice file",
    type=["xlsx", "xlsm", "xls"]
)

if upload is not None and upload.name != st.session_state.filename:
    try:
        categories, original_sheets, raw_bytes = read_workbook(upload)

        st.session_state.categories = categories
        st.session_state.original_sheets = original_sheets
        st.session_state.raw_excel = raw_bytes
        st.session_state.filename = upload.name
        st.session_state.search_text = ""

        st.success(f"Successfully loaded: {upload.name}")

    except Exception as exc:
        st.error(f"Unable to load Excel file: {exc}")


st.sidebar.divider()

if st.session_state.categories:
    navigation = {
        "TA Invoices": "ta",
        "Orix Invoices": "orix",
    }

    selected_label = st.sidebar.radio(
        "Invoice Type",
        list(navigation.keys()),
        index=0 if st.session_state.active_category == "ta" else 1
    )

    st.session_state.active_category = navigation[selected_label]


# %% 10. SEARCH AND FILTER FUNCTIONS
# Purpose: Search all columns or a selected column and apply filters.

def get_filtered_data(category: dict) -> pd.DataFrame:
    data = category["data"].copy()
    headers = category["headers"]

    query = st.session_state.get("search_text", "").strip()

    search_column = st.session_state.get(
        f"search_column_{category['key']}",
        "All Columns"
    )

    if query:
        columns = (
            headers
            if search_column == "All Columns"
            else [search_column]
        )

        mask = pd.Series(False, index=data.index)

        for col in columns:
            mask |= data[col].astype(str).str.contains(
                re.escape(query),
                case=False,
                na=False
            )

        data = data[mask]

    for col in category["filter_columns"]:
        options = sorted(
            [
                value for value in data[col].astype(str).unique()
                if value.strip()
            ],
            key=str.lower
        )

        chosen = st.selectbox(
            f"Filter: {col}",
            ["All"] + options,
            key=f"filter_{category['key']}_{normalize(col)}"
        )

        if chosen != "All":
            data = data[data[col].astype(str) == chosen]

    return data


# %% 11. INVOICE DETAILS AND UPDATE
# Purpose: View complete invoice information and update selected TA fields.

def invoice_details(category: dict, row_index: int):
    data = category["data"]

    if row_index not in data.index:
        return

    row = data.loc[row_index]

    title = (
        str(row.get(category["link_column"], "Invoice Details"))
        if category["link_column"]
        else "Invoice Details"
    )

    with st.expander(
        f"Invoice Details — {title}",
        expanded=True
    ):
        with st.form(
            f"edit_{category['key']}_{row_index}"
        ):
            updated = {}

            for col in category["headers"]:
                current = str(row.get(col, ""))

                if col in category["editable_columns"]:
                    if normalize(col) == "paymentstatus":
                        choices = [
                            "",
                            "Upload Pending",
                            "Uploaded",
                            "Under Approval",
                            "Credit Note Adjusted",
                            "Credit Note Received",
                            "Paid",
                        ]
                    elif normalize(col) == "employeestatus":
                        choices = [
                            "",
                            "Replacement",
                            "Tenure Completed",
                        ]
                    else:
                        choices = ["", current]

                    if current and current not in choices:
                        choices.append(current)

                    updated[col] = st.selectbox(
                        col,
                        choices,
                        index=choices.index(current) if current in choices else 0
                    )
                else:
                    updated[col] = st.text_input(
                        col,
                        value=current
                    )

            submitted = st.form_submit_button(
                "Update Invoice",
                type="primary"
            )

        if submitted:
            for col, value in updated.items():
                category["data"].at[row_index, col] = value

            st.session_state.categories[category["key"]] = category

            st.success(
                "Invoice updated. Download the workbook to save changes."
            )
            st.rerun()


# %% 12. ADD TA CANDIDATE
# Purpose: Add a candidate record to the TA Invoices worksheet.

def add_candidate(category: dict):
    headers = category["headers"]

    field_groups = [
        (["seller", "sellername", "vendor"], "Seller"),
        (["invoiceno", "invoicenumber"], "Invoice No"),
        (["monthofexpense", "expensemonth"], "Month of Expense"),
        (["invoicedate"], "Invoice Date"),
        (["totalamt", "totalamount", "invoiceamount"], "Total Amt"),
        (["paymentstatus"], "Payment Status"),
        (["empcode", "employeecode"], "Emp-Code"),
        (["empname", "employeename"], "Emp-Name"),
        (["companyname", "company"], "Company Name"),
        (["joiningdate"], "Joining Date"),
        (["leavingdate"], "Leaving Date"),
        (["tenurecompleted", "tenuredays"], "Tenure Completed"),
        (["employeestatus", "empstatus"], "Employee Status"),
        (["adjustedagainst"], "Adjusted Against"),
        (["remarks", "remark"], "Remarks"),
        (["paidondate", "paiddate"], "Paid on Date"),
        (["transactionnumber", "transactionno"], "Transaction Number"),
    ]

    with st.form("add_ta_candidate", clear_on_submit=True):
        values = {}

        for aliases, label in field_groups:
            index = find_column(headers, aliases)

            if index < 0:
                continue

            col = headers[index]

            if label == "Payment Status":
                values[col] = st.selectbox(
                    label,
                    [
                        "",
                        "Upload Pending",
                        "Uploaded",
                        "Under Approval",
                        "Credit Note Adjusted",
                        "Credit Note Received",
                        "Paid",
                    ]
                )
            elif label == "Employee Status":
                values[col] = st.selectbox(
                    label,
                    ["", "Replacement", "Tenure Completed"]
                )
            else:
                values[col] = st.text_input(label)

        submitted = st.form_submit_button(
            "Add Candidate",
            type="primary"
        )

    if submitted:
        required_aliases = [
            ["seller", "sellername", "vendor"],
            ["invoiceno", "invoicenumber"],
            ["empname", "employeename"],
        ]

        missing_required = any(
            find_column(headers, aliases) < 0
            or not values.get(headers[find_column(headers, aliases)], "").strip()
            for aliases in required_aliases
        )

        if missing_required:
            st.error(
                "Seller, Invoice No and Emp-Name are required."
            )
            return

        new_row = {
            col: values.get(col, "")
            for col in headers
        }

        category["data"] = pd.concat(
            [
                category["data"],
                pd.DataFrame([new_row])
            ],
            ignore_index=True
        )

        st.session_state.categories["ta"] = category

        st.success("New candidate added successfully.")
        st.rerun()


# %% 13. TA INVOICE SUMMARY
# Purpose: Summarize invoice counts, total amount and employee status.

def show_ta_summary(category: dict):
    df = category["data"]
    headers = category["headers"]

    seller_i = find_column(headers, ["seller", "sellername", "vendor"])
    invoice_i = find_column(headers, ["invoiceno", "invoicenumber"])
    amount_i = find_column(headers, ["totalamt", "totalamount", "invoiceamount"])
    emp_i = find_column(headers, ["empcode", "employeecode", "empid"])
    status_i = find_column(headers, ["employeestatus", "empstatus"])

    if seller_i < 0:
        st.warning("Seller column is not available.")
        return

    seller_col = headers[seller_i]

    rows = []

    for seller, group in df.groupby(seller_col, dropna=False):
        invoice_count = (
            group.iloc[:, invoice_i].replace("", pd.NA).nunique()
            if invoice_i >= 0 else 0
        )

        amount = (
            group.iloc[:, amount_i].map(safe_number).sum()
            if amount_i >= 0 else 0
        )

        employees = (
            group.iloc[:, emp_i].replace("", pd.NA).nunique()
            if emp_i >= 0 else 0
        )

        completed = replacement = 0

        if status_i >= 0:
            statuses = group.iloc[:, status_i].astype(str).str.lower()
            completed = statuses.str.contains("tenure").sum()
            replacement = statuses.str.contains("replac").sum()

        rows.append({
            "Seller": seller or "(blank)",
            "Invoices": invoice_count,
            "Invoice Amount": amount,
            "Employees": employees,
            "Tenure Completed": completed,
            "Replacement": replacement,
        })

    summary = pd.DataFrame(rows)

    if summary.empty:
        st.info("No TA summary data available.")
        return

    a, b, c, d = st.columns(4)

    a.metric("Sellers", len(summary))
    b.metric("Invoices", int(summary["Invoices"].sum()))
    c.metric("Employees", int(summary["Employees"].sum()))
    d.metric("Invoice Amount", f"{summary['Invoice Amount'].sum():,.2f}")

    st.dataframe(
        summary,
        use_container_width=True,
        hide_index=True
    )


# %% 14. ORIX MONTHLY SUMMARY
# Purpose: Create a monthly amount summary for Orix invoices.

def parse_expense_month(value) -> Optional[pd.Timestamp]:
    parsed = pd.to_datetime(
        str(value),
        errors="coerce",
        dayfirst=True
    )

    if pd.isna(parsed):
        return None

    return pd.Timestamp(
        parsed.year,
        parsed.month,
        1
    )


def show_orix_summary(category: dict):
    df = category["data"]
    headers = category["headers"]

    user_i = find_column(headers, ["username", "user"])
    month_i = find_column(headers, ["expensemonth", "monthofexpense"])
    amount_i = find_column(headers, ["billamount", "amount", "totalamount"])
    company_i = find_column(headers, ["company", "companyname"])

    if min(user_i, month_i, amount_i) < 0:
        st.warning(
            "Orix summary requires User, Expense Month and Bill Amount columns."
        )
        return

    work = df.copy()

    if company_i >= 0:
        companies = sorted(
            [v for v in work.iloc[:, company_i].unique() if v]
        )

        if companies:
            selected_company = st.selectbox(
                "Company",
                ["All Companies"] + companies
            )

            if selected_company != "All Companies":
                work = work[
                    work.iloc[:, company_i] == selected_company
                ]

    work["_User"] = work.iloc[:, user_i].replace("", "(blank)")
    work["_Month"] = work.iloc[:, month_i].map(parse_expense_month)
    work["_Amount"] = work.iloc[:, amount_i].map(safe_number)

    work = work.dropna(subset=["_Month"])

    if work.empty:
        st.info("No Orix monthly data found.")
        return

    pivot = pd.pivot_table(
        work,
        index="_User",
        columns="_Month",
        values="_Amount",
        aggfunc="sum",
        fill_value=0,
        margins=True,
        margins_name="Grand Total"
    )

    pivot.columns = [
        col.strftime("%b-%y")
        if isinstance(col, pd.Timestamp)
        else col
        for col in pivot.columns
    ]

    st.dataframe(
        pivot.reset_index(),
        use_container_width=True
    )


# %% 15. EXCEL EXPORT
# Purpose: Export both worksheets with the latest application data.

def build_excel_download() -> bytes:
    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        for key, sheet_name in EXPECTED_SHEETS.items():
            category = st.session_state.categories.get(key)

            if category is not None:
                category["data"].to_excel(
                    writer,
                    sheet_name=sheet_name,
                    index=False
                )

    return output.getvalue()


# %% 16. MAIN APPLICATION PAGE
# Purpose: Display invoice records, search, filters, details and summaries.

st.title(APP_TITLE)
st.caption("HR Operations Portal")

if not st.session_state.categories:
    st.info(
        "Upload your Excel invoice workbook from the left sidebar to get started."
    )

else:
    active = st.session_state.active_category
    category = st.session_state.categories[active]

    st.subheader(EXPECTED_SHEETS[active])

    st.caption(
        f"Source worksheet: {category['sheet']} | "
        f"Total records: {len(category['data'])}"
    )

    if active == "ta":
        with st.popover("＋ Add Candidate"):
            add_candidate(category)

    tab1, tab2 = st.tabs(
        ["Invoice Records", "Summary"]
    )

    with tab1:
        left, right = st.columns([3, 1])

        with left:
            st.text_input(
                "Search Invoices",
                key="search_text",
                placeholder="Search invoice number, employee, seller, status..."
            )

        with right:
            search_options = ["All Columns"] + category["headers"]

            search_key = f"search_column_{active}"

            if search_key not in st.session_state:
                st.session_state[search_key] = "All Columns"

            st.selectbox(
                "Search In",
                search_options,
                key=search_key
            )

        filtered = get_filtered_data(category)

        st.write(
            f"**{len(filtered)} records found**"
        )

        if not filtered.empty:
            visible = filtered[
                category["display_columns"]
            ].head(MAX_ROWS)

            st.dataframe(
                visible,
                use_container_width=True,
                hide_index=True,
                height=500
            )

            row_choices = list(filtered.index)

            selected_row = st.selectbox(
                "Open Invoice Details",
                row_choices,
                format_func=lambda idx: str(
                    filtered.loc[idx, category["link_column"]]
                ) if category["link_column"] else str(idx)
            )

            invoice_details(
                category,
                int(selected_row)
            )

        else:
            st.info("No records found for the selected search or filters.")

    with tab2:
        if active == "ta":
            show_ta_summary(category)
        else:
            show_orix_summary(category)


# %% 17. DOWNLOAD UPDATED EXCEL WORKBOOK
# Purpose: Download the updated TA and Orix worksheets.

if st.session_state.categories:
    st.divider()

    st.subheader("Save Updated Workbook")

    st.caption(
        "Download your updated Excel workbook to save all changes."
    )

    try:
        excel_bytes = build_excel_download()

        base_name = re.sub(
            r"\.[^.]+$",
            "",
            st.session_state.filename or "Invoice_Status"
        )

        st.download_button(
            "⬇ Download Updated Excel",
            data=excel_bytes,
            file_name=f"{base_name}_updated.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

    except Exception as exc:
        st.error(
            f"Could not prepare Excel download: {exc}"
        )


# %% 18. FOOTER
# Purpose: Display application information and a reminder to download changes.

st.sidebar.divider()
st.sidebar.caption("Invoice Status | Python + Streamlit")
st.sidebar.caption(
    "Download the updated workbook before closing your session."
)

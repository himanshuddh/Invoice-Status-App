# =============================================================================
# INVOICE STATUS APPLICATION
# Python + Streamlit recreation of the supplied Invoice Status HTML portal.
# =============================================================================

# %% 01. IMPORTS AND CONFIGURATION
# Purpose: Load the libraries used for the interface, Excel processing and data.
import io
import re
from typing import Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st

APP_TITLE = "Invoice Status"
MAX_ROWS = 2000
st.set_page_config(page_title=APP_TITLE, page_icon="🧾", layout="wide")

# %% 02. APPLICATION STYLING
# Purpose: Apply the dark navy theme, compact tables and grey/white row headers.
st.markdown("""
<style>
.stApp { background:#192434; color:#edf3fc; }
[data-testid="stSidebar"] { background:#101624; }
.block-container { padding-top:1.1rem; padding-bottom:2rem; }
[data-testid="stDataFrame"] { border:1px solid #34445b; border-radius:10px; }
div[data-testid="stMetric"] { background:#202d40; border:1px solid #34445b;
  padding:10px 14px; border-radius:10px; }
section[data-testid="stSidebar"] button { border-radius:9px; }
div.stButton > button, div.stDownloadButton > button, div.stFormSubmitButton > button {
  border-radius:9px; border:1px solid #34445b; }
hr { border-color:#34445b; }
</style>
""", unsafe_allow_html=True)

# %% 03. INVOICE CATEGORY DEFINITIONS
# Purpose: Identify the relevant workbook sheets and their important columns.
CONFIG = {
    "ta": {
        "label": "TA Invoices", "sheet": r"(^|[^a-z])ta([^a-z]|$)|travel",
        "columns": [
            ["seller", "sellername", "vendor"],
            ["invoicenumber", "invoiceno", "invoicenum"],
            ["invoicedate", "invdate", "dateofinvoice", "billdate"],
            ["totalamount", "totalamt", "totalinvoiceamount", "invoiceamount", "invoicevalue", "totalvalue", "amount", "total"],
            ["empcode", "employeecode", "empid"],
            ["empname", "employeename"],
            ["companyname", "company"],
            ["tenurecompleted", "tenuredays", "tenure"],
            ["employeestatus", "empstatus"],
            ["paymentstatus"],
        ],
        "link": 1, "editable": ["paymentstatus", "employeestatus"],
    },
    "orix": {
        "label": "Orix Car Lease", "sheet": r"orix",
        "columns": [
            ["company"], ["chargename", "charge"], ["username", "user"],
            ["invoicenumber", "invoiceno", "invoicenum"], ["invoicedate"],
            ["expensemonth"], ["billamount"], ["invoicestatus"], ["remarks", "remark"],
        ],
        "link": 3, "editable": [],
    },
    "hrbp": {"label": "HRBP Invoices", "sheet": r"hrbp", "first": 9, "link": 0, "editable": []},
    "other": {"label": "Other Invoices", "sheet": r"other", "first": 9, "link": 0, "editable": []},
}
ORDER = ["ta", "orix", "hrbp", "other"]
FILTER_ALIASES = [["companyname", "company"], ["seller", "sellername", "vendor"],
                  ["employeestatus", "empstatus"], ["paymentstatus"]]

# %% 04. GENERAL DATA-HELPER FUNCTIONS
# Purpose: Normalize column names and locate columns despite common header variations.
def normalize(value) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").lower())


def find_column(headers: List[str], aliases: List[str]) -> int:
    normalized = [normalize(h) for h in headers]
    for alias in aliases:
        if normalize(alias) in normalized:
            return normalized.index(normalize(alias))
    for alias in aliases:
        key = normalize(alias)
        if len(key) < 4:
            continue
        for index, header in enumerate(normalized):
            if key in header:
                return index
    return -1


def number(value) -> float:
    text = re.sub(r"[^0-9.\-]", "", str(value or ""))
    try:
        return float(text) if text else 0.0
    except ValueError:
        return 0.0


def unique_sheet_map(sheet_names: List[str]) -> Dict[str, str]:
    """Match named sheets first; assign remaining sheets in the portal's order."""
    result, used = {}, set()
    for key in ORDER:
        pattern = CONFIG[key]["sheet"]
        for sheet in sheet_names:
            if sheet not in used and re.search(pattern, sheet, re.I):
                result[key] = sheet
                used.add(sheet)
                break
    remaining = [name for name in sheet_names if name not in used]
    for key in ORDER:
        if key not in result and remaining:
            result[key] = remaining.pop(0)
    return result

# %% 05. EXCEL FILE UPLOAD AND WORKBOOK READING
# Purpose: Read .xlsx/.xlsm/.xls/.csv files and retain all source worksheets in memory.
def read_workbook(uploaded_file) -> Tuple[Dict[str, pd.DataFrame], bytes]:
    raw = uploaded_file.getvalue()
    filename = uploaded_file.name.lower()
    if filename.endswith(".csv"):
        sheets = {"CSV Data": pd.read_csv(io.BytesIO(raw), dtype=str).fillna("")}
    else:
        book = pd.ExcelFile(io.BytesIO(raw))
        sheets = {
            sheet: pd.read_excel(book, sheet_name=sheet, dtype=str).fillna("")
            for sheet in book.sheet_names
        }
    return sheets, raw


# %% 06. CATEGORY DATA PREPARATION
# Purpose: Detect header rows, standardize records and prepare search/filter/edit metadata.
def prepare_category(key: str, source: pd.DataFrame, sheet_name: str) -> dict:
    cfg = CONFIG[key]
    frame = source.copy().fillna("").astype(str)
    frame.columns = [str(c).strip() for c in frame.columns]
    if frame.empty:
        return {"key": key, "sheet": sheet_name, "data": frame, "columns": list(frame.columns)}

    header_row = 0
    if "columns" in cfg:
        best_score = -1
        for row_index in range(min(10, len(frame))):
            possible = [normalize(v) for v in frame.iloc[row_index].tolist()]
            score = sum(find_column(possible, aliases) >= 0 for aliases in cfg["columns"])
            if score > best_score:
                best_score, header_row = score, row_index
        new_headers = [str(v).strip() if str(v).strip() else f"Column {i+1}"
                       for i, v in enumerate(frame.iloc[header_row].tolist())]
        frame = frame.iloc[header_row + 1:].copy()
        frame.columns = new_headers
    else:
        frame = frame.iloc[:].copy()

    # Add fields that the original portal creates when they are absent.
    if key in ("ta", "orix"):
        for optional in (["Paid on Date", "Transaction Number", "Remarks"] if key == "ta"
                         else ["Paid on", "Transaction Number"]):
            if find_column(list(frame.columns), [normalize(optional)]) < 0:
                frame[optional] = ""

    frame = frame.reset_index(drop=True)
    headers = list(frame.columns)
    if "columns" in cfg:
        display_columns = []
        for aliases in cfg["columns"]:
            index = find_column(headers, aliases)
            if index >= 0 and headers[index] not in display_columns:
                display_columns.append(headers[index])
        if not display_columns:
            display_columns = headers[:min(cfg.get("first", 9), len(headers))]
    else:
        display_columns = headers[:min(cfg.get("first", 9), len(headers))]

    editable_columns = []
    if key == "ta":
        for aliases in cfg["editable"]:
            index = find_column(headers, [aliases])
            if index >= 0:
                editable_columns.append(headers[index])

    filter_columns = []
    for aliases in FILTER_ALIASES:
        index = find_column(headers, aliases)
        if index >= 0 and headers[index] not in filter_columns:
            filter_columns.append(headers[index])

    link_index = cfg.get("link", 0)
    link_column = headers[link_index] if link_index < len(headers) else (headers[0] if headers else None)
    return {"key": key, "sheet": sheet_name, "data": frame, "headers": headers,
            "display_columns": display_columns, "editable_columns": editable_columns,
            "filter_columns": filter_columns, "link_column": link_column}


# %% 07. SESSION-STATE INITIALIZATION
# Purpose: Keep the uploaded workbook, edits and selected invoice between Streamlit reruns.
def initialize_state():
    defaults = {"workbook": None, "raw_excel": None, "filename": "", "categories": {},
                "active_category": "ta", "selected_row": None, "search_text": "",
                "search_column": "All Columns", "theme": "Dark Navy"}
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


initialize_state()

# %% 08. WORKBOOK LOADING AND CATEGORY NAVIGATION
# Purpose: Create the four invoice categories and their related summary pages.
st.sidebar.title("Invoice Status")
st.sidebar.caption("HR Operations Portal")
upload = st.sidebar.file_uploader("Upload Excel invoice file", type=["xlsx", "xlsm", "xls", "csv"])
if upload is not None and upload.name != st.session_state.filename:
    try:
        all_sheets, raw = read_workbook(upload)
        mapping = unique_sheet_map(list(all_sheets.keys()))
        categories = {}
        for category in ORDER:
            if category in mapping:
                categories[category] = prepare_category(category, all_sheets[mapping[category]], mapping[category])
        st.session_state.workbook = all_sheets
        st.session_state.raw_excel = raw
        st.session_state.filename = upload.name
        st.session_state.categories = categories
        st.session_state.active_category = next(iter(categories), "ta")
        st.session_state.selected_row = None
        st.success(f"Loaded: {upload.name}")
    except Exception as exc:
        st.error(f"Could not read the workbook: {exc}")

st.sidebar.divider()
nav_options = {CONFIG[k]["label"]: k for k in ORDER if k in st.session_state.categories}
if "ta" in st.session_state.categories:
    nav_options["TA-Invoice Summary"] = "tasum"
if "orix" in st.session_state.categories:
    nav_options["Orix Summary"] = "sum"
if nav_options:
    current_key = st.session_state.active_category
    current_label = next((label for label, key in nav_options.items() if key == current_key), list(nav_options)[0])
    selected_label = st.sidebar.radio("Invoice Type", list(nav_options),
                                      index=list(nav_options).index(current_label))
    active = nav_options[selected_label]
    st.session_state.active_category = active
else:
    active = None

# %% 09. SEARCH, CASCADING FILTERS AND RESULT TABLE
# Purpose: Search all columns or one selected column, then apply sequential dropdown filters.
def get_filtered_data(category: dict) -> pd.DataFrame:
    data = category["data"].copy()
    headers = category["headers"]
    search_col = st.session_state.get("search_column", "All Columns")
    query = st.session_state.get("search_text", "").strip().lower()
    if query:
        columns = headers if search_col == "All Columns" else [search_col]
        mask = pd.Series(False, index=data.index)
        for col in columns:
            mask |= data[col].astype(str).str.lower().str.contains(re.escape(query), na=False)
        data = data[mask]
    for col in category["filter_columns"]:
        options = sorted([v for v in data[col].dropna().astype(str).unique() if v.strip()], key=str.lower)
        chosen = st.selectbox(f"Filter: {col}", ["All"] + options, key=f"filter_{category['key']}_{normalize(col)}")
        if chosen != "All":
            data = data[data[col].astype(str) == chosen]
    return data


# %% 10. INVOICE DETAILS AND RECORD UPDATE
# Purpose: Display all fields for the selected invoice and provide editable TA status fields.
def invoice_details(category: dict, row_index: int):
    data = category["data"]
    if row_index < 0 or row_index >= len(data):
        return
    row = data.iloc[row_index]
    title = str(row.get(category["link_column"], "Invoice Details"))
    with st.expander(f"Invoice Details — {title}", expanded=True):
        with st.form(f"edit_invoice_{category['key']}_{row_index}"):
            updated = {}
            for col in category["headers"]:
                current = str(row.get(col, ""))
                if col in category["editable_columns"]:
                    choices = sorted(set(category["data"][col].astype(str).tolist()) |
                                     ({"Upload Pending", "Uploaded", "Under Approval", "Credit Note Adjusted",
                                       "Credit Note Received"} if normalize(col) == "paymentstatus" else
                                      {"Replacement", "Tenure Completed"}), key=str.lower)
                    if current and current not in choices:
                        choices.insert(0, current)
                    updated[col] = st.selectbox(col, [""] + choices,
                                                index=([""] + choices).index(current) if current in choices else 0,
                                                key=f"detail_{category['key']}_{row_index}_{normalize(col)}")
                else:
                    updated[col] = st.text_input(col, value=current,
                                                 key=f"detail_{category['key']}_{row_index}_{normalize(col)}")
            if st.form_submit_button("Update", type="primary"):
                for col, value in updated.items():
                    category["data"].at[row_index, col] = value
                st.session_state.categories[category["key"]] = category
                st.success("Invoice updated in the working workbook. Download the Excel file to keep the changes.")
                st.rerun()


# %% 11. ADD CANDIDATE RECORD
# Purpose: Add a new TA invoice/candidate row using the same key fields as the HTML portal.
def add_candidate(category: dict):
    st.subheader("Add Candidate")
    headers = category["headers"]
    with st.form("add_candidate_form", clear_on_submit=True):
        values = {}
        for aliases, label in [(["seller", "sellername", "vendor"], "Seller"),
                               (["invoicenumber", "invoiceno", "invoicenum"], "Invoice No"),
                               (["totalamount", "totalamt", "invoiceamount", "amount", "total"], "Total Amount"),
                               (["paymentstatus"], "Payment Status"),
                               (["empcode", "employeecode", "empid"], "Emp-Code"),
                               (["empname", "employeename"], "Emp-Name"),
                               (["employeestatus", "empstatus"], "Employee Status"),
                               (["remarks", "remark"], "Remarks")]:
            index = find_column(headers, aliases)
            if index < 0:
                continue
            col = headers[index]
            if label in ("Payment Status", "Employee Status"):
                default_choices = (["Upload Pending", "Uploaded", "Under Approval", "Credit Note Adjusted", "Credit Note Received"]
                                   if label == "Payment Status" else ["Replacement", "Tenure Completed"])
                values[col] = st.selectbox(label, [""] + sorted(set(category["data"][col].astype(str)) | set(default_choices)))
            else:
                values[col] = st.text_input(label)
        submitted = st.form_submit_button("Add Candidate", type="primary")
    if submitted:
        seller_col = headers[find_column(headers, ["seller", "sellername", "vendor"])] if find_column(headers, ["seller", "sellername", "vendor"]) >= 0 else None
        invoice_col = headers[find_column(headers, ["invoicenumber", "invoiceno", "invoicenum"])] if find_column(headers, ["invoicenumber", "invoiceno", "invoicenum"]) >= 0 else None
        emp_col = headers[find_column(headers, ["empname", "employeename"])] if find_column(headers, ["empname", "employeename"]) >= 0 else None
        if not (values.get(seller_col) and values.get(invoice_col) and values.get(emp_col)):
            st.error("Seller, Invoice No and Emp-Name are required.")
        else:
            category["data"] = pd.concat([category["data"], pd.DataFrame([values])], ignore_index=True).fillna("")
            st.session_state.categories["ta"] = category
            st.success("Candidate added. Download the workbook to keep the new row.")
            st.rerun()


# %% 12. TA INVOICE SUMMARY
# Purpose: Summarize TA invoice counts, invoice amounts and employee tenure status by seller.
def tenure_status(row: pd.Series, headers: List[str]) -> str:
    tenure_index = find_column(headers, ["tenurecompleted", "tenuredays", "tenure"])
    status_index = find_column(headers, ["employeestatus", "empstatus"])
    tenure = str(row.iloc[tenure_index]) if tenure_index >= 0 else ""
    if re.search(r"\d", tenure):
        days = number(tenure)
        if re.search(r"month|\bmo\b", tenure, re.I): days *= 30
        elif re.search(r"year|\byr\b", tenure, re.I): days *= 365
        return "Tenure Completed" if days >= 90 else "Replacement"
    status = str(row.iloc[status_index]).lower() if status_index >= 0 else ""
    if "replac" in status: return "Replacement"
    if "tenure" in status: return "Tenure Completed"
    return "No Tenure Data"


def show_ta_summary(category: dict):
    df, headers = category["data"], category["headers"]
    seller_i = find_column(headers, ["seller", "sellername", "vendor"])
    invoice_i = find_column(headers, ["invoicenumber", "invoiceno", "invoicenum"])
    amount_i = find_column(headers, ["totalamount", "totalamt", "invoiceamount", "amount", "total"])
    empcode_i = find_column(headers, ["empcode", "employeecode", "empid"])
    empname_i = find_column(headers, ["empname", "employeename"])
    if seller_i < 0:
        st.warning("TA summary needs a Seller column in the TA Invoices sheet.")
        return
    seller_col = headers[seller_i]
    rows = []
    for seller, group in df.groupby(seller_col, dropna=False):
        invoice_count = group.iloc[:, invoice_i].replace("", pd.NA).nunique() if invoice_i >= 0 else 0
        amount = group.iloc[:, amount_i].map(number).sum() if amount_i >= 0 else 0
        employees = group[(group.iloc[:, empcode_i] != "") | (group.iloc[:, empname_i] != "")].shape[0] if empcode_i >= 0 and empname_i >= 0 else 0
        statuses = group.apply(lambda r: tenure_status(r, headers), axis=1).value_counts()
        rows.append({"Seller": seller or "(blank)", "Invoices": invoice_count,
                     "Invoice Amount": amount, "Employees": employees,
                     "Tenure Completed": statuses.get("Tenure Completed", 0),
                     "Replacement": statuses.get("Replacement", 0),
                     "No Tenure Data": statuses.get("No Tenure Data", 0)})
    summary = pd.DataFrame(rows).sort_values("Seller", key=lambda s: s.str.lower())
    a, b, c, d, e = st.columns(5)
    a.metric("Sellers", len(summary)); b.metric("Invoices", int(summary["Invoices"].sum()))
    c.metric("Employees", int(summary["Employees"].sum()))
    d.metric("Tenure Completed", int(summary["Tenure Completed"].sum()))
    e.metric("Replacement", int(summary["Replacement"].sum()))
    st.dataframe(summary, use_container_width=True, hide_index=True)

# %% 13. ORIX SUMMARY AND MONTHLY PIVOT
# Purpose: Group Orix bill amounts by user and expense month, with a company selector.
def parse_expense_month(value) -> Optional[pd.Timestamp]:
    parsed = pd.to_datetime(str(value), errors="coerce", dayfirst=True)
    return None if pd.isna(parsed) else pd.Timestamp(parsed.year, parsed.month, 1)


def show_orix_summary(category: dict):
    df, headers = category["data"], category["headers"]
    user_i = find_column(headers, ["username", "user"])
    month_i = find_column(headers, ["expensemonth"])
    amount_i = find_column(headers, ["billamount"])
    company_i = find_column(headers, ["company"])
    if min(user_i, month_i, amount_i) < 0:
        st.warning("Orix summary needs User Name, Expense Month and Bill Amount columns.")
        return
    work = df.copy()
    if company_i >= 0:
        companies = sorted([v for v in work.iloc[:, company_i].unique() if v])
        if companies:
            company = st.selectbox("Company", ["All Companies"] + companies)
            if company != "All Companies":
                work = work[work.iloc[:, company_i] == company]
    work["_User"] = work.iloc[:, user_i].replace("", "(blank)")
    work["_Month"] = work.iloc[:, month_i].map(parse_expense_month)
    work["_Amount"] = work.iloc[:, amount_i].map(number)
    work = work.dropna(subset=["_Month"])
    if work.empty:
        st.info("No Orix invoices found for this selection.")
        return
    pivot = pd.pivot_table(work, index="_User", columns="_Month", values="_Amount", aggfunc="sum", fill_value=0, margins=True, margins_name="Grand Total")
    pivot.columns = [c.strftime("%b-%y") if isinstance(c, pd.Timestamp) else c for c in pivot.columns]
    st.dataframe(pivot.reset_index().rename(columns={"_User": "User Name"}), use_container_width=True)

# %% 14. EXCEL EXPORT AND SAVE WORKFLOW
# Purpose: Rebuild an Excel workbook containing all original sheets and current edits.
# Note: Streamlit's uploaded file is read-only; users download the updated workbook.
def build_excel_download() -> bytes:
    output = io.BytesIO()
    original_sheets = st.session_state.workbook or {}
    categories = st.session_state.categories or {}
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        written = set()
        for sheet_name, original_df in original_sheets.items():
            replacement = next((cat["data"] for cat in categories.values() if cat["sheet"] == sheet_name), original_df)
            replacement.to_excel(writer, sheet_name=str(sheet_name)[:31], index=False)
            written.add(sheet_name)
        for key, category in categories.items():
            if category["sheet"] not in written:
                category["data"].to_excel(writer, sheet_name=category["sheet"][:31], index=False)
    return output.getvalue()


# %% 15. MAIN PAGE RENDERING
# Purpose: Render the selected invoice list, search controls, record details and summaries.
st.title(APP_TITLE)
st.caption("HR Operations Portal")
if not st.session_state.categories:
    st.info('Upload your Excel invoice file from the left sidebar to get started.')
else:
    if active in CONFIG:
        category = st.session_state.categories[active]
        st.subheader(CONFIG[active]["label"])
        st.caption(f"Source worksheet: {category['sheet']} · {len(category['data'])} records")
        if active == "ta":
            add_tab, _ = st.columns([1, 5])
            with add_tab:
                with st.popover("＋ Add Candidate", use_container_width=True):
                    add_candidate(category)
        search_left, search_right = st.columns([3, 1])
        with search_left:
            st.text_input("Invoice Search", key="search_text", placeholder="Search invoice number, name, code, status…")
        with search_right:
            search_options = ["All Columns"] + category["headers"]
            selected_search = st.selectbox("Search in", search_options,
                                           index=search_options.index(st.session_state.search_column)
                                           if st.session_state.search_column in search_options else 0)
            st.session_state.search_column = selected_search
        filtered = get_filtered_data(category)
        st.write(f"**{len(filtered)} invoices found** · Select a row below to open full details.")
        visible_cols = [c for c in category["display_columns"] if c in filtered.columns]
        if not filtered.empty and visible_cols:
            st.dataframe(filtered[visible_cols].head(MAX_ROWS), use_container_width=True,
                         hide_index=True, height=480)
            row_choices = list(filtered.index)
            selected_row = st.selectbox("Open invoice details", row_choices,
                                        format_func=lambda idx: str(filtered.loc[idx, category["link_column"]])
                                        if category["link_column"] else str(idx))
            invoice_details(category, int(selected_row))
        else:
            st.info("No record found.")
    elif active == "tasum" and "ta" in st.session_state.categories:
        st.subheader("TA-Invoice Summary")
        show_ta_summary(st.session_state.categories["ta"])
    elif active == "sum" and "orix" in st.session_state.categories:
        st.subheader("Orix Summary")
        show_orix_summary(st.session_state.categories["orix"])

# %% 16. DOWNLOAD UPDATED EXCEL WORKBOOK
# Purpose: Let the user save the updated data locally after editing or adding invoices.
if st.session_state.categories:
    st.divider()
    st.subheader("Save Updated Workbook")
    st.caption("Download the workbook after making changes. The original uploaded file is not overwritten automatically.")
    try:
        excel_bytes = build_excel_download()
        base_name = re.sub(r"\.[^.]+$", "", st.session_state.filename or "Invoice_Status")
        st.download_button("⬇ Download Updated Excel", data=excel_bytes,
                           file_name=f"{base_name}_updated.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary")
    except Exception as exc:
        st.error(f"Could not prepare the Excel download: {exc}")

# %% 17. FOOTER AND USAGE NOTE
# Purpose: Clarify that the application keeps edits in its current Streamlit session.
st.sidebar.divider()
st.sidebar.caption("Invoice Status · Python / Streamlit Edition")
st.sidebar.caption("Remember to download the updated Excel workbook before closing the session.")

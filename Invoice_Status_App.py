```python
# =============================================================================
# INVOICE STATUS APPLICATION
# Python + Streamlit Application
# Purpose: Manage TA and Orix invoice records using an Excel workbook.
# =============================================================================


# %% 01. IMPORTS AND CONFIGURATION
# Purpose: Import libraries and configure the Streamlit application.

import io
from datetime import datetime

import pandas as pd
import streamlit as st


APP_TITLE = "Invoice Status"
EXPECTED_SHEETS = ["TA Invoices", "Orix Invoices"]

st.set_page_config(
    page_title=APP_TITLE,
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)


# %% 02. SESSION STATE INITIALIZATION
# Purpose: Maintain uploaded workbook data during user interaction.

if "workbook_data" not in st.session_state:
    st.session_state.workbook_data = {}

if "active_page" not in st.session_state:
    st.session_state.active_page = "TA Invoices"

if "uploaded_file_name" not in st.session_state:
    st.session_state.uploaded_file_name = None


# %% 03. DYNAMIC THEME CONFIGURATION
# Purpose: Allow the user to switch between Light and Dark themes.

st.sidebar.title("⚙️ Application Settings")

theme = st.sidebar.selectbox(
    "Appearance Theme",
    ["Light", "Dark"],
    key="appearance_theme"
)

if theme == "Dark":
    background_color = "#101827"
    card_color = "#1B2638"
    text_color = "#F1F5F9"
    secondary_color = "#AAB7C8"
    border_color = "#334155"
    input_color = "#243247"
else:
    background_color = "#F5F7FB"
    card_color = "#FFFFFF"
    text_color = "#172033"
    secondary_color = "#64748B"
    border_color = "#E2E8F0"
    input_color = "#FFFFFF"


# %% 04. APPLICATION STYLING
# Purpose: Apply responsive styling based on the selected theme.

st.markdown(
    f"""
    <style>
        .stApp {{
            background-color: {background_color};
            color: {text_color};
        }}

        [data-testid="stSidebar"] {{
            background-color: {card_color};
            border-right: 1px solid {border_color};
        }}

        [data-testid="stHeader"] {{
            background-color: {background_color};
        }}

        h1, h2, h3, h4, p, label {{
            color: {text_color};
        }}

        [data-testid="stMetric"] {{
            background-color: {card_color};
            border: 1px solid {border_color};
            padding: 16px;
            border-radius: 12px;
        }}

        [data-testid="stDataFrame"],
        [data-testid="stDataEditor"] {{
            border: 1px solid {border_color};
            border-radius: 10px;
        }}

        div[data-baseweb="select"] > div {{
            background-color: {input_color};
            border-color: {border_color};
        }}

        div[data-baseweb="input"] > div {{
            background-color: {input_color};
            border-color: {border_color};
        }}

        .block-container {{
            padding-top: 1.5rem;
            padding-bottom: 2rem;
        }}

        div.stButton > button {{
            border-radius: 8px;
            font-weight: 600;
        }}

        [data-testid="stTabs"] button {{
            font-weight: 600;
        }}
    </style>
    """,
    unsafe_allow_html=True
)


# %% 05. HELPER FUNCTIONS
# Purpose: Provide reusable functions for data cleaning and formatting.

def clean_dataframe(df):
    """Clean column names and remove completely empty rows."""

    df = df.copy()

    df.columns = [
        str(column).strip()
        for column in df.columns
    ]

    df = df.dropna(how="all")

    return df.reset_index(drop=True)


def get_column_options(df):
    """Return available columns for search and filtering."""

    return ["All Columns"] + [
        str(column)
        for column in df.columns
    ]


def get_unique_values(df, column):
    """Return unique non-empty values for a selected column."""

    if column not in df.columns:
        return []

    values = (
        df[column]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )

    return sorted(values)[:500]


def format_currency(value):
    """Format numeric values using Indian currency notation."""

    try:
        return f"₹{float(value):,.2f}"
    except (ValueError, TypeError):
        return "₹0.00"


# %% 06. EXCEL FILE UPLOAD
# Purpose: Upload and read the Excel workbook containing invoice sheets.

st.sidebar.divider()
st.sidebar.subheader("📁 Excel Workbook")

uploaded_file = st.sidebar.file_uploader(
    "Upload Invoice Excel File",
    type=["xlsx", "xls"],
    help="Upload a workbook containing TA Invoices and Orix Invoices."
)

if uploaded_file is not None:

    if (
        st.session_state.uploaded_file_name
        != uploaded_file.name
    ):

        try:
            excel_file = pd.ExcelFile(uploaded_file)

            available_sheets = excel_file.sheet_names

            missing_sheets = [
                sheet
                for sheet in EXPECTED_SHEETS
                if sheet not in available_sheets
            ]

            if missing_sheets:
                st.sidebar.error(
                    "Missing required sheets: "
                    + ", ".join(missing_sheets)
                )

            else:

                workbook_data = {}

                for sheet in available_sheets:

                    workbook_data[sheet] = clean_dataframe(
                        pd.read_excel(
                            excel_file,
                            sheet_name=sheet
                        )
                    )

                st.session_state.workbook_data = workbook_data

                st.session_state.uploaded_file_name = uploaded_file.name

                st.session_state.active_page = "TA Invoices"

                st.sidebar.success(
                    "Workbook uploaded successfully!"
                )

        except Exception as error:

            st.sidebar.error(
                f"Unable to read Excel file: {error}"
            )


# %% 07. APPLICATION HEADER
# Purpose: Display the application title and basic information.

st.title("📊 Invoice Status")
st.caption(
    "Invoice Management Portal | TA Invoices and Orix Invoices"
)

st.divider()


# %% 08. WORKBOOK VALIDATION
# Purpose: Check whether the required Excel workbook is available.

if not st.session_state.workbook_data:

    st.info(
        "Please upload your Excel workbook using the sidebar."
    )

    st.markdown(
        """
        ### Getting Started

        1. Open the sidebar.
        2. Upload your Excel workbook.
        3. Make sure the workbook contains these sheets:
           - TA Invoices
           - Orix Invoices
        4. After uploading, invoice records will appear here.
        """
    )

    st.stop()


# %% 09. TOP NAVIGATION AND FILTER CONTROLS
# Purpose: Align page selection, search and filters in one horizontal row.

available_pages = [
    sheet
    for sheet in EXPECTED_SHEETS
    if sheet in st.session_state.workbook_data
]

if not available_pages:
    st.error("No supported invoice sheets were found.")
    st.stop()

if st.session_state.active_page not in available_pages:
    st.session_state.active_page = available_pages[0]


# First row: Page, Search, Search In, Filter Column, Filter Value.

top_columns = st.columns([1.25, 1.7, 1.25, 1.35, 1.5])

with top_columns[0]:

    selected_page = st.selectbox(
        "Page",
        available_pages,
        index=available_pages.index(
            st.session_state.active_page
        ),
        key="page_selector"
    )

st.session_state.active_page = selected_page

current_df = st.session_state.workbook_data[selected_page]

with top_columns[1]:

    search_text = st.text_input(
        "Search",
        placeholder="Enter search text...",
        key="global_search"
    )

with top_columns[2]:

    search_options = get_column_options(current_df)

    search_in = st.selectbox(
        "Search In",
        search_options,
        key="search_in_selector"
    )

with top_columns[3]:

    filter_columns = ["No Filter"] + [
        str(column)
        for column in current_df.columns
    ]

    selected_filter_column = st.selectbox(
        "Filter Column",
        filter_columns,
        key="filter_column_selector"
    )

with top_columns[4]:

    if selected_filter_column != "No Filter":

        filter_values = get_unique_values(
            current_df,
            selected_filter_column
        )

        filter_values = ["All Values"] + filter_values

        selected_filter_value = st.selectbox(
            "Filter Value",
            filter_values,
            key="filter_value_selector"
        )

    else:

        selected_filter_value = "All Values"

st.divider()


# %% 10. SEARCH AND FILTER PROCESSING
# Purpose: Apply search text and selected column filters.

filtered_df = current_df.copy()

# Search operation.

if search_text.strip():

    search_text = search_text.strip().lower()

    if search_in == "All Columns":

        search_mask = filtered_df.astype(str).apply(
            lambda column: column.str.lower().str.contains(
                search_text,
                na=False,
                regex=False
            )
        ).any(axis=1)

    else:

        search_mask = (
            filtered_df[search_in]
            .astype(str)
            .str.lower()
            .str.contains(
                search_text,
                na=False,
                regex=False
            )
        )

    filtered_df = filtered_df[search_mask]


# Column filter operation.

if (
    selected_filter_column != "No Filter"
    and selected_filter_value != "All Values"
):

    filtered_df = filtered_df[
        filtered_df[selected_filter_column]
        .astype(str)
        == selected_filter_value
    ]


# %% 11. SUMMARY METRICS
# Purpose: Display key invoice statistics.

total_records = len(filtered_df)

total_columns = len(filtered_df.columns)

if "Total Amt" in filtered_df.columns:

    total_amount = pd.to_numeric(
        filtered_df["Total Amt"],
        errors="coerce"
    ).fillna(0).sum()

else:

    total_amount = 0


metric_columns = st.columns(3)

with metric_columns[0]:
    st.metric(
        "Total Records",
        f"{total_records:,}"
    )

with metric_columns[1]:
    st.metric(
        "Total Amount",
        format_currency(total_amount)
    )

with metric_columns[2]:
    st.metric(
        "Total Columns",
        f"{total_columns:,}"
    )


# %% 12. INVOICE RECORDS AND SUMMARY TABS
# Purpose: Separate invoice records from summary information.

records_tab, summary_tab = st.tabs(
    ["📋 Invoice Records", "📈 Summary"]
)


# %% 13. INVOICE RECORDS
# Purpose: Display all invoice columns and allow editing or adding rows.

with records_tab:

    st.subheader(f"{selected_page} Records")

    st.caption(
        "You can edit existing cells or add new rows directly "
        "in the table."
    )

    if filtered_df.empty:

        st.warning(
            "No records match the selected search or filter."
        )

    else:

        edited_df = st.data_editor(
            filtered_df,
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            key=f"editor_{selected_page}",
            height=550
        )

        # Update the underlying sheet only when no filters are active.
        # This prevents filtered views from accidentally deleting hidden rows.

        filters_are_active = (
            bool(search_text.strip())
            or selected_filter_column != "No Filter"
        )

        if not filters_are_active:

            st.session_state.workbook_data[selected_page] = (
                edited_df.copy()
            )

        else:

            st.caption(
                "Editing is available in the filtered view, "
                "but changes are saved to the workbook only "
                "when the search and filters are cleared."
            )

    st.caption(
        "Tip: Clear Search and Filter Column to edit the complete sheet."
    )


# %% 14. SUMMARY DASHBOARD
# Purpose: Display payment status and monthly invoice summaries.

with summary_tab:

    st.subheader("Invoice Summary")

    summary_df = current_df.copy()

    if summary_df.empty:

        st.info("No invoice records are available.")

    else:

        summary_columns = st.columns(2)

        # Payment status summary.

        with summary_columns[0]:

            st.markdown("#### Payment Status")

            if "Payment Status" in summary_df.columns:

                payment_summary = (
                    summary_df["Payment Status"]
                    .fillna("Not Specified")
                    .astype(str)
                    .value_counts()
                    .reset_index()
                )

                payment_summary.columns = [
                    "Payment Status",
                    "Record Count"
                ]

                st.dataframe(
                    payment_summary,
                    use_container_width=True,
                    hide_index=True
                )

            else:

                st.info(
                    "Payment Status column is not available."
                )

        # Monthly summary.

        with summary_columns[1]:

            st.markdown("#### Monthly Summary")

            month_column = next(
                (
                    column
                    for column in summary_df.columns
                    if str(column).strip().lower()
                    in [
                        "month of expense",
                        "month",
                        "invoice month"
                    ]
                ),
                None
            )

            if month_column:

                monthly_summary = (
                    summary_df[month_column]
                    .fillna("Not Specified")
                    .astype(str)
                    .value_counts()
                    .reset_index()
                )

                monthly_summary.columns = [
                    "Month",
                    "Record Count"
                ]

                st.dataframe(
                    monthly_summary,
                    use_container_width=True,
                    hide_index=True
                )

            else:

                st.info(
                    "A month-related column is not available."
                )


# %% 15. EXCEL WORKBOOK DOWNLOAD
# Purpose: Export the updated workbook with all available sheets.

st.divider()

st.subheader("📥 Download Updated Workbook")

try:

    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        for sheet_name, sheet_df in (
            st.session_state.workbook_data.items()
        ):

            sheet_df.to_excel(
                writer,
                sheet_name=sheet_name[:31],
                index=False
            )

    output.seek(0)

    download_name = (
        "Updated_Invoice_Status_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
        + ".xlsx"
    )

    st.download_button(
        label="⬇️ Download Updated Excel Workbook",
        data=output.getvalue(),
        file_name=download_name,
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        use_container_width=True
    )

except Exception as error:

    st.error(
        f"Unable to prepare Excel download: {error}"
    )


# %% 16. APPLICATION FOOTER
# Purpose: Display application information.

st.divider()

st.caption(
    "Invoice Status Application | Built with Python, "
    "Streamlit and Pandas"
)
```

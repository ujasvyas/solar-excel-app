import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import io
import re


# =========================================================
# PAGE CONFIG
# =========================================================

st.set_page_config(
    page_title="Excel Analytics Dashboard",
    page_icon="📊",
    layout="wide"
)


# =========================================================
# GREEN THEME CSS
# =========================================================

st.markdown("""
<style>

.stApp {
    background-color: #f3f8f3;
}

[data-testid="stSidebar"] {
    background-color: #2e7d32;
}

[data-testid="stSidebar"] * {
    color: white !important;
}

[data-testid="stSidebar"] .stRadio label {
    color: white !important;
}

[data-testid="stSidebar"] input {
    color: black !important;
}

/* =====================================================
   UPLOAD BUTTON / UPLOAD BOX
   ===================================================== */

[data-testid="stSidebar"] [data-testid="stFileUploader"] {
    background-color: white !important;
    padding: 10px !important;
    border-radius: 10px !important;
    margin-top: 5px !important;
}

[data-testid="stSidebar"] [data-testid="stFileUploader"] * {
    color: #111111 !important;
}

[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {
    background-color: white !important;
    border: 2px dashed #2e7d32 !important;
    border-radius: 8px !important;
}

[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button {
    background-color: #2e7d32 !important;
    color: white !important;
    border: none !important;
    border-radius: 6px !important;
    font-weight: 600 !important;
}

[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button:hover {
    background-color: #1b5e20 !important;
    color: white !important;
}

h1, h2, h3, h4, h5, h6 {
    color: #1b5e20;
}

p, label, span, div {
    color: #111111;
}

[data-testid="stSidebar"] p,
[data-testid="stSidebar"] label,
[data-testid="stSidebar"] span,
[data-testid="stSidebar"] div {
    color: white;
}

.stButton > button {
    background-color: #2e7d32;
    color: white !important;
    border: none;
    border-radius: 8px;
    font-weight: 600;
}

.stButton > button:hover {
    background-color: #1b5e20;
    color: white !important;
}

.stDownloadButton > button {
    background-color: #2e7d32;
    color: white !important;
}

[data-testid="stMetric"] {
    background-color: white;
    border-left: 5px solid #2e7d32;
    padding: 12px;
    border-radius: 8px;
}

[data-testid="stMetricValue"] {
    color: #1b5e20 !important;
}

[data-testid="stMetricLabel"] {
    color: #111111 !important;
}

.stSelectbox label,
.stMultiSelect label,
.stDateInput label,
.stNumberInput label {
    color: #111111 !important;
    font-weight: 600;
}

</style>
""", unsafe_allow_html=True)


# =========================================================
# TITLE
# =========================================================

st.title("📊 Excel Analytics Dashboard")

st.caption(
    "Upload Excel/CSV → Select Sheet → Select Header → "
    "Clean Data → Analyze Sales, Rate, Products & Representatives"
)


# =========================================================
# SESSION STATE
# =========================================================

if "df" not in st.session_state:
    st.session_state.df = None

if "cleaned_df" not in st.session_state:
    st.session_state.cleaned_df = None

if "uploaded_file_name" not in st.session_state:
    st.session_state.uploaded_file_name = None


# =========================================================
# COLUMN ALIASES
# =========================================================

COLUMN_ALIASES = {

    "Invoice_Date": [
        "invoice date",
        "invoice_date",
        "inv date",
        "inv_date",
        "bill date",
        "bill_date",
        "date",
        "invoice dt",
        "inv dt",
        "bill dt"
    ],

    "Invoice_No": [
        "invoice no",
        "invoice number",
        "invoice_no",
        "inv no",
        "inv number",
        "bill no",
        "bill number",
        "invoice"
    ],

    "Customer": [
        "customer",
        "customer name",
        "party",
        "party name",
        "client",
        "client name",
        "buyer",
        "dealer",
        "customer_name"
    ],

    "Product": [
        "product",
        "product name",
        "item",
        "item name",
        "item description",
        "material",
        "material name",
        "product_name"
    ],

    "Category": [
        "category",
        "product category",
        "item category",
        "group",
        "item group",
        "product group"
    ],

    "Quantity": [
        "qty",
        "quantity",
        "sales qty",
        "sales quantity",
        "qty sold",
        "quantity sold"
    ],

    "Rate": [
        "rate",
        "price",
        "sales rate",
        "selling rate",
        "unit price",
        "unit rate",
        "price per unit",
        "rate/unit"
    ],

    "Amount": [
        "amount",
        "sales amount",
        "net amount",
        "total amount",
        "invoice amount",
        "net value",
        "total value",
        "sales value",
        "value"
    ],

    "Representative": [
        "representative",
        "representative name",
        "sales representative",
        "sales rep",
        "sales rep name",
        "salesperson",
        "sales person",
        "sales person name",
        "employee",
        "employee name",
        "sales executive",
        "executive",
        "salesman",
        "salesman name"
    ],

    "Region": [
        "region",
        "area",
        "territory",
        "zone",
        "district",
        "city"
    ]
}


# =========================================================
# NORMALIZE COLUMN NAME
# =========================================================

def normalize_column_name(column):

    column = str(column).strip().lower()

    column = re.sub(
        r"[^a-z0-9]+",
        " ",
        column
    )

    return column.strip()


# =========================================================
# DETECT COLUMNS
# =========================================================

def detect_columns(df):

    detected = {}

    normalized_columns = {
        col: normalize_column_name(col)
        for col in df.columns
    }

    for standard_name, aliases in COLUMN_ALIASES.items():

        normalized_aliases = [
            normalize_column_name(alias)
            for alias in aliases
        ]

        found_column = None

        # Exact match
        for actual_column, normalized in normalized_columns.items():

            if normalized in normalized_aliases:

                found_column = actual_column
                break

        # Partial match
        if found_column is None:

            for actual_column, normalized in normalized_columns.items():

                for alias in normalized_aliases:

                    if (
                        alias in normalized
                        or normalized in alias
                    ):

                        found_column = actual_column
                        break

                if found_column:
                    break

        detected[standard_name] = found_column

    return detected


# =========================================================
# CLEAN DATA
# =========================================================

def clean_data(df, mapping):

    df = df.copy()

    # -----------------------------------------------------
    # CLEAN COLUMN NAMES
    # -----------------------------------------------------

    df.columns = (
        df.columns
        .astype(str)
        .str.strip()
    )

    # -----------------------------------------------------
    # FILL DOWN FIRST 6 COLUMNS
    # -----------------------------------------------------

    first_6_columns = df.columns[:6]

    if len(first_6_columns) > 0:

        df[first_6_columns] = (
            df[first_6_columns].ffill()
        )

    # -----------------------------------------------------
    # RENAME MAPPED COLUMNS
    # -----------------------------------------------------

    rename_dict = {}

    for standard_name, actual_column in mapping.items():

        if (
            actual_column
            and actual_column in df.columns
        ):

            rename_dict[actual_column] = standard_name

    df = df.rename(
        columns=rename_dict
    )

    # -----------------------------------------------------
    # REMOVE EMPTY ROWS
    # -----------------------------------------------------

    df = df.dropna(
        how="all"
    )

    # -----------------------------------------------------
    # REMOVE DUPLICATES
    # -----------------------------------------------------

    df = df.drop_duplicates()

    # -----------------------------------------------------
    # CLEAN TEXT COLUMNS
    # -----------------------------------------------------

    text_columns = [
        "Invoice_No",
        "Customer",
        "Product",
        "Category",
        "Representative",
        "Region"
    ]

    for col in text_columns:

        if col in df.columns:

            df[col] = (
                df[col]
                .astype(str)
                .str.strip()
            )

            df[col] = df[col].replace(
                [
                    "nan",
                    "None",
                    "",
                    "NaN"
                ],
                np.nan
            )

    # -----------------------------------------------------
    # REMOVE BLANK PRODUCT ROWS
    # -----------------------------------------------------

    if "Product" in df.columns:

        df = df[
            df["Product"].notna()
            &
            (
                df["Product"]
                .astype(str)
                .str.strip()
                != ""
            )
        ].copy()

    # -----------------------------------------------------
    # DATE CONVERSION
    # -----------------------------------------------------

    if "Invoice_Date" in df.columns:

        df["Invoice_Date"] = pd.to_datetime(
            df["Invoice_Date"],
            errors="coerce",
            dayfirst=True
        )

    # -----------------------------------------------------
    # NUMERIC CONVERSION
    # -----------------------------------------------------

    numeric_columns = [
        "Quantity",
        "Rate",
        "Amount"
    ]

    for col in numeric_columns:

        if col in df.columns:

            df[col] = (
                df[col]
                .astype(str)
                .str.replace(
                    ",",
                    "",
                    regex=False
                )
                .str.replace(
                    "₹",
                    "",
                    regex=False
                )
                .str.replace(
                    "$",
                    "",
                    regex=False
                )
                .str.strip()
            )

            df[col] = pd.to_numeric(
                df[col],
                errors="coerce"
            )

    # -----------------------------------------------------
    # REMOVE AMOUNT = 0
    # -----------------------------------------------------

    if "Amount" in df.columns:

        df = df[
            df["Amount"] != 0
        ].copy()

    # -----------------------------------------------------
    # CALCULATE AMOUNT
    # -----------------------------------------------------

    if (
        "Amount" not in df.columns
        and "Quantity" in df.columns
        and "Rate" in df.columns
    ):

        df["Amount"] = (
            df["Quantity"]
            * df["Rate"]
        )

    # -----------------------------------------------------
    # CALCULATE RATE
    # -----------------------------------------------------

    if (
        "Rate" not in df.columns
        and "Amount" in df.columns
        and "Quantity" in df.columns
    ):

        df["Rate"] = np.where(
            df["Quantity"] != 0,
            df["Amount"] / df["Quantity"],
            np.nan
        )

    # -----------------------------------------------------
    # DELETE NARRATION
    # -----------------------------------------------------

    narration_columns = []

    for col in df.columns:

        if (
            normalize_column_name(col)
            == "narration"
        ):

            narration_columns.append(col)

    if narration_columns:

        df = df.drop(
            columns=narration_columns
        )

    return df


# =========================================================
# MONEY FORMAT
# =========================================================

def money(value):

    if pd.isna(value):

        return "₹0"

    if abs(value) >= 10000000:

        return f"₹{value / 10000000:.2f} Cr"

    elif abs(value) >= 100000:

        return f"₹{value / 100000:.2f} L"

    elif abs(value) >= 1000:

        return f"₹{value / 1000:.2f} K"

    else:

        return f"₹{value:,.0f}"


# =========================================================
# CREATE MONTHLY DATA
# =========================================================

def create_monthly_sales(data):

    if (
        "Invoice_Date" not in data.columns
        or "Amount" not in data.columns
    ):
        return pd.DataFrame()

    temp = data.dropna(
        subset=["Invoice_Date"]
    ).copy()

    if temp.empty:
        return pd.DataFrame()

    temp["Month_Period"] = (
        temp["Invoice_Date"]
        .dt.to_period("M")
    )

    monthly = (
        temp
        .groupby("Month_Period")["Amount"]
        .sum()
        .reset_index()
    )

    monthly["Month"] = (
        monthly["Month_Period"]
        .dt.strftime("%b %Y")
    )

    return monthly


# =========================================================
# CREATE MONTHLY RATE
# =========================================================

def create_monthly_rate(data):

    if (
        "Invoice_Date" not in data.columns
        or "Rate" not in data.columns
    ):
        return pd.DataFrame()

    temp = data.dropna(
        subset=["Invoice_Date"]
    ).copy()

    if temp.empty:
        return pd.DataFrame()

    temp["Month_Period"] = (
        temp["Invoice_Date"]
        .dt.to_period("M")
    )

    monthly = (
        temp
        .groupby("Month_Period")["Rate"]
        .mean()
        .reset_index()
    )

    monthly["Month"] = (
        monthly["Month_Period"]
        .dt.strftime("%b %Y")
    )

    return monthly


# =========================================================
# GREEN BAR CHART
# =========================================================

def green_bar(
    data,
    x,
    y,
    title,
    orientation=None
):

    if orientation == "h":

        fig = px.bar(
            data,
            x=x,
            y=y,
            orientation="h",
            title=title,
            text=x
        )

    else:

        fig = px.bar(
            data,
            x=x,
            y=y,
            title=title,
            text=y
        )

    fig.update_traces(
        marker_color="#2e7d32",
        textfont_color="black",
        textposition="outside"
    )

    fig.update_layout(
        font=dict(
            color="black"
        ),
        title_font=dict(
            color="#111111"
        ),
        plot_bgcolor="white",
        paper_bgcolor="white"
    )

    return fig


# =========================================================
# GREEN LINE CHART
# =========================================================

def green_line(
    data,
    x,
    y,
    title,
    money_label=False
):

    if money_label:

        labels = [
            money(v)
            for v in data[y]
        ]

    else:

        labels = [
            f"{v:,.2f}"
            if isinstance(v, (int, float, np.integer, np.floating))
            else str(v)
            for v in data[y]
        ]

    fig = go.Figure()

    fig.add_trace(
        go.Scatter(
            x=data[x],
            y=data[y],
            mode="lines+markers+text",
            text=labels,
            textposition="top center",
            line=dict(
                color="#2e7d32",
                width=3
            ),
            marker=dict(
                color="#2e7d32",
                size=8
            ),
            textfont=dict(
                color="black"
            )
        )
    )

    fig.update_layout(
        title=title,
        font=dict(
            color="black"
        ),
        title_font=dict(
            color="#111111"
        ),
        plot_bgcolor="white",
        paper_bgcolor="white",
        xaxis=dict(
            title="Month",
            type="category"
        ),
        yaxis=dict(
            title=""
        )
    )

    return fig


# =========================================================
# CALCULATE METRICS
# =========================================================

def calculate_metrics(data):

    total_sales = (
        data["Amount"].sum()
        if "Amount" in data.columns
        else 0
    )

    total_quantity = (
        data["Quantity"].sum()
        if "Quantity" in data.columns
        else 0
    )

    total_invoices = (
        data["Invoice_No"].nunique()
        if "Invoice_No" in data.columns
        else len(data)
    )

    avg_rate = (
        data["Rate"].mean()
        if "Rate" in data.columns
        else 0
    )

    products = (
        data["Product"].nunique()
        if "Product" in data.columns
        else 0
    )

    return (
        total_sales,
        total_quantity,
        total_invoices,
        avg_rate,
        products
    )


# =========================================================
# SIDEBAR - FILE UPLOAD
# =========================================================

st.sidebar.header("📁 Upload Data")

uploaded_file = st.sidebar.file_uploader(
    "Upload Excel / CSV File",
    type=[
        "xlsx",
        "xls",
        "csv"
    ],
    help="Upload your Excel or CSV file here."
)


# =========================================================
# READ UPLOADED FILE
# =========================================================

if uploaded_file:

    try:

        # -------------------------------------------------
        # CSV
        # -------------------------------------------------

        if uploaded_file.name.lower().endswith(".csv"):

            df = pd.read_csv(
                uploaded_file
            )

            if (
                st.session_state.uploaded_file_name
                != uploaded_file.name
            ):

                st.session_state.cleaned_df = None

            st.session_state.df = df

            st.session_state.uploaded_file_name = (
                uploaded_file.name
            )

        # -------------------------------------------------
        # EXCEL
        # -------------------------------------------------

        else:

            excel_file = pd.ExcelFile(
                uploaded_file
            )

            sheet_names = (
                excel_file.sheet_names
            )

            st.sidebar.subheader(
                "📄 Excel Sheet"
            )

            selected_sheet = st.sidebar.selectbox(
                "Select Sheet",
                sheet_names
            )

            header_row = st.sidebar.number_input(
                "Header Row Number",
                min_value=1,
                value=7,
                step=1
            )

            df = pd.read_excel(
                uploaded_file,
                sheet_name=selected_sheet,
                header=header_row - 1
            )

            st.session_state.df = df

            st.session_state.uploaded_file_name = (
                uploaded_file.name
            )

    except Exception as e:

        st.error(
            f"Error reading file: {e}"
        )


# =========================================================
# NO FILE
# =========================================================

if st.session_state.df is None:

    st.info(
        "👈 Please upload an Excel or CSV file."
    )

    st.markdown("""
    ### What this application does

    **1. Upload Excel / CSV**

    **2. Select Excel Sheet**

    **3. Select Header Row**

    **4. Automatically detect columns**

    **5. Fill down first 6 columns**

    **6. Remove blank Item Name rows**

    **7. Remove Amount = 0 rows**

    **8. Delete Narration column**

    **9. Analyze Sales**

    **10. Analyze Rate**

    **11. Analyze Products**

    **12. Analyze Representatives**

    **13. Download cleaned Excel**
    """)

    st.stop()


# =========================================================
# RAW DATA
# =========================================================

df = st.session_state.df


# =========================================================
# UPLOADED DATA PREVIEW
# =========================================================

with st.expander(
    "📄 Uploaded Data Preview"
):

    col1, col2, col3 = st.columns(3)

    col1.metric(
        "Rows",
        f"{len(df):,}"
    )

    col2.metric(
        "Columns",
        len(df.columns)
    )

    col3.metric(
        "Duplicate Rows",
        int(df.duplicated().sum())
    )

    st.dataframe(
        df.head(20),
        use_container_width=True
    )


# =========================================================
# COLUMN MAPPING
# =========================================================

st.header(
    "🔧 Column Mapping"
)

detected = detect_columns(
    df
)

mapping = {}

standard_columns = [
    "Invoice_Date",
    "Invoice_No",
    "Customer",
    "Product",
    "Category",
    "Quantity",
    "Rate",
    "Amount",
    "Representative",
    "Region"
]


for i in range(
    0,
    len(standard_columns),
    2
):

    col1, col2 = st.columns(2)

    for ui_col, standard_name in zip(
        [col1, col2],
        standard_columns[i:i + 2]
    ):

        options = [
            "-- Not Available --"
        ] + list(df.columns)

        detected_value = (
            detected.get(
                standard_name
            )
        )

        if (
            detected_value
            in df.columns
        ):

            default_index = (
                options.index(
                    detected_value
                )
            )

        else:

            default_index = 0

        selected = ui_col.selectbox(
            standard_name.replace(
                "_",
                " "
            ),
            options,
            index=default_index,
            key=f"mapping_{standard_name}"
        )

        if selected != "-- Not Available --":

            mapping[
                standard_name
            ] = selected

        else:

            mapping[
                standard_name
            ] = None


# =========================================================
# CLEAN DATA BUTTON
# =========================================================

if st.button(
    "🧹 Clean & Prepare Data",
    type="primary",
    use_container_width=True
):

    try:

        cleaned = clean_data(
            df,
            mapping
        )

        st.session_state.cleaned_df = (
            cleaned
        )

        st.success(
            "Data cleaned successfully!"
        )

        st.info(
            f"Final rows: {len(cleaned):,}"
        )

    except Exception as e:

        st.error(
            f"Cleaning error: {e}"
        )


# =========================================================
# STOP IF NOT CLEANED
# =========================================================

if st.session_state.cleaned_df is None:

    st.warning(
        "Please click **Clean & Prepare Data**."
    )

    st.stop()


# =========================================================
# CLEANED DATA
# =========================================================

df = (
    st.session_state.cleaned_df
)


# =========================================================
# DATA QUALITY REPORT
# =========================================================

with st.expander(
    "🧹 Data Quality Report"
):

    q1, q2, q3, q4 = st.columns(4)

    q1.metric(
        "Rows",
        f"{len(df):,}"
    )

    q2.metric(
        "Columns",
        len(df.columns)
    )

    q3.metric(
        "Duplicates",
        int(df.duplicated().sum())
    )

    q4.metric(
        "Missing Values",
        int(
            df.isnull()
            .sum()
            .sum()
        )
    )

    quality = pd.DataFrame({

        "Column": df.columns,

        "Missing Values": [
            int(
                df[c]
                .isnull()
                .sum()
            )
            for c in df.columns
        ],

        "Missing %": [
            round(
                df[c]
                .isnull()
                .mean()
                * 100,
                2
            )
            for c in df.columns
        ]

    })

    st.dataframe(
        quality,
        use_container_width=True
    )


# =========================================================
# SIDEBAR NAVIGATION
# =========================================================

st.sidebar.markdown("---")

page = st.sidebar.radio(
    "📊 Dashboard",
    [
        "Overview",
        "Sales Analysis",
        "Rate Analysis",
        "Product Analysis",
        "Representative Analysis",
        "Data Table"
    ]
)


# =========================================================
# REPRESENTATIVE FILTER
# =========================================================

representative_filter = []

if "Representative" in df.columns:

    st.sidebar.markdown("---")

    st.sidebar.subheader(
        "👤 Representative Filter"
    )

    representatives = sorted(
        df["Representative"]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )

    representative_filter = st.sidebar.multiselect(
        "Select Representative",
        representatives,
        default=[]
    )


# =========================================================
# DATE FILTER
# =========================================================

if "Invoice_Date" in df.columns:

    valid_dates = (
        df["Invoice_Date"]
        .dropna()
    )

    if len(valid_dates) > 0:

        min_date = (
            valid_dates
            .min()
            .date()
        )

        max_date = (
            valid_dates
            .max()
            .date()
        )

        st.sidebar.markdown(
            "---"
        )

        st.sidebar.subheader(
            "📅 Invoice Date Filter"
        )

        selected_dates = (
            st.sidebar.date_input(
                "Select Date Range",
                value=(
                    min_date,
                    max_date
                ),
                min_value=min_date,
                max_value=max_date
            )
        )

        if (
            isinstance(
                selected_dates,
                tuple
            )
            and len(selected_dates) == 2
        ):

            start_date = pd.to_datetime(
                selected_dates[0]
            )

            end_date = (
                pd.to_datetime(
                    selected_dates[1]
                )
                + pd.Timedelta(
                    days=1
                )
            )

            filtered_df = df[
                (
                    df["Invoice_Date"]
                    >= start_date
                )
                &
                (
                    df["Invoice_Date"]
                    < end_date
                )
            ].copy()

        else:

            filtered_df = df.copy()

    else:

        filtered_df = df.copy()

else:

    filtered_df = df.copy()


# =========================================================
# APPLY REPRESENTATIVE FILTER
# =========================================================

if (
    representative_filter
    and "Representative" in filtered_df.columns
):

    filtered_df = filtered_df[
        filtered_df["Representative"]
        .astype(str)
        .isin(representative_filter)
    ].copy()


# =========================================================
# OVERVIEW
# =========================================================

if page == "Overview":

    st.header(
        "📊 Overview"
    )

    (
        total_sales,
        total_quantity,
        total_invoices,
        avg_rate,
        products
    ) = calculate_metrics(
        filtered_df
    )

    c1, c2, c3, c4, c5 = (
        st.columns(5)
    )

    c1.metric(
        "💰 Total Sales",
        money(total_sales)
    )

    c2.metric(
        "📦 Total Quantity",
        f"{total_quantity:,.0f}"
    )

    c3.metric(
        "🧾 Invoices",
        f"{total_invoices:,}"
    )

    c4.metric(
        "📈 Average Rate",
        money(avg_rate)
    )

    c5.metric(
        "📦 Products",
        f"{products:,}"
    )

    st.markdown("---")

    # MONTHLY SALES TREND

    monthly_sales = create_monthly_sales(
        filtered_df
    )

    if not monthly_sales.empty:

        fig = green_line(
            monthly_sales,
            "Month",
            "Amount",
            "Monthly Sales Trend",
            money_label=True
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )

    col1, col2 = st.columns(2)

    # TOP PRODUCTS

    if (
        "Product" in filtered_df.columns
        and "Amount" in filtered_df.columns
    ):

        top_products = (
            filtered_df
            .groupby(
                "Product"
            )["Amount"]
            .sum()
            .nlargest(10)
            .reset_index()
        )

        fig = green_bar(
            top_products,
            "Amount",
            "Product",
            "Top 10 Products by Sales",
            "h"
        )

        col1.plotly_chart(
            fig,
            use_container_width=True
        )

    # TOP CUSTOMERS

    if (
        "Customer" in filtered_df.columns
        and "Amount" in filtered_df.columns
    ):

        top_customers = (
            filtered_df
            .groupby(
                "Customer"
            )["Amount"]
            .sum()
            .nlargest(10)
            .reset_index()
        )

        fig = green_bar(
            top_customers,
            "Customer",
            "Amount",
            "Top 10 Customers"
        )

        col2.plotly_chart(
            fig,
            use_container_width=True
        )


# =========================================================
# SALES ANALYSIS
# =========================================================

elif page == "Sales Analysis":

    st.header(
        "💰 Sales Analysis"
    )

    if "Amount" not in filtered_df.columns:

        st.error(
            "Amount column is required."
        )

    else:

        total_sales = (
            filtered_df["Amount"]
            .sum()
        )

        total_quantity = (
            filtered_df["Quantity"].sum()
            if "Quantity" in filtered_df.columns
            else 0
        )

        invoices = (
            filtered_df["Invoice_No"].nunique()
            if "Invoice_No" in filtered_df.columns
            else len(filtered_df)
        )

        avg_invoice = (
            total_sales / invoices
            if invoices > 0
            else 0
        )

        c1, c2, c3, c4 = (
            st.columns(4)
        )

        c1.metric(
            "Total Sales",
            money(total_sales)
        )

        c2.metric(
            "Quantity",
            f"{total_quantity:,.0f}"
        )

        c3.metric(
            "Invoices",
            f"{invoices:,}"
        )

        c4.metric(
            "Average Invoice",
            money(avg_invoice)
        )

        st.markdown("---")

        # MONTHLY SALES

        monthly_sales = create_monthly_sales(
            filtered_df
        )

        if not monthly_sales.empty:

            fig = green_bar(
                monthly_sales,
                "Month",
                "Amount",
                "Monthly Sales"
            )

            st.plotly_chart(
                fig,
                use_container_width=True
            )

        col1, col2 = st.columns(2)

        # CUSTOMER SALES

        if "Customer" in filtered_df.columns:

            customer_sales = (
                filtered_df
                .groupby(
                    "Customer"
                )["Amount"]
                .sum()
                .nlargest(10)
                .reset_index()
            )

            fig = green_bar(
                customer_sales,
                "Customer",
                "Amount",
                "Top 10 Customers"
            )

            col1.plotly_chart(
                fig,
                use_container_width=True
            )

        # REPRESENTATIVE SALES

        if "Representative" in filtered_df.columns:

            employee_sales = (
                filtered_df
                .groupby(
                    "Representative"
                )["Amount"]
                .sum()
                .nlargest(10)
                .reset_index()
            )

            fig = green_bar(
                employee_sales,
                "Representative",
                "Amount",
                "Top 10 Representatives"
            )

            col2.plotly_chart(
                fig,
                use_container_width=True
            )


# =========================================================
# RATE ANALYSIS
# =========================================================

elif page == "Rate Analysis":

    st.header(
        "📈 Rate Analysis"
    )

    if "Rate" not in filtered_df.columns:

        st.error(
            "Rate column is required."
        )

    else:

        avg_rate = (
            filtered_df["Rate"]
            .mean()
        )

        min_rate = (
            filtered_df["Rate"]
            .min()
        )

        max_rate = (
            filtered_df["Rate"]
            .max()
        )

        median_rate = (
            filtered_df["Rate"]
            .median()
        )

        c1, c2, c3, c4 = (
            st.columns(4)
        )

        c1.metric(
            "Average Rate",
            money(avg_rate)
        )

        c2.metric(
            "Minimum Rate",
            money(min_rate)
        )

        c3.metric(
            "Maximum Rate",
            money(max_rate)
        )

        c4.metric(
            "Median Rate",
            money(median_rate)
        )

        st.markdown("---")

        # MONTHLY RATE TREND

        monthly_rate = create_monthly_rate(
            filtered_df
        )

        if not monthly_rate.empty:

            fig = green_line(
                monthly_rate,
                "Month",
                "Rate",
                "Monthly Average Rate"
            )

            st.plotly_chart(
                fig,
                use_container_width=True
            )

        # PRODUCT RATE

        if "Product" in filtered_df.columns:

            product_rate = (
                filtered_df
                .groupby(
                    "Product"
                )["Rate"]
                .mean()
                .nlargest(15)
                .reset_index()
            )

            fig = green_bar(
                product_rate,
                "Rate",
                "Product",
                "Top 15 Products by Average Rate",
                "h"
            )

            st.plotly_chart(
                fig,
                use_container_width=True
            )


# =========================================================
# PRODUCT ANALYSIS
# =========================================================

elif page == "Product Analysis":

    st.header(
        "📦 Product Analysis"
    )

    if "Product" not in filtered_df.columns:

        st.error(
            "Product column is required."
        )

    else:

        product_count = (
            filtered_df["Product"]
            .nunique()
        )

        c1, c2, c3 = (
            st.columns(3)
        )

        # -------------------------------------------------
        # TOTAL PRODUCTS
        # -------------------------------------------------

        c1.metric(
            "Total Products",
            f"{product_count:,}"
        )

        # -------------------------------------------------
        # CHANGED ONLY:
        # TOP PRODUCT BY QUANTITY -> SHOW VALUE
        # -------------------------------------------------

        if "Quantity" in filtered_df.columns:

            quantity_group = (
                filtered_df
                .groupby(
                    "Product"
                )["Quantity"]
                .sum()
            )

            if not quantity_group.empty:

                top_product_quantity_value = (
                    quantity_group.max()
                )

                c2.metric(
                    "Top Product by Quantity",
                    f"{top_product_quantity_value:,.0f}"
                )

        # -------------------------------------------------
        # CHANGED ONLY:
        # TOP PRODUCT BY SALES -> SHOW VALUE
        # -------------------------------------------------

        if "Amount" in filtered_df.columns:

            sales_group = (
                filtered_df
                .groupby(
                    "Product"
                )["Amount"]
                .sum()
            )

            if not sales_group.empty:

                top_product_sales_value = (
                    sales_group.max()
                )

                c3.metric(
                    "Top Product by Sales",
                    money(top_product_sales_value)
                )

        st.markdown("---")

        # PRODUCT SALES

        if "Amount" in filtered_df.columns:

            product_sales = (
                filtered_df
                .groupby(
                    "Product"
                )["Amount"]
                .sum()
                .nlargest(15)
                .reset_index()
            )

            fig = green_bar(
                product_sales,
                "Amount",
                "Product",
                "Top 15 Products by Sales",
                "h"
            )

            st.plotly_chart(
                fig,
                use_container_width=True
            )

        col1, col2 = st.columns(2)

        # PRODUCT QUANTITY

        if "Quantity" in filtered_df.columns:

            product_qty = (
                filtered_df
                .groupby(
                    "Product"
                )["Quantity"]
                .sum()
                .nlargest(10)
                .reset_index()
            )

            fig = green_bar(
                product_qty,
                "Product",
                "Quantity",
                "Top 10 Products by Quantity"
            )

            col1.plotly_chart(
                fig,
                use_container_width=True
            )

        # PRODUCT RATE

        if "Rate" in filtered_df.columns:

            product_rate = (
                filtered_df
                .groupby(
                    "Product"
                )["Rate"]
                .mean()
                .nlargest(10)
                .reset_index()
            )

            fig = green_bar(
                product_rate,
                "Product",
                "Rate",
                "Top 10 Products by Average Rate"
            )

            col2.plotly_chart(
                fig,
                use_container_width=True
            )

        # PRODUCT SUMMARY

        summary_dict = {}

        if "Quantity" in filtered_df.columns:

            summary_dict["Quantity"] = (
                filtered_df
                .groupby(
                    "Product"
                )["Quantity"]
                .sum()
            )

        if "Rate" in filtered_df.columns:

            summary_dict["Average Rate"] = (
                filtered_df
                .groupby(
                    "Product"
                )["Rate"]
                .mean()
            )

        if "Amount" in filtered_df.columns:

            summary_dict["Sales"] = (
                filtered_df
                .groupby(
                    "Product"
                )["Amount"]
                .sum()
            )

        if summary_dict:

            product_summary = (
                pd.DataFrame(
                    summary_dict
                )
                .reset_index()
            )

            st.subheader(
                "Product Summary"
            )

            st.dataframe(
                product_summary,
                use_container_width=True
            )


# =========================================================
# REPRESENTATIVE ANALYSIS
# =========================================================

elif page == "Representative Analysis":

    st.header(
        "👤 Representative Analysis"
    )

    if "Representative" not in filtered_df.columns:

        st.error(
            "Representative column is required."
        )

    else:

        representative_count = (
            filtered_df["Representative"]
            .nunique()
        )

        total_sales = (
            filtered_df["Amount"].sum()
            if "Amount" in filtered_df.columns
            else 0
        )

        total_quantity = (
            filtered_df["Quantity"].sum()
            if "Quantity" in filtered_df.columns
            else 0
        )

        c1, c2, c3 = st.columns(3)

        c1.metric(
            "Representatives",
            f"{representative_count:,}"
        )

        c2.metric(
            "Total Sales",
            money(total_sales)
        )

        c3.metric(
            "Total Quantity",
            f"{total_quantity:,.0f}"
        )

        st.markdown("---")

        # REPRESENTATIVE SALES

        if "Amount" in filtered_df.columns:

            representative_sales = (
                filtered_df
                .groupby(
                    "Representative"
                )["Amount"]
                .sum()
                .sort_values(
                    ascending=False
                )
                .reset_index()
            )

            fig = green_bar(
                representative_sales,
                "Amount",
                "Representative",
                "Sales by Representative",
                "h"
            )

            st.plotly_chart(
                fig,
                use_container_width=True
            )

        col1, col2 = st.columns(2)

        # REPRESENTATIVE QUANTITY

        if "Quantity" in filtered_df.columns:

            representative_qty = (
                filtered_df
                .groupby(
                    "Representative"
                )["Quantity"]
                .sum()
                .sort_values(
                    ascending=False
                )
                .reset_index()
            )

            fig = green_bar(
                representative_qty,
                "Representative",
                "Quantity",
                "Quantity by Representative"
            )

            col1.plotly_chart(
                fig,
                use_container_width=True
            )

        # REPRESENTATIVE AVERAGE RATE

        if "Rate" in filtered_df.columns:

            representative_rate = (
                filtered_df
                .groupby(
                    "Representative"
                )["Rate"]
                .mean()
                .sort_values(
                    ascending=False
                )
                .reset_index()
            )

            fig = green_bar(
                representative_rate,
                "Representative",
                "Rate",
                "Average Rate by Representative"
            )

            col2.plotly_chart(
                fig,
                use_container_width=True
            )

        # REPRESENTATIVE MONTHLY SALES

        if (
            "Invoice_Date" in filtered_df.columns
            and "Amount" in filtered_df.columns
        ):

            rep_month = (
                filtered_df
                .dropna(
                    subset=[
                        "Invoice_Date"
                    ]
                )
                .copy()
            )

            if not rep_month.empty:

                rep_month["Month_Period"] = (
                    rep_month["Invoice_Date"]
                    .dt.to_period("M")
                )

                rep_month["Month"] = (
                    rep_month["Month_Period"]
                    .dt.strftime("%b %Y")
                )

                rep_monthly = (
                    rep_month
                    .groupby(
                        [
                            "Month_Period",
                            "Month"
                        ]
                    )["Amount"]
                    .sum()
                    .reset_index()
                    .sort_values(
                        "Month_Period"
                    )
                )

                if not representative_filter:

                    fig = px.line(
                        rep_monthly,
                        x="Month",
                        y="Amount",
                        markers=True,
                        text=[
                            money(v)
                            for v in rep_monthly["Amount"]
                        ],
                        title="Monthly Representative Sales"
                    )

                    fig.update_traces(
                        line=dict(
                            color="#2e7d32",
                            width=3
                        ),
                        marker=dict(
                            color="#2e7d32"
                        ),
                        textposition="top center",
                        textfont=dict(
                            color="black"
                        )
                    )

                    fig.update_layout(
                        font=dict(
                            color="black"
                        ),
                        plot_bgcolor="white",
                        paper_bgcolor="white",
                        xaxis=dict(
                            title="Month",
                            type="category"
                        )
                    )

                    st.plotly_chart(
                        fig,
                        use_container_width=True
                    )

                else:

                    selected_rep_month = (
                        rep_month[
                            rep_month[
                                "Representative"
                            ].isin(
                                representative_filter
                            )
                        ]
                        .groupby(
                            [
                                "Month_Period",
                                "Month",
                                "Representative"
                            ]
                        )["Amount"]
                        .sum()
                        .reset_index()
                        .sort_values(
                            "Month_Period"
                        )
                    )

                    if not selected_rep_month.empty:

                        fig = px.bar(
                            selected_rep_month,
                            x="Month",
                            y="Amount",
                            color="Representative",
                            barmode="group",
                            text="Amount",
                            title="Monthly Sales by Representative"
                        )

                        fig.update_traces(
                            marker_color="#2e7d32",
                            textfont_color="black",
                            textposition="outside"
                        )

                        fig.update_layout(
                            font=dict(
                                color="black"
                            ),
                            plot_bgcolor="white",
                            paper_bgcolor="white",
                            xaxis=dict(
                                title="Month",
                                type="category"
                            ),
                            legend=dict(
                                font=dict(
                                    color="black"
                                )
                            )
                        )

                        st.plotly_chart(
                            fig,
                            use_container_width=True
                        )

        # REPRESENTATIVE SUMMARY

        summary = (
            filtered_df
            .groupby(
                "Representative"
            )
            .agg(
                Sales=(
                    "Amount",
                    "sum"
                ) if "Amount" in filtered_df.columns
                else (
                    "Representative",
                    "count"
                ),

                Quantity=(
                    "Quantity",
                    "sum"
                ) if "Quantity" in filtered_df.columns
                else (
                    "Representative",
                    "count"
                ),

                Average_Rate=(
                    "Rate",
                    "mean"
                ) if "Rate" in filtered_df.columns
                else (
                    "Representative",
                    "count"
                )
            )
            .reset_index()
        )

        st.subheader(
            "Representative Summary"
        )

        st.dataframe(
            summary,
            use_container_width=True
        )


# =========================================================
# DATA TABLE
# =========================================================

elif page == "Data Table":

    st.header(
        "📄 Cleaned Data"
    )

    st.dataframe(
        filtered_df,
        use_container_width=True,
        height=600
    )

    # -----------------------------------------------------
    # CREATE DOWNLOAD EXCEL
    # -----------------------------------------------------

    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        filtered_df.to_excel(
            writer,
            index=False,
            sheet_name="Cleaned_Data"
        )

    output.seek(0)

    original_name = (
        st.session_state
        .uploaded_file_name
    )

    if original_name:

        clean_name = re.sub(
            r"\.(xlsx|xls|csv)$",
            "",
            original_name,
            flags=re.IGNORECASE
        )

        download_name = (
            clean_name
            + "_cleaned.xlsx"
        )

    else:

        download_name = (
            "cleaned_data.xlsx"
        )

    st.download_button(
        label="⬇️ Download Cleaned Excel",
        data=output.getvalue(),
        file_name=download_name,
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        use_container_width=True
    )


# =========================================================
# FOOTER
# =========================================================

st.markdown("---")

st.caption(
    "Excel Analytics Dashboard | "
    "Built with Python, Pandas, Streamlit & Plotly"
)
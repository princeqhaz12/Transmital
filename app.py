import duckdb
import pandas as pd
import plotly.express as px
import streamlit as st
 
 
# ==================================================
# PAGE CONFIGURATION
# ==================================================
 
st.set_page_config(
    page_title="Transmittal Dashboard",
    page_icon="📊",
    layout="wide",
)
 
st.title("Transmittal Data Dashboard")
 
st.caption(
    "Interactive summary by status, discipline, company, "
    "and creation date."
)
 
 
# ==================================================
# DATA LOADING
# ==================================================
 
@st.cache_data
def load_data(file):
    """
    Load and clean the uploaded transmittal Excel file.
 
    Assumption:
    Row 1 contains the report title.
    Row 2 contains the actual column headers.
    """
 
    data = pd.read_excel(
        file,
        header=1,
        engine="openpyxl",
    )
 
    # Clean column headings.
    data.columns = (
        data.columns
        .astype(str)
        .str.replace("\u00a0", " ", regex=False)
        .str.strip()
    )
 
    # Remove completely empty rows.
    data = data.dropna(
        how="all"
    ).copy()
 
    required_columns = {
        "Project Name",
        "Record Number",
        "Transmittal Number",
        "Creation Date",
        "From",
        "To",
        "Discipline",
        "Documents Types",
        "Title",
        "Status",
        "Line Item Count",
    }
 
    missing_columns = sorted(
        required_columns.difference(data.columns)
    )
 
    if missing_columns:
        raise ValueError(
            "Missing required columns: "
            + ", ".join(missing_columns)
        )
 
    # Convert Excel serial dates and normal date values.
    raw_date = data["Creation Date"]
 
    numeric_date = pd.to_numeric(
        raw_date,
        errors="coerce",
    )
 
    excel_date = pd.to_datetime(
        numeric_date,
        unit="D",
        origin="1899-12-30",
        errors="coerce",
    )
 
    text_date = pd.to_datetime(
        raw_date,
        errors="coerce",
    )
 
    data["Creation Date"] = excel_date.fillna(
        text_date
    )
 
    # Convert attachment count to numeric.
    data["Line Item Count"] = pd.to_numeric(
        data["Line Item Count"],
        errors="coerce",
    ).fillna(0)
 
    # Clean text columns.
    text_columns = [
        "Project Name",
        "Sub Project Name",
        "Creator",
        "From",
        "To",
        "Discipline",
        "Documents Types",
        "Status",
        "Record Number",
        "Transmittal Number",
        "Title",
        "Publish Path",
    ]
 
    for column in text_columns:
        if column in data.columns:
            data[column] = (
                data[column]
                .fillna("Not specified")
                .astype(str)
                .str.replace("\u00a0", " ", regex=False)
                .str.strip()
            )
 
    return data
 
 
# ==================================================
# HELPER FUNCTIONS
# ==================================================
 
def sorted_options(dataframe, column_name):
    """Return unique and alphabetically sorted values."""
 
    return sorted(
        dataframe[column_name]
        .dropna()
        .astype(str)
        .str.strip()
        .loc[
            lambda values: (
                values.ne("")
                & values.ne("Not specified")
            )
        ]
        .unique()
        .tolist()
    )
 
 
def normalize_text(series):
    """
    Normalize text for exact matching.
 
    This function:
    - replaces non-breaking spaces
    - removes leading and trailing spaces
    - converts repeated spaces into one space
    - ignores capitalization
    """
 
    return (
        series
        .fillna("")
        .astype(str)
        .str.replace("\u00a0", " ", regex=False)
        .str.strip()
        .str.casefold()
        .str.replace(
            r"\s+",
            " ",
            regex=True,
        )
    )
 
 
def initialize_filter_state(
    minimum_date,
    maximum_date,
):
    """Create default values for all filter widgets."""
 
    defaults = {
        "project_filter": [],
        "status_filter": [],
        "from_filter": [],
        "to_filter": [],
        "discipline_filter": [],
        "record_search": None,
        "transmittal_search": "",
        "title_search": "",
        "creation_date_filter": (
            minimum_date,
            maximum_date,
        ),
    }
 
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value
 
 
def clear_all_filters():
    """Clear every filter and search field."""
 
    # Clear multiselect filters.
    st.session_state["project_filter"] = []
    st.session_state["status_filter"] = []
    st.session_state["from_filter"] = []
    st.session_state["to_filter"] = []
    st.session_state["discipline_filter"] = []
 
    # Clear Record Number autocomplete.
    st.session_state["record_search"] = None
 
    # Clear text search boxes.
    st.session_state["transmittal_search"] = ""
    st.session_state["title_search"] = ""
 
    # Restore the complete date range.
    st.session_state["creation_date_filter"] = (
        st.session_state["minimum_creation_date"],
        st.session_state["maximum_creation_date"],
    )
 
 
# ==================================================
# FILE UPLOAD
# ==================================================
 
with st.sidebar:
    st.header("Configuration")
 
    uploaded_file = st.file_uploader(
        label="Choose the transmittal Excel file",
        type=["xlsx", "xlsm"],
    )
 
 
if uploaded_file is None:
    st.info(
        "Upload 'Transmittal Data (2).xlsx' to begin."
    )
    st.stop()
 
 
try:
    df = load_data(uploaded_file)
 
except Exception as exc:
    st.error(
        f"Unable to read the workbook: {exc}"
    )
    st.stop()
 
 
# ==================================================
# DATE RANGE PREPARATION
# ==================================================
 
valid_dates = df["Creation Date"].dropna()
 
if valid_dates.empty:
    st.error(
        "The uploaded workbook does not contain "
        "any valid Creation Date values."
    )
    st.stop()
 
 
minimum_date = valid_dates.min().date()
maximum_date = valid_dates.max().date()
 
# Store dates for the reset button.
st.session_state["minimum_creation_date"] = minimum_date
st.session_state["maximum_creation_date"] = maximum_date
 
initialize_filter_state(
    minimum_date,
    maximum_date,
)
 
 
# ==================================================
# SEARCH AND FILTERS
# ==================================================
 
st.markdown("---")
st.subheader("Search and Filters")
 
filter_col1, filter_col2, filter_col3, filter_col4 = (
    st.columns(4)
)
 
 
with filter_col1:
    selected_projects = st.multiselect(
        label="Project Name",
        options=sorted_options(
            df,
            "Project Name",
        ),
        placeholder="All projects",
        key="project_filter",
    )
 
 
with filter_col2:
    selected_statuses = st.multiselect(
        label="Status",
        options=sorted_options(
            df,
            "Status",
        ),
        placeholder="All statuses",
        key="status_filter",
    )
 
 
with filter_col3:
    selected_from = st.multiselect(
        label="From",
        options=sorted_options(
            df,
            "From",
        ),
        placeholder="All sending companies",
        key="from_filter",
    )
 
 
with filter_col4:
    selected_to = st.multiselect(
        label="To",
        options=sorted_options(
            df,
            "To",
        ),
        placeholder="All receiving companies",
        key="to_filter",
    )
 
 
search_col1, search_col2, search_col3 = st.columns(3)
 
 
# ==================================================
# RECORD NUMBER AUTOCOMPLETE
# ==================================================
 
with search_col1:
    record_options = sorted_options(
        df,
        "Record Number",
    )
 
    selected_record = st.selectbox(
        label="Search by Record Number",
        options=record_options,
        index=None,
        placeholder="Type to search record number...",
        key="record_search",
    )
 
 
with search_col2:
    transmittal_search = st.text_input(
        label="Search by TR Number",
        placeholder="Enter transmittal number...",
        key="transmittal_search",
    )
 
 
with search_col3:
    title_search = st.text_input(
        label="Search by Title",
        placeholder="Enter title keyword...",
        key="title_search",
    )
 
 
additional_col1, additional_col2 = st.columns(2)
 
 
with additional_col1:
    selected_disciplines = st.multiselect(
        label="Discipline",
        options=sorted_options(
            df,
            "Discipline",
        ),
        placeholder="All disciplines",
        key="discipline_filter",
    )
 
 
with additional_col2:
    selected_dates = st.date_input(
        label="Creation Date Range",
        min_value=minimum_date,
        max_value=maximum_date,
        key="creation_date_filter",
    )
 
 
# ==================================================
# APPLY FILTERS
# ==================================================
 
filtered_df = df.copy()
 
 
if selected_projects:
    filtered_df = filtered_df[
        filtered_df["Project Name"].isin(
            selected_projects
        )
    ]
 
 
if selected_statuses:
    filtered_df = filtered_df[
        filtered_df["Status"].isin(
            selected_statuses
        )
    ]
 
 
if selected_from:
    filtered_df = filtered_df[
        filtered_df["From"].isin(
            selected_from
        )
    ]
 
 
if selected_to:
    filtered_df = filtered_df[
        filtered_df["To"].isin(
            selected_to
        )
    ]
 
 
if selected_disciplines:
    filtered_df = filtered_df[
        filtered_df["Discipline"].isin(
            selected_disciplines
        )
    ]
 
 
# Apply the selected Record Number exactly.
if selected_record is not None:
    filtered_df = filtered_df[
        filtered_df["Record Number"]
        .astype(str)
        .str.strip()
        .eq(str(selected_record).strip())
    ]
 
 
if transmittal_search.strip():
    filtered_df = filtered_df[
        filtered_df["Transmittal Number"]
        .astype(str)
        .str.contains(
            transmittal_search.strip(),
            case=False,
            na=False,
            regex=False,
        )
    ]
 
 
if title_search.strip():
    filtered_df = filtered_df[
        filtered_df["Title"]
        .astype(str)
        .str.contains(
            title_search.strip(),
            case=False,
            na=False,
            regex=False,
        )
    ]
 
 
if (
    selected_dates is not None
    and isinstance(selected_dates, (list, tuple))
    and len(selected_dates) == 2
):
    start_date = pd.Timestamp(
        selected_dates[0]
    )
 
    end_date = pd.Timestamp(
        selected_dates[1]
    )
 
    filtered_df = filtered_df[
        filtered_df["Creation Date"].between(
            start_date,
            end_date + pd.Timedelta(days=1),
            inclusive="left",
        )
    ]
 
 
# ==================================================
# FILTER RESULTS AND CLEAR BUTTON
# ==================================================
 
result_col1, result_col2 = st.columns(
    [4, 1]
)
 
 
with result_col1:
    st.caption(
        f"Showing {len(filtered_df):,} "
        f"of {len(df):,} transmitted records"
    )
 
 
with result_col2:
    st.button(
        label="Clear All Filters",
        on_click=clear_all_filters,
        use_container_width=True,
        type="primary",
    )
 
 
if filtered_df.empty:
    st.warning(
        "No transmittals match the selected filters. "
        "Select different filters or click "
        "'Clear All Filters'."
    )
    st.stop()
 
 
# ==================================================
# KPI CALCULATIONS
# ==================================================
 
# Count every filtered Excel row.
total_transmitted = len(filtered_df)
 
 
# Sum Line Item Count for total attachments.
total_attachments = pd.to_numeric(
    filtered_df["Line Item Count"],
    errors="coerce",
).fillna(0).sum()
 
 
# All classification KPIs read only from Status.
status_text = normalize_text(
    filtered_df["Status"]
)
 
 
# ==================================================
# EXACT STATUS MATCHING
# ==================================================
 
approved_mask = status_text.eq(
    "approved"
)
 
 
approved_with_comment_mask = status_text.isin(
    [
        "approved with comment",
        "approved with comments",
        "approved_with_comment",
        "approved_with_comments",
        "Approved_Comment",
        "Approved_Comment_",
        "Approved with Comments (B)",
    ]
)
 
 
revised_and_resubmit_mask = status_text.isin(
    [
        "revised and resubmit",
        "revise and resubmit",
        "revised & resubmit",
        "revise & resubmit",
        "revised and re-submit",
        "revise and re-submit",
        "revised_and_resubmit",
        "revise_and_resubmit",
    ]
)
 
 
rejected_mask = status_text.isin(
    [
        "rejected",
        "reject",
    ]
)
 
 
review_not_required_mask = status_text.isin(
    [
        "review not required",
        "review is not required",
        "no review required",
        "review_not_required",
        "review_is_not_required",
        "no_review_required",
    ]
)
 
 
# Read only from Status and recognize For_Information.
for_information_mask = status_text.isin(
    [
        "for_information",
        "for information",
    ]
)
 
 
approved_count = int(
    approved_mask.sum()
)
 
 
approved_with_comment_count = int(
    approved_with_comment_mask.sum()
)
 
 
revised_and_resubmit_count = int(
    revised_and_resubmit_mask.sum()
)
 
 
rejected_count = int(
    rejected_mask.sum()
)
 
 
review_not_required_count = int(
    review_not_required_mask.sum()
)
 
 
for_information_count = int(
    for_information_mask.sum()
)
 
 
# ==================================================
# KPI CARDS
# ==================================================
 
st.markdown("---")
st.subheader("Transmittal Summary")
 
kpi_col1, kpi_col2, kpi_col3, kpi_col4 = (
    st.columns(4)
)
 
 
kpi_col1.metric(
    label="Total Transmitted",
    value=f"{total_transmitted:,}",
)
 
 
kpi_col2.metric(
    label="Attachments",
    value=f"{int(total_attachments):,}",
)
 
 
kpi_col3.metric(
    label="Approved",
    value=f"{approved_count:,}",
)
 
 
kpi_col4.metric(
    label="Approved with Comment",
    value=f"{approved_with_comment_count:,}",
)
 
 
kpi_col5, kpi_col6, kpi_col7, kpi_col8 = (
    st.columns(4)
)
 
 
kpi_col5.metric(
    label="Revised and Resubmit",
    value=f"{revised_and_resubmit_count:,}",
)
 
 
kpi_col6.metric(
    label="Rejected",
    value=f"{rejected_count:,}",
)
 
 
kpi_col7.metric(
    label="Review Not Required",
    value=f"{review_not_required_count:,}",
)
 
 
kpi_col8.metric(
    label="For Information",
    value=f"{for_information_count:,}",
)
 
 
# ==================================================
# STATUS VALUE CHECK
# ==================================================
 
with st.expander(
    label="Check Status Values",
    expanded=False,
):
    status_check = (
        filtered_df.assign(
            Normalized_Status=status_text
        )
        .groupby(
            [
                "Status",
                "Normalized_Status",
            ],
            dropna=False,
        )
        .size()
        .reset_index(
            name="Records"
        )
        .sort_values(
            "Records",
            ascending=False,
        )
    )
 
    st.caption(
        "All classification KPIs are calculated "
        "only from the Status column."
    )
 
    st.dataframe(
        status_check,
        use_container_width=True,
        hide_index=True,
    )
 
 
# ==================================================
# REGISTER DATA IN DUCKDB
# ==================================================
 
connection = duckdb.connect(
    database=":memory:"
)
 
connection.register(
    "transmittals",
    filtered_df,
)
 
 
# ==================================================
# STATUS AND ANNUAL TRANSMITTALS
# ==================================================
 
st.markdown("---")
 
chart_left, chart_right = st.columns(2)
 
 
# --------------------------------------------------
# TRANSMITTALS BY STATUS
# --------------------------------------------------
 
with chart_left:
    status_bar_data = connection.sql(
        """
        SELECT
            "Status",
            COUNT(*) AS Transmittals
        FROM transmittals
        GROUP BY "Status"
        ORDER BY Transmittals DESC
        """
    ).df()
 
    status_bar_figure = px.bar(
        status_bar_data.sort_values(
            "Transmittals"
        ),
        x="Transmittals",
        y="Status",
        orientation="h",
        title="Transmittals by Status",
        text_auto=True,
        color="Status",
    )
 
    status_bar_figure.update_traces(
        textposition="outside",
        cliponaxis=False,
    )
 
    status_bar_figure.update_layout(
        xaxis_title="Number of Transmitted Records",
        yaxis_title=None,
        showlegend=False,
        margin=dict(
            l=20,
            r=50,
            t=60,
            b=20,
        ),
    )
 
    st.plotly_chart(
        status_bar_figure,
        use_container_width=True,
    )
 
 
# --------------------------------------------------
# ANNUAL TRANSMITTALS DONUT CHART
# --------------------------------------------------
 
with chart_right:
    annual_data = connection.sql(
        """
        SELECT
            CAST(
                EXTRACT(
                    YEAR FROM "Creation Date"
                ) AS INTEGER
            ) AS Year,
            COUNT(*) AS Transmittals
        FROM transmittals
        WHERE "Creation Date" IS NOT NULL
        GROUP BY Year
        ORDER BY Year
        """
    ).df()
 
    if annual_data.empty:
        st.info(
            "No annual data is available "
            "for the selected filters."
        )
 
    else:
        annual_data["Year"] = (
            annual_data["Year"]
            .astype(int)
            .astype(str)
        )
 
        annual_figure = px.pie(
            annual_data,
            names="Year",
            values="Transmittals",
            title="Annual Transmittals",
            hole=0.45,
        )
 
        annual_figure.update_traces(
            textposition="inside",
            textinfo="label+percent+value",
            hovertemplate=(
                "Year: %{label}<br>"
                "Transmittals: %{value:,}<br>"
                "Share: %{percent}"
                "<extra></extra>"
            ),
        )
 
        annual_figure.update_layout(
            legend_title_text="Year",
            uniformtext_minsize=10,
            uniformtext_mode="hide",
            margin=dict(
                l=20,
                r=20,
                t=60,
                b=20,
            ),
        )
 
        st.plotly_chart(
            annual_figure,
            use_container_width=True,
        )
 
 
# ==================================================
# MONTHLY AND DISCIPLINE CHARTS
# ==================================================
 
chart_left, chart_right = st.columns(2)
 
 
# --------------------------------------------------
# MONTHLY TRANSMITTAL TREND
# --------------------------------------------------
 
with chart_left:
    monthly_data = connection.sql(
        """
        SELECT
            DATE_TRUNC(
                'month',
                "Creation Date"
            ) AS Month,
            COUNT(*) AS Transmittals
        FROM transmittals
        WHERE "Creation Date" IS NOT NULL
        GROUP BY Month
        ORDER BY Month
        """
    ).df()
 
    if monthly_data.empty:
        st.info(
            "No monthly data is available "
            "for the selected filters."
        )
 
    else:
        monthly_figure = px.line(
            monthly_data,
            x="Month",
            y="Transmittals",
            markers=True,
            title="Monthly Transmittal Trend",
        )
 
        monthly_figure.update_layout(
            xaxis_title="Month",
            yaxis_title="Number of Transmitted Records",
            margin=dict(
                l=20,
                r=20,
                t=60,
                b=20,
            ),
        )
 
        st.plotly_chart(
            monthly_figure,
            use_container_width=True,
        )
 
 
# --------------------------------------------------
# TOP DISCIPLINES
# --------------------------------------------------
 
with chart_right:
    discipline_data = connection.sql(
        """
        SELECT
            "Discipline",
            COUNT(*) AS Transmittals
        FROM transmittals
        GROUP BY "Discipline"
        ORDER BY Transmittals DESC
        LIMIT 12
        """
    ).df()
 
    if discipline_data.empty:
        st.info(
            "No discipline data is available "
            "for the selected filters."
        )
 
    else:
        discipline_figure = px.bar(
            discipline_data,
            x="Discipline",
            y="Transmittals",
            color="Transmittals",
            title="Top Disciplines",
            text_auto=True,
        )
 
        discipline_figure.update_layout(
            xaxis_title=None,
            yaxis_title="Number of Transmitted Records",
            xaxis_tickangle=-40,
            coloraxis_showscale=False,
            margin=dict(
                l=20,
                r=20,
                t=60,
                b=100,
            ),
        )
 
        st.plotly_chart(
            discipline_figure,
            use_container_width=True,
        )
 
 
# ==================================================
# FILTERED DATA TABLE
# ==================================================
 
st.markdown("---")
 
 
with st.expander(
    label="Filtered Data Preview",
    expanded=False,
):
    preview_columns = [
        "Project Name",
        "Record Number",
        "Transmittal Number",
        "Title",
        "Creation Date",
        "From",
        "To",
        "Discipline",
        "Documents Types",
        "Status",
        "Line Item Count",
    ]
 
    available_preview_columns = [
        column
        for column in preview_columns
        if column in filtered_df.columns
    ]
 
    preview_data = filtered_df[
        available_preview_columns
    ].copy()
 
    if "Creation Date" in preview_data.columns:
        preview_data["Creation Date"] = (
            preview_data["Creation Date"]
            .dt.strftime("%Y-%m-%d")
            .fillna("")
        )
 
    st.dataframe(
        preview_data,
        use_container_width=True,
        hide_index=True,
    )
 
    csv_data = filtered_df.to_csv(
        index=False,
    ).encode(
        "utf-8-sig"
    )
 
    st.download_button(
        label="Download Filtered Data as CSV",
        data=csv_data,
        file_name="filtered_transmittals.csv",
        mime="text/csv",
    )
 
 
# ==================================================
# CLOSE DUCKDB CONNECTION
# ==================================================
 
connection.close()
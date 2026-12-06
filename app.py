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
    "Interactive summary by project, discipline, status, "
    "decision, company, and creation date."
)
# ==================================================
# FILE UPLOAD
# ==================================================
with st.sidebar:
    st.header("Configuration")
    uploaded_file = st.file_uploader(
        "Choose the transmittal Excel file",
        type=["xlsx", "xlsm"],
    )
if uploaded_file is None:
    st.info("Upload 'Transmittal Data (2).xlsx' to begin.")
    st.stop()
# ==================================================
# LOAD AND CLEAN DATA
# ==================================================
@st.cache_data
def load_data(file):
    """
    Read and clean the uploaded transmittal workbook.
    Assumption:
    Row 1 contains the report title.
    Row 2 contains the actual column headers.
    """
    data = pd.read_excel(
        file,
        header=1,
        engine="openpyxl",
    )
    data.columns = (
        data.columns
        .astype(str)
        .str.strip()
    )
    data = data.dropna(
        how="all"
    ).copy()
    required_columns = {
        "Project Name",
        "Record Number",
        "Transmittal Number",
        "Creator",
        "Creation Date",
        "From",
        "To",
        "Discipline",
        "Documents Types",
        "Title",
        "Status",
        "Decision",
        "Line Item Count",
        "Publish Path",
    }
    missing_columns = sorted(
        required_columns.difference(data.columns)
    )
    if missing_columns:
        raise ValueError(
            "Missing required columns: "
            + ", ".join(missing_columns)
        )
    # Convert Excel serial dates and text dates.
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
        "Decision",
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
                .str.strip()
            )
    return data
try:
    df = load_data(uploaded_file)
except Exception as exc:
    st.error(
        f"Unable to read the workbook: {exc}"
    )
    st.stop()
# ==================================================
# FILTER RESET FUNCTION
# ==================================================
def clear_filters():
    filter_keys = [
        "project_filter",
        "status_filter",
        "from_filter",
        "to_filter",
        "record_search",
        "transmittal_search",
        "title_search",
        "discipline_filter",
        "decision_filter",
        "creation_date_filter",
    ]
    for key in filter_keys:
        if key in st.session_state:
            del st.session_state[key]
# ==================================================
# SEARCH AND FILTER AREA
# ==================================================
st.markdown("---")
st.subheader("Search and Filters")
filter_col1, filter_col2, filter_col3, filter_col4 = (
    st.columns(4)
)
with filter_col1:
    project_options = sorted(
        df["Project Name"]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )
    selected_projects = st.multiselect(
        label="Project Name",
        options=project_options,
        placeholder="All projects",
        key="project_filter",
    )
with filter_col2:
    status_options = sorted(
        df["Status"]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )
    selected_statuses = st.multiselect(
        label="Status",
        options=status_options,
        placeholder="All statuses",
        key="status_filter",
    )
with filter_col3:
    from_options = sorted(
        df["From"]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )
    selected_from = st.multiselect(
        label="From",
        options=from_options,
        placeholder="All sending companies",
        key="from_filter",
    )
with filter_col4:
    to_options = sorted(
        df["To"]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )
    selected_to = st.multiselect(
        label="To",
        options=to_options,
        placeholder="All receiving companies",
        key="to_filter",
    )
search_col1, search_col2, search_col3 = st.columns(3)
with search_col1:
    record_search = st.text_input(
        label="Search by Record Number",
        placeholder="Enter record number...",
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
additional_col1, additional_col2, additional_col3 = (
    st.columns(3)
)
with additional_col1:
    discipline_options = sorted(
        df["Discipline"]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )
    selected_disciplines = st.multiselect(
        label="Discipline",
        options=discipline_options,
        placeholder="All disciplines",
        key="discipline_filter",
    )
with additional_col2:
    decision_options = sorted(
        df["Decision"]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )
    selected_decisions = st.multiselect(
        label="Decision",
        options=decision_options,
        placeholder="All decisions",
        key="decision_filter",
    )
with additional_col3:
    valid_dates = df["Creation Date"].dropna()
    selected_dates = None
    if not valid_dates.empty:
        minimum_date = valid_dates.min().date()
        maximum_date = valid_dates.max().date()
        selected_dates = st.date_input(
            label="Creation Date Range",
            value=(minimum_date, maximum_date),
            min_value=minimum_date,
            max_value=maximum_date,
            key="creation_date_filter",
        )
    else:
        st.warning(
            "No valid creation dates were found."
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
if selected_decisions:
    filtered_df = filtered_df[
        filtered_df["Decision"].isin(
            selected_decisions
        )
    ]
if record_search.strip():
    filtered_df = filtered_df[
        filtered_df["Record Number"]
        .astype(str)
        .str.contains(
            record_search.strip(),
            case=False,
            na=False,
            regex=False,
        )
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
if selected_dates is not None:
    if isinstance(selected_dates, (list, tuple)):
        if len(selected_dates) == 2:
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
# FILTER CONTROL
# ==================================================
result_col1, result_col2 = st.columns(
    [4, 1]
)
with result_col1:
    st.caption(
        f"Showing {len(filtered_df):,} "
        f"of {len(df):,} Excel rows"
    )
with result_col2:
    st.button(
        label="Clear All Filters",
        on_click=clear_filters,
        use_container_width=True,
    )
if filtered_df.empty:
    st.warning(
        "No transmittals match the selected filters. "
        "Change or clear the filters and try again."
    )
    st.stop()
# ==================================================
# KPI CALCULATION FUNCTIONS
# ==================================================
def normalize_text(series):
    """
    Normalize text to simplify decision matching.
    """
    return (
        series
        .fillna("")
        .astype(str)
        .str.strip()
        .str.casefold()
        .str.replace(
            r"\s+",
            " ",
            regex=True,
        )
    )
def count_unique_transmittals_by_decision(
    dataframe,
    decision_names,
):
    """
    Count unique transmittal numbers matching
    the supplied decision names.
    """
    normalized_decisions = normalize_text(
        dataframe["Decision"]
    )
    normalized_names = [
        str(name).strip().casefold()
        for name in decision_names
    ]
    matching_rows = dataframe[
        normalized_decisions.isin(
            normalized_names
        )
    ]
    return matching_rows[
        "Transmittal Number"
    ].nunique()
# ==================================================
# KPI CALCULATIONS
# ==================================================
total_transmitted = filtered_df[
    "Transmittal Number"
].nunique()
total_attachments = pd.to_numeric(
    filtered_df["Line Item Count"],
    errors="coerce",
).fillna(0).sum()
approved_count = (
    count_unique_transmittals_by_decision(
        filtered_df,
        [
            "Approved",
        ],
    )
)
approved_with_comment_count = (
    count_unique_transmittals_by_decision(
        filtered_df,
        [
            "Approved with Comment",
            "Approved with Comments",
            "Approved with comment(s)",
            "Approved with Comments - Close",
        ],
    )
)
revised_and_resubmit_count = (
    count_unique_transmittals_by_decision(
        filtered_df,
        [
            "Revised and Resubmit",
            "Revise and Resubmit",
            "Revised & Resubmit",
            "Revise & Resubmit",
            "Revised and Re-submit",
            "Revise and Re-submit",
            "Revise and Resubmit - Open",
        ],
    )
)
rejected_count = (
    count_unique_transmittals_by_decision(
        filtered_df,
        [
            "Rejected",
            "Reject",
        ],
    )
)
review_not_required_count = (
    count_unique_transmittals_by_decision(
        filtered_df,
        [
            "Review Not Required",
            "Review is Not Required",
            "No Review Required",
            "Review Not Required - Close",
        ],
    )
)
for_information_count = (
    count_unique_transmittals_by_decision(
        filtered_df,
        [
            "For Information",
            "For Information Only",
            "Information Only",
            "For Information - Close",
        ],
    )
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
    value=f"{int(total_transmitted):,}",
)
kpi_col2.metric(
    label="Attachments",
    value=f"{int(total_attachments):,}",
)
kpi_col3.metric(
    label="Approved",
    value=f"{int(approved_count):,}",
)
kpi_col4.metric(
    label="Approved with Comment",
    value=f"{int(approved_with_comment_count):,}",
)
kpi_col5, kpi_col6, kpi_col7, kpi_col8 = (
    st.columns(4)
)
kpi_col5.metric(
    label="Revised and Resubmit",
    value=f"{int(revised_and_resubmit_count):,}",
)
kpi_col6.metric(
    label="Rejected",
    value=f"{int(rejected_count):,}",
)
kpi_col7.metric(
    label="Review Not Required",
    value=f"{int(review_not_required_count):,}",
)
kpi_col8.metric(
    label="For Information",
    value=f"{int(for_information_count):,}",
)
# ==================================================
# REGISTER FILTERED DATA IN DUCKDB
# ==================================================
connection = duckdb.connect(
    database=":memory:"
)
connection.register(
    "transmittals",
    filtered_df,
)
# ==================================================
# PROJECT AND STATUS CHARTS
# ==================================================
st.markdown("---")
chart_left, chart_right = st.columns(2)
with chart_left:
    project_data = connection.sql(
        """
        SELECT
            "Project Name",
            COUNT(
                DISTINCT "Transmittal Number"
            ) AS Transmittals
        FROM transmittals
        GROUP BY "Project Name"
        ORDER BY Transmittals DESC
        LIMIT 12
        """
    ).df()
    project_figure = px.bar(
        project_data.sort_values(
            "Transmittals"
        ),
        x="Transmittals",
        y="Project Name",
        orientation="h",
        title="Transmittals by Project",
        text_auto=True,
    )
    project_figure.update_layout(
        xaxis_title="Number of Transmittals",
        yaxis_title=None,
        margin=dict(
            l=20,
            r=20,
            t=60,
            b=20,
        ),
    )
    st.plotly_chart(
        project_figure,
        use_container_width=True,
    )
with chart_right:
    status_data = connection.sql(
        """
        SELECT
            "Status",
            COUNT(
                DISTINCT "Transmittal Number"
            ) AS Transmittals
        FROM transmittals
        GROUP BY "Status"
        ORDER BY Transmittals DESC
        """
    ).df()
    status_figure = px.pie(
        status_data,
        names="Status",
        values="Transmittals",
        hole=0.45,
        title="Status Distribution",
    )
    status_figure.update_traces(
        textposition="inside",
        textinfo="percent+label",
    )
    status_figure.update_layout(
        margin=dict(
            l=20,
            r=20,
            t=60,
            b=20,
        ),
    )
    st.plotly_chart(
        status_figure,
        use_container_width=True,
    )
# ==================================================
# MONTHLY TREND AND DISCIPLINE CHARTS
# ==================================================
chart_left, chart_right = st.columns(2)
with chart_left:
    monthly_data = connection.sql(
        """
        SELECT
            DATE_TRUNC(
                'month',
                "Creation Date"
            ) AS Month,
            COUNT(
                DISTINCT "Transmittal Number"
            ) AS Transmittals
        FROM transmittals
        WHERE "Creation Date" IS NOT NULL
        GROUP BY Month
        ORDER BY Month
        """
    ).df()
    monthly_figure = px.line(
        monthly_data,
        x="Month",
        y="Transmittals",
        markers=True,
        title="Monthly Transmittal Trend",
    )
    monthly_figure.update_layout(
        xaxis_title="Month",
        yaxis_title="Number of Transmittals",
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
with chart_right:
    discipline_data = connection.sql(
        """
        SELECT
            "Discipline",
            COUNT(
                DISTINCT "Transmittal Number"
            ) AS Transmittals
        FROM transmittals
        GROUP BY "Discipline"
        ORDER BY Transmittals DESC
        LIMIT 12
        """
    ).df()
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
        yaxis_title="Number of Transmittals",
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
# DOCUMENT TYPE AND DECISION CHARTS
# ==================================================
chart_left, chart_right = st.columns(2)
with chart_left:
    document_data = connection.sql(
        """
        SELECT
            "Documents Types" AS "Document Type",
            COUNT(
                DISTINCT "Transmittal Number"
            ) AS Transmittals
        FROM transmittals
        GROUP BY "Documents Types"
        ORDER BY Transmittals DESC
        LIMIT 10
        """
    ).df()
    document_figure = px.bar(
        document_data.sort_values(
            "Transmittals"
        ),
        x="Transmittals",
        y="Document Type",
        orientation="h",
        title="Top Document Types",
        text_auto=True,
    )
    document_figure.update_layout(
        xaxis_title="Number of Transmittals",
        yaxis_title=None,
        margin=dict(
            l=20,
            r=20,
            t=60,
            b=20,
        ),
    )
    st.plotly_chart(
        document_figure,
        use_container_width=True,
    )
with chart_right:
    decision_data = connection.sql(
        """
        SELECT
            "Decision",
            COUNT(
                DISTINCT "Transmittal Number"
            ) AS Transmittals
        FROM transmittals
        GROUP BY "Decision"
        ORDER BY Transmittals DESC
        """
    ).df()
    decision_figure = px.bar(
        decision_data,
        x="Decision",
        y="Transmittals",
        color="Decision",
        title="Decision Breakdown",
        text_auto=True,
    )
    decision_figure.update_layout(
        xaxis_title=None,
        yaxis_title="Number of Transmittals",
        xaxis_tickangle=-35,
        showlegend=False,
        margin=dict(
            l=20,
            r=20,
            t=60,
            b=100,
        ),
    )
    st.plotly_chart(
        decision_figure,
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
        "Decision",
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
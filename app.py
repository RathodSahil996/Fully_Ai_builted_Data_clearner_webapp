"""
DataClean Studio
----------------
A Streamlit app that lets a user upload a CSV / Excel / TXT file, clean it
using a set of configurable data-cleaning operations, build charts from the
cleaned data, and download everything (cleaned file + chart image, or a
combined Excel workbook with the chart embedded) in one go.

Run with:
    streamlit run app.py
"""

import io
import zipfile
from datetime import datetime

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import seaborn as sns
import plotly.express as px
import streamlit as st
from openpyxl.drawing.image import Image as XLImage

# --------------------------------------------------------------------------
# Page config & global style
# --------------------------------------------------------------------------
st.set_page_config(
    page_title="DataClean Studio",
    page_icon="🧹",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .main .block-container {padding-top: 2rem;}
    .stTabs [data-baseweb="tab-list"] {gap: 8px;}
    .stTabs [data-baseweb="tab"] {
        padding: 8px 18px;
        border-radius: 8px 8px 0 0;
    }
    div[data-testid="stMetricValue"] {font-size: 1.4rem;}
    .success-box {
        padding: 0.8rem 1rem;
        background-color: #e8f5e9;
        border-left: 5px solid #43a047;
        border-radius: 6px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# --------------------------------------------------------------------------
# Session state initialisation
# --------------------------------------------------------------------------
if "raw_df" not in st.session_state:
    st.session_state.raw_df = None
if "clean_df" not in st.session_state:
    st.session_state.clean_df = None
if "log" not in st.session_state:
    st.session_state.log = []
if "chart_fig" not in st.session_state:
    st.session_state.chart_fig = None
if "chart_bytes" not in st.session_state:
    st.session_state.chart_bytes = None
if "chart_title" not in st.session_state:
    st.session_state.chart_title = "chart"


def log_action(msg: str):
    st.session_state.log.append(msg)


# --------------------------------------------------------------------------
# File loading helpers
# --------------------------------------------------------------------------
def load_file(uploaded_file) -> pd.DataFrame:
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file)
    elif name.endswith((".xlsx", ".xls")):
        return pd.read_excel(uploaded_file)
    elif name.endswith(".txt"):
        # try to sniff delimiter, fall back to whitespace
        try:
            return pd.read_csv(uploaded_file, sep=None, engine="python")
        except Exception:
            uploaded_file.seek(0)
            return pd.read_csv(uploaded_file, delim_whitespace=True)
    else:
        raise ValueError("Unsupported file type")


# --------------------------------------------------------------------------
# Cleaning operations
# --------------------------------------------------------------------------
def clean_trim_whitespace(df):
    obj_cols = df.select_dtypes(include="object").columns
    for c in obj_cols:
        df[c] = df[c].astype(str).str.strip().replace({"nan": np.nan})
    log_action("Trimmed leading/trailing whitespace from text columns.")
    return df


def clean_collapse_inner_spaces(df):
    obj_cols = df.select_dtypes(include="object").columns
    for c in obj_cols:
        df[c] = df[c].astype(str).str.replace(r"\s+", " ", regex=True)
    log_action("Collapsed multiple inner spaces into a single space.")
    return df


def clean_drop_duplicates(df):
    before = len(df)
    df = df.drop_duplicates()
    log_action(f"Removed duplicate rows ({before - len(df)} removed).")
    return df


def clean_drop_empty_rows(df):
    before = len(df)
    df = df.dropna(how="all")
    log_action(f"Removed fully empty rows ({before - len(df)} removed).")
    return df


def clean_drop_empty_cols(df):
    before = df.shape[1]
    df = df.dropna(axis=1, how="all")
    log_action(f"Removed fully empty columns ({before - df.shape[1]} removed).")
    return df


def clean_standardize_headers(df):
    df.columns = [
        str(c).strip().lower().replace(" ", "_").replace("-", "_")
        for c in df.columns
    ]
    log_action("Standardized column headers (lowercase, underscores).")
    return df


def clean_missing_values(df, strategy, fill_value=None):
    if strategy == "Drop rows with any missing value":
        before = len(df)
        df = df.dropna()
        log_action(f"Dropped rows with missing values ({before - len(df)} removed).")
    elif strategy == "Fill with mean (numeric columns)":
        num_cols = df.select_dtypes(include=np.number).columns
        df[num_cols] = df[num_cols].fillna(df[num_cols].mean())
        log_action("Filled missing numeric values with column mean.")
    elif strategy == "Fill with median (numeric columns)":
        num_cols = df.select_dtypes(include=np.number).columns
        df[num_cols] = df[num_cols].fillna(df[num_cols].median())
        log_action("Filled missing numeric values with column median.")
    elif strategy == "Fill with mode (all columns)":
        for c in df.columns:
            if df[c].isna().any():
                mode_val = df[c].mode(dropna=True)
                if not mode_val.empty:
                    df[c] = df[c].fillna(mode_val.iloc[0])
        log_action("Filled missing values with column mode.")
    elif strategy == "Fill with custom value":
        df = df.fillna(fill_value)
        log_action(f"Filled missing values with custom value: '{fill_value}'.")
    return df


def clean_text_case(df, mode):
    obj_cols = df.select_dtypes(include="object").columns
    if mode == "lower":
        for c in obj_cols:
            df[c] = df[c].astype(str).str.lower()
    elif mode == "upper":
        for c in obj_cols:
            df[c] = df[c].astype(str).str.upper()
    elif mode == "title":
        for c in obj_cols:
            df[c] = df[c].astype(str).str.title()
    log_action(f"Converted text columns to {mode} case.")
    return df


def clean_remove_special_chars(df):
    obj_cols = df.select_dtypes(include="object").columns
    for c in obj_cols:
        df[c] = df[c].astype(str).str.replace(r"[^A-Za-z0-9\s.,-]", "", regex=True)
    log_action("Removed special characters from text columns.")
    return df


def clean_remove_outliers(df, cols, method="IQR"):
    before = len(df)
    for c in cols:
        if method == "IQR":
            q1, q3 = df[c].quantile(0.25), df[c].quantile(0.75)
            iqr = q3 - q1
            lower, upper = q1 - 1.5 * iqr, q3 + 1.5 * iqr
            df = df[(df[c] >= lower) & (df[c] <= upper) | df[c].isna()]
        elif method == "Z-score":
            z = (df[c] - df[c].mean()) / df[c].std(ddof=0)
            df = df[(z.abs() <= 3) | df[c].isna()]
    log_action(f"Removed outliers from {cols} using {method} ({before - len(df)} rows removed).")
    return df


def clean_convert_dtype(df, col, target_type):
    try:
        if target_type == "numeric":
            df[col] = pd.to_numeric(df[col], errors="coerce")
        elif target_type == "datetime":
            df[col] = pd.to_datetime(df[col], errors="coerce")
        elif target_type == "string":
            df[col] = df[col].astype(str)
        log_action(f"Converted column '{col}' to {target_type}.")
    except Exception as e:
        st.warning(f"Could not convert '{col}': {e}")
    return df


def clean_reset_index(df):
    df = df.reset_index(drop=True)
    log_action("Reset the DataFrame index.")
    return df


# --------------------------------------------------------------------------
# Sidebar - upload
# --------------------------------------------------------------------------
with st.sidebar:
    st.title("🧹 DataClean Studio")
    st.caption("Upload → Clean → Visualize → Download")
    st.divider()

    uploaded_file = st.file_uploader(
        "Upload your file",
        type=["csv", "xlsx", "xls", "txt"],
        help="Supported formats: CSV, Excel (.xlsx/.xls), plain text (.txt)",
    )

    if uploaded_file is not None:
        if st.session_state.raw_df is None or st.button("🔄 Reload file"):
            try:
                df = load_file(uploaded_file)
                st.session_state.raw_df = df.copy()
                st.session_state.clean_df = df.copy()
                st.session_state.log = []
                st.success(f"Loaded '{uploaded_file.name}' — {df.shape[0]} rows × {df.shape[1]} cols")
            except Exception as e:
                st.error(f"Could not read file: {e}")

    st.divider()
    if st.session_state.clean_df is not None:
        if st.button("↩️ Reset to original data", use_container_width=True):
            st.session_state.clean_df = st.session_state.raw_df.copy()
            st.session_state.log = []
            st.rerun()

# --------------------------------------------------------------------------
# Main body
# --------------------------------------------------------------------------
if st.session_state.raw_df is None:
    st.title("🧹 DataClean Studio")
    st.write(
        "Upload a **CSV, Excel, or TXT** file from the sidebar to get started. "
        "You'll be able to clean your data with one-click operations, build "
        "interactive charts, and download the cleaned file together with "
        "your chart."
    )
    col1, col2, col3 = st.columns(3)
    col1.info("**Step 1**\n\nUpload your file")
    col2.info("**Step 2**\n\nPick cleaning options & build a chart")
    col3.info("**Step 3**\n\nDownload cleaned data + chart together")
    st.stop()

tab_clean, tab_chart, tab_download = st.tabs(
    ["🧼 Clean Data", "📊 Build Chart", "⬇️ Download"]
)

df = st.session_state.clean_df

# ============================== CLEAN TAB ================================
with tab_clean:
    left, right = st.columns([1, 1.6])

    with left:
        st.subheader("Cleaning options")

        st.markdown("**General**")
        opt_trim = st.checkbox("Trim leading/trailing spaces", value=True)
        opt_collapse = st.checkbox("Collapse multiple inner spaces", value=True)
        opt_dedupe = st.checkbox("Remove duplicate rows")
        opt_empty_rows = st.checkbox("Remove fully empty rows")
        opt_empty_cols = st.checkbox("Remove fully empty columns")
        opt_headers = st.checkbox("Standardize column headers (lowercase_snake_case)")
        opt_reset_index = st.checkbox("Reset row index after cleaning", value=True)

        st.markdown("**Text formatting**")
        opt_case = st.selectbox(
            "Change text case", ["No change", "lower", "upper", "title"]
        )
        opt_special = st.checkbox("Remove special characters (keep letters/numbers)")

        st.markdown("**Missing values**")
        opt_missing_strategy = st.selectbox(
            "Handle missing values",
            [
                "No change",
                "Drop rows with any missing value",
                "Fill with mean (numeric columns)",
                "Fill with median (numeric columns)",
                "Fill with mode (all columns)",
                "Fill with custom value",
            ],
        )
        custom_fill_value = None
        if opt_missing_strategy == "Fill with custom value":
            custom_fill_value = st.text_input("Custom fill value", value="N/A")

        st.markdown("**Outliers (numeric columns)**")
        num_cols_all = df.select_dtypes(include=np.number).columns.tolist()
        opt_outlier_cols = st.multiselect("Columns to check for outliers", num_cols_all)
        opt_outlier_method = st.radio(
            "Outlier method", ["IQR", "Z-score"], horizontal=True, disabled=not opt_outlier_cols
        )

        st.markdown("**Column type conversion**")
        conv_col = st.selectbox("Column", ["(none)"] + list(df.columns))
        conv_type = st.selectbox("Convert to", ["numeric", "datetime", "string"])

        apply_btn = st.button("✅ Apply cleaning", type="primary", use_container_width=True)

        if apply_btn:
            work = st.session_state.clean_df.copy()
            if opt_trim:
                work = clean_trim_whitespace(work)
            if opt_collapse:
                work = clean_collapse_inner_spaces(work)
            if opt_dedupe:
                work = clean_drop_duplicates(work)
            if opt_empty_rows:
                work = clean_drop_empty_rows(work)
            if opt_empty_cols:
                work = clean_drop_empty_cols(work)
            if opt_headers:
                work = clean_standardize_headers(work)
            if opt_case != "No change":
                work = clean_text_case(work, opt_case)
            if opt_special:
                work = clean_remove_special_chars(work)
            if opt_missing_strategy != "No change":
                work = clean_missing_values(work, opt_missing_strategy, custom_fill_value)
            if opt_outlier_cols:
                work = clean_remove_outliers(work, opt_outlier_cols, opt_outlier_method)
            if conv_col != "(none)":
                work = clean_convert_dtype(work, conv_col, conv_type)
            if opt_reset_index:
                work = clean_reset_index(work)

            st.session_state.clean_df = work
            st.success("Cleaning applied!")
            st.rerun()

    with right:
        st.subheader("Preview")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Rows", st.session_state.clean_df.shape[0])
        m2.metric("Columns", st.session_state.clean_df.shape[1])
        m3.metric("Missing cells", int(st.session_state.clean_df.isna().sum().sum()))
        m4.metric("Duplicate rows", int(st.session_state.clean_df.duplicated().sum()))

        st.dataframe(st.session_state.clean_df, use_container_width=True, height=420)

        if st.session_state.log:
            with st.expander("📝 Cleaning log", expanded=True):
                for i, entry in enumerate(st.session_state.log, 1):
                    st.write(f"{i}. {entry}")

# ============================== CHART TAB =================================
with tab_chart:
    df = st.session_state.clean_df
    st.subheader("Chart builder")

    if df.empty:
        st.warning("No data available to chart.")
    else:
        c1, c2, c3 = st.columns([1, 1, 1])
        chart_type = c1.selectbox(
            "Chart type",
            [
                "Bar",
                "Line",
                "Scatter",
                "Pie",
                "Histogram",
                "Box",
                "Area",
                "Correlation Heatmap",
                "Pair Plot",
            ],
        )

        all_cols = df.columns.tolist()
        num_cols = df.select_dtypes(include=np.number).columns.tolist()
        cat_cols = df.select_dtypes(exclude=np.number).columns.tolist()

        x_col = y_col = color_col = None
        if chart_type in ["Bar", "Line", "Scatter", "Area"]:
            x_col = c2.selectbox("X-axis", all_cols)
            y_col = c3.selectbox("Y-axis", num_cols if num_cols else all_cols)
            color_col = st.selectbox("Color / group by (optional)", ["(none)"] + all_cols)
        elif chart_type == "Pie":
            x_col = c2.selectbox("Category column", cat_cols if cat_cols else all_cols)
            y_col = c3.selectbox("Value column", num_cols if num_cols else all_cols)
        elif chart_type == "Histogram":
            x_col = c2.selectbox("Column", num_cols if num_cols else all_cols)
            bins = c3.slider("Bins", 5, 100, 20)
        elif chart_type == "Box":
            x_col = c2.selectbox("Numeric column", num_cols if num_cols else all_cols)
            color_col = c3.selectbox("Group by (optional)", ["(none)"] + cat_cols)
        elif chart_type == "Correlation Heatmap":
            pass
        elif chart_type == "Pair Plot":
            pair_cols = st.multiselect("Columns to include", num_cols, default=num_cols[:4])

        chart_title = st.text_input("Chart title", value=f"{chart_type} Chart")
        build_btn = st.button("📈 Generate chart", type="primary")

        if build_btn:
            try:
                fig = None
                static_fig = None  # matplotlib fig for embedding/PNG export

                if chart_type == "Bar":
                    fig = px.bar(
                        df, x=x_col, y=y_col,
                        color=None if color_col == "(none)" else color_col,
                        title=chart_title,
                    )
                    static_fig, ax = plt.subplots(figsize=(9, 5.5))
                    sns.barplot(data=df, x=x_col, y=y_col,
                                hue=None if color_col == "(none)" else color_col, ax=ax)
                    ax.set_title(chart_title)
                    plt.xticks(rotation=45, ha="right")

                elif chart_type == "Line":
                    fig = px.line(
                        df, x=x_col, y=y_col,
                        color=None if color_col == "(none)" else color_col,
                        title=chart_title,
                    )
                    static_fig, ax = plt.subplots(figsize=(9, 5.5))
                    sns.lineplot(data=df, x=x_col, y=y_col,
                                 hue=None if color_col == "(none)" else color_col, ax=ax)
                    ax.set_title(chart_title)
                    plt.xticks(rotation=45, ha="right")

                elif chart_type == "Scatter":
                    fig = px.scatter(
                        df, x=x_col, y=y_col,
                        color=None if color_col == "(none)" else color_col,
                        title=chart_title,
                    )
                    static_fig, ax = plt.subplots(figsize=(9, 5.5))
                    sns.scatterplot(data=df, x=x_col, y=y_col,
                                     hue=None if color_col == "(none)" else color_col, ax=ax)
                    ax.set_title(chart_title)

                elif chart_type == "Area":
                    fig = px.area(
                        df, x=x_col, y=y_col,
                        color=None if color_col == "(none)" else color_col,
                        title=chart_title,
                    )
                    static_fig, ax = plt.subplots(figsize=(9, 5.5))
                    df.plot.area(x=x_col, y=y_col, ax=ax)
                    ax.set_title(chart_title)

                elif chart_type == "Pie":
                    pie_data = df.groupby(x_col)[y_col].sum().reset_index()
                    fig = px.pie(pie_data, names=x_col, values=y_col, title=chart_title)
                    static_fig, ax = plt.subplots(figsize=(7, 7))
                    ax.pie(pie_data[y_col], labels=pie_data[x_col], autopct="%1.1f%%")
                    ax.set_title(chart_title)

                elif chart_type == "Histogram":
                    fig = px.histogram(df, x=x_col, nbins=bins, title=chart_title)
                    static_fig, ax = plt.subplots(figsize=(9, 5.5))
                    ax.hist(df[x_col].dropna(), bins=bins, color="#4C78A8", edgecolor="white")
                    ax.set_title(chart_title)
                    ax.set_xlabel(x_col)

                elif chart_type == "Box":
                    fig = px.box(
                        df, y=x_col,
                        color=None if color_col == "(none)" else color_col,
                        title=chart_title,
                    )
                    static_fig, ax = plt.subplots(figsize=(9, 5.5))
                    sns.boxplot(data=df, y=x_col,
                                x=None if color_col == "(none)" else color_col, ax=ax)
                    ax.set_title(chart_title)

                elif chart_type == "Correlation Heatmap":
                    corr = df.select_dtypes(include=np.number).corr()
                    fig = px.imshow(corr, text_auto=".2f", title=chart_title, color_continuous_scale="RdBu_r")
                    static_fig, ax = plt.subplots(figsize=(9, 7))
                    sns.heatmap(corr, annot=True, fmt=".2f", cmap="RdBu_r", ax=ax)
                    ax.set_title(chart_title)

                elif chart_type == "Pair Plot":
                    if len(pair_cols) < 2:
                        st.warning("Select at least 2 numeric columns for a pair plot.")
                    else:
                        pp = sns.pairplot(df[pair_cols].dropna())
                        pp.fig.suptitle(chart_title, y=1.02)
                        static_fig = pp.fig
                        fig = None

                if static_fig is not None:
                    buf = io.BytesIO()
                    static_fig.savefig(buf, format="png", dpi=150, bbox_inches="tight")
                    buf.seek(0)
                    st.session_state.chart_bytes = buf.getvalue()
                    st.session_state.chart_title = chart_title.replace(" ", "_")

                st.session_state.chart_fig = fig if fig is not None else "static_only"

                if fig is not None:
                    st.plotly_chart(fig, use_container_width=True)
                elif static_fig is not None:
                    st.pyplot(static_fig)

            except Exception as e:
                st.error(f"Could not build chart: {e}")

        elif st.session_state.chart_bytes is not None:
            st.info("Showing last generated chart. Adjust options and click 'Generate chart' to rebuild.")
            st.image(st.session_state.chart_bytes)

# ============================== DOWNLOAD TAB ===============================
with tab_download:
    df = st.session_state.clean_df
    st.subheader("Download your results")

    file_format = st.radio(
        "Cleaned data format", ["CSV", "Excel (.xlsx)"], horizontal=True
    )
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    colA, colB, colC = st.columns(3)

    # ---- 1) cleaned data only -------------------------------------------------
    with colA:
        st.markdown("**Cleaned data only**")
        if file_format == "CSV":
            data_bytes = df.to_csv(index=False).encode("utf-8")
            st.download_button(
                "⬇️ Download cleaned CSV",
                data=data_bytes,
                file_name=f"cleaned_data_{timestamp}.csv",
                mime="text/csv",
                use_container_width=True,
            )
        else:
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="Cleaned Data")
            st.download_button(
                "⬇️ Download cleaned Excel",
                data=buf.getvalue(),
                file_name=f"cleaned_data_{timestamp}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

    # ---- 2) chart only ---------------------------------------------------
    with colB:
        st.markdown("**Chart only (PNG)**")
        if st.session_state.chart_bytes is not None:
            st.download_button(
                "⬇️ Download chart PNG",
                data=st.session_state.chart_bytes,
                file_name=f"{st.session_state.chart_title}_{timestamp}.png",
                mime="image/png",
                use_container_width=True,
            )
        else:
            st.caption("Build a chart in the 'Build Chart' tab first.")

    # ---- 3) combined bundle ------------------------------------------------
    with colC:
        st.markdown("**Data + chart together**")
        if file_format == "Excel (.xlsx)":
            if st.session_state.chart_bytes is not None:
                combined_buf = io.BytesIO()
                with pd.ExcelWriter(combined_buf, engine="openpyxl") as writer:
                    df.to_excel(writer, index=False, sheet_name="Cleaned Data")
                    workbook = writer.book
                    chart_sheet = workbook.create_sheet("Chart")
                    img_buf = io.BytesIO(st.session_state.chart_bytes)
                    xl_img = XLImage(img_buf)
                    xl_img.anchor = "B2"
                    chart_sheet.add_image(xl_img)
                st.download_button(
                    "⬇️ Download Excel (data + embedded chart)",
                    data=combined_buf.getvalue(),
                    file_name=f"data_with_chart_{timestamp}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            else:
                st.caption("Build a chart first to enable the combined download.")
        else:
            # CSV + PNG bundled as a zip
            if st.session_state.chart_bytes is not None:
                zip_buf = io.BytesIO()
                with zipfile.ZipFile(zip_buf, "w") as zf:
                    zf.writestr(f"cleaned_data_{timestamp}.csv", df.to_csv(index=False))
                    zf.writestr(
                        f"{st.session_state.chart_title}_{timestamp}.png",
                        st.session_state.chart_bytes,
                    )
                st.download_button(
                    "⬇️ Download ZIP (CSV + chart PNG)",
                    data=zip_buf.getvalue(),
                    file_name=f"data_and_chart_{timestamp}.zip",
                    mime="application/zip",
                    use_container_width=True,
                )
            else:
                st.caption("Build a chart first to enable the combined download.")

    st.divider()
    st.markdown(
        '<div class="success-box">💡 Tip: choose <b>Excel (.xlsx)</b> above to get '
        "a single workbook with your cleaned data on one sheet and the chart "
        "image embedded on another — everything in one file.</div>",
        unsafe_allow_html=True,
    )

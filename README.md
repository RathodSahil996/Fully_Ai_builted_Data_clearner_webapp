<<<<<<< HEAD
# DataClean Studio

A Streamlit web app for cleaning CSV / Excel / TXT files and building charts,
with a combined "data + chart" download.

## Features

**1. Data cleaning**
- Trim leading/trailing whitespace, collapse extra inner spaces
- Remove duplicate rows
- Remove fully empty rows / columns
- Standardize column headers (lowercase_snake_case)
- Text case conversion (lower / upper / title)
- Remove special characters
- Handle missing values: drop rows, fill with mean/median/mode, or a custom value
- Outlier removal (IQR or Z-score) on chosen numeric columns
- Column type conversion (numeric / datetime / string)
- Reset index
- Live cleaning log + before/after metrics (rows, columns, missing cells, duplicates)

**2. Chart builder** (interactive Plotly preview + exportable static image)
- Bar, Line, Scatter, Area, Pie, Histogram, Box plot, Correlation heatmap, Pair plot

**3. Interactive UI**
- Three tabs: Clean Data → Build Chart → Download
- Sidebar upload + "reset to original" + "reload file"
- Live data preview and log of every cleaning step applied

**4. Downloads**
- Cleaned data alone (CSV or Excel)
- Chart alone (PNG)
- **Combined download**: Excel workbook with the cleaned data on one sheet and
  the chart image embedded on a second sheet — or, if you chose CSV format,
  a ZIP containing both the CSV and the chart PNG.

## Setup

```bash
pip install -r requirements.txt
streamlit run app.py
```

Then open the local URL Streamlit prints (usually `http://localhost:8501`).

## Notes
- Supported uploads: `.csv`, `.xlsx`, `.xls`, `.txt` (delimiter auto-detected for `.txt`).
- All processing happens with pandas/numpy/matplotlib/seaborn/plotly — no data
  leaves your machine unless you deploy the app to a server yourself.
- To deploy: this is a standard Streamlit app, so it works as-is on Streamlit
  Community Cloud, Docker, or any host that can run `streamlit run app.py`.
=======
# Fully_Ai_builted_Data_clearner_webapp
>>>>>>> 84c88acada225da2c9c3843a2dd356d27db47c11

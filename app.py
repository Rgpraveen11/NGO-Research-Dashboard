import streamlit as st
import pandas as pd
from io import BytesIO
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# --------------------------------
# PAGE CONFIGURATION
# --------------------------------

st.set_page_config(
    page_title="NGO Research Dashboard",
    page_icon="🌍",
    layout="wide"
)

# --------------------------------
# CUSTOM DESIGN
# --------------------------------

st.markdown("""
<style>
.stApp {
    background-color: #101116;
}
h1, h2, h3 {
    color: #FFFFFF;
}
.metric-card {
    background: #20232e;
    padding: 20px;
    border-radius: 12px;
    border: 1px solid #343746;
}
.footer {
    text-align: center;
    color: #999999;
    padding: 20px;
}
</style>
""", unsafe_allow_html=True)

# --------------------------------
# HEADER
# --------------------------------

st.title("🌍 NGO Research & Data Collection")

st.subheader(
    "InAmigos Foundation | AI Prompt Engineering Internship"
)

st.write(
    "Explore 10 Indian NGOs, their social sectors, "
    "headquarters and key initiatives."
)

st.divider()

# --------------------------------
# LOAD NGO DATA
# --------------------------------

@st.cache_data
def load_data():
    return pd.read_csv("ngo_data.csv")

try:
    df = load_data()
except FileNotFoundError:
    st.error("ngo_data.csv not found. Please add the CSV file.")
    st.stop()
except Exception as e:
    st.error(f"Unable to load data: {e}")
    st.stop()

required_columns = [
    "NGO Name",
    "Website",
    "Area of Work",
    "Headquarters",
    "Key Initiatives",
    "Source"
]

missing_columns = [
    col for col in required_columns if col not in df.columns
]

if missing_columns:
    st.error(f"Missing CSV columns: {', '.join(missing_columns)}")
    st.stop()

df = df.dropna(subset=["NGO Name"]).copy()

# --------------------------------
# DASHBOARD METRICS
# --------------------------------

total_ngos = len(df)
total_sectors = df["Area of Work"].nunique()

col1, col2, col3 = st.columns(3)

with col1:
    st.metric("📊 Total NGOs Researched", total_ngos)

with col2:
    st.metric("🌱 Social Impact Areas", total_sectors)

with col3:
    st.metric("🏢 Headquarters", df["Headquarters"].nunique())

if total_ngos != 10:
    st.warning(
        f"Your dataset contains {total_ngos} NGOs. "
        "The internship task requires exactly 10."
    )
else:
    st.success("Successfully collected all 10 NGO records!")

st.divider()

# --------------------------------
# SECTOR-WISE CHART
# --------------------------------

st.subheader("📈 Social Sector Analysis")

sector_data = (
    df["Area of Work"]
    .fillna("Not specified")
    .value_counts()
)

st.bar_chart(sector_data)

st.divider()

# --------------------------------
# SEARCH AND FILTER
# --------------------------------

st.subheader("🔍 Search NGO Information")

col1, col2 = st.columns([2, 1])

with col1:
    search = st.text_input(
        "Search by NGO name or initiative",
        placeholder="Enter NGO name or keyword..."
    )

with col2:
    sectors = sorted(
        df["Area of Work"].dropna().unique().tolist()
    )

    selected_sector = st.selectbox(
        "Filter by social sector",
        ["All Sectors"] + sectors
    )

filtered_df = df.copy()

if search:
    mask = filtered_df.astype(str).apply(
        lambda column: column.str.contains(
            search,
            case=False,
            na=False,
            regex=False
        )
    ).any(axis=1)

    filtered_df = filtered_df[mask]

if selected_sector != "All Sectors":
    filtered_df = filtered_df[
        filtered_df["Area of Work"] == selected_sector
    ]

st.write(f"Showing {len(filtered_df)} NGOs")

# --------------------------------
# NGO DATA TABLE
# --------------------------------

st.subheader("📋 NGO Research Database")

st.dataframe(
    filtered_df,
    use_container_width=True,
    hide_index=True
)

st.divider()

# --------------------------------
# NGO DETAILS
# --------------------------------

st.subheader("📌 Explore NGO Details")

if not filtered_df.empty:

    selected_ngo = st.selectbox(
        "Select an NGO",
        filtered_df["NGO Name"].tolist()
    )

    ngo = filtered_df[
        filtered_df["NGO Name"] == selected_ngo
    ].iloc[0]

    st.markdown(f"### 🌍 {ngo['NGO Name']}")

    col1, col2 = st.columns(2)

    with col1:
        st.info(f"**Area of Work:** {ngo['Area of Work']}")
        st.info(f"**Headquarters:** {ngo['Headquarters']}")

    with col2:
        st.write("**Key Initiatives**")
        st.write(ngo["Key Initiatives"])

    st.markdown(
        f"[🌐 Visit Official Website]({ngo['Website']})"
    )

    st.markdown(
        f"[🔎 View Research Source]({ngo['Source']})"
    )

else:
    st.warning("No NGOs found. Try another search.")

st.divider()

# --------------------------------
# EXCEL DOWNLOAD
# --------------------------------

st.subheader("📥 Download Research Data")

excel_data = BytesIO()

with pd.ExcelWriter(
    excel_data,
    engine="openpyxl"
) as writer:

    df.to_excel(
        writer,
        index=False,
        sheet_name="NGO Research"
    )

    worksheet = writer.sheets["NGO Research"]

    # Format header
    for cell in worksheet[1]:
        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            start_color="17365D",
            end_color="17365D",
            fill_type="solid"
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # Adjust column widths
    for column_cells in worksheet.columns:
        column_letter = get_column_letter(
            column_cells[0].column
        )

        max_length = max(
            len(str(cell.value or ""))
            for cell in column_cells
        )

        worksheet.column_dimensions[
            column_letter
        ].width = min(max(max_length + 3, 15), 45)

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

st.download_button(
    label="📥 Download NGO Research Excel",
    data=excel_data.getvalue(),
    file_name="Indian_NGO_Research.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

st.divider()

# --------------------------------
# PROJECT INFORMATION
# --------------------------------

with st.expander("ℹ️ About This Project"):

    st.write("""
    **Project:** NGO Research & Data Collection

    **Organization:** InAmigos Foundation

    **Internship:** AI Prompt Engineering Internship

    **Technologies Used:**
    - Python
    - Streamlit
    - Pandas
    - OpenPyXL

    **Objective:**
    Research and organize information about Indian NGOs
    working across different social sectors.
    """)

st.markdown("""
<div class="footer">
Developed by R.G. Praveen<br>
AI Prompt Engineering Internship | InAmigos Foundation<br>
NGO Research & Data Collection Project
</div>
""", unsafe_allow_html=True)
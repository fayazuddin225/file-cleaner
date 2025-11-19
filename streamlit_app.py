import streamlit as st
import pandas as pd
import io
from pathlib import Path
import os

# Try available Excel engines
EXCEL_ENGINE = None
excel_available = False
try:
    import openpyxl  # noqa: F401
    EXCEL_ENGINE = 'openpyxl'
    excel_available = True
except Exception:
    try:
        import xlsxwriter  # noqa: F401
        EXCEL_ENGINE = 'xlsxwriter'
        excel_available = True
    except Exception:
        EXCEL_ENGINE = None
        excel_available = False

# Configure page and basic CSS for styling
st.set_page_config(page_title="Data Cleaner", layout="wide", initial_sidebar_state="expanded")

st.markdown(
    """
    <style>
    .stApp { background: linear-gradient(120deg, #f6f9ff 0%, #ffffff 100%); }
    .title { color: #0f172a; font-weight:700; }
    .header { background: linear-gradient(90deg,#6366f1,#06b6d4); padding:16px; border-radius:8px; color: white }
    .metric { background: rgba(255,255,255,0.6); border-radius:8px; padding:8px }
    </style>
    """,
    unsafe_allow_html=True,
)

# App title and description
st.markdown('<div class="header"><h1 style="margin:0">📊 Data Cleaner</h1><div>Clean null values from CSV/Excel files — upload up to 5 files</div></div>', unsafe_allow_html=True)
st.write('')

# Sidebar for instructions
with st.sidebar:
    st.header("ℹ️ Instructions")
    st.markdown(
        """
    1. **Upload Files**: Click 'Browse files' and select 1-5 CSV or Excel files
    2. **Preview**: View data summary and null values before cleaning
    3. **Clean Data**: Choose cleaning method and download cleaned files

    **Supported Formats:**
    - CSV (.csv)
    - Excel (.xlsx, .xls)
    """
    )
    if not excel_available:
        st.warning("Excel export requires 'openpyxl' or 'xlsxwriter'. Excel download will be disabled until one is installed.")


# Initialize session state
if 'uploaded_files' not in st.session_state:
    st.session_state.uploaded_files = []
if 'cleaned_data' not in st.session_state:
    st.session_state.cleaned_data = {}

# Ensure output dir exists
OUTPUT_DIR = Path('cleaned_outputs')
OUTPUT_DIR.mkdir(exist_ok=True)

# File uploader
st.subheader("📁 Upload Files")
uploaded_files = st.file_uploader(
    "Choose files to clean (CSV or Excel)",
    type=['csv', 'xlsx', 'xls'],
    accept_multiple_files=True,
    help="You can upload up to 5 files at once"
)

# Validate file count
if uploaded_files:
    if len(uploaded_files) > 5:
        st.error(f"❌ You uploaded {len(uploaded_files)} files. Maximum allowed is 5. Please remove {len(uploaded_files) - 5} file(s).")
        uploaded_files = uploaded_files[:5]
    
    st.success(f"✅ {len(uploaded_files)} file(s) uploaded successfully!")

# Process uploaded files
if uploaded_files:
    st.subheader("📊 Data Preview & Analysis")
    
    # Create tabs for each file
    file_tabs = st.tabs([f"File {i+1}: {file.name}" for i, file in enumerate(uploaded_files)])
    
    dataframes = {}
    
    for idx, (tab, uploaded_file) in enumerate(zip(file_tabs, uploaded_files)):
        with tab:
            try:
                # Read file based on extension
                if uploaded_file.name.endswith('.csv'):
                    df = pd.read_csv(uploaded_file)
                else:
                    df = pd.read_excel(uploaded_file)
                
                dataframes[uploaded_file.name] = df
                
                # Display file info
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Rows", df.shape[0])
                with col2:
                    st.metric("Columns", df.shape[1])
                with col3:
                    null_count = df.isnull().sum().sum()
                    st.metric("Total Null Values", null_count)
                
                # Show null values per column
                st.write("**Null Values by Column:**")
                null_df = pd.DataFrame({
                    'Column': df.columns,
                    'Null Count': df.isnull().sum().values,
                    'Null %': (df.isnull().sum().values / len(df) * 100).round(2)
                })
                null_df = null_df[null_df['Null Count'] > 0].sort_values('Null Count', ascending=False)
                
                if len(null_df) > 0:
                    st.dataframe(null_df, use_container_width=True)
                else:
                    st.info("✅ No null values found in this file!")
                
                # Show data preview
                st.write("**Data Preview (First 5 rows):**")
                st.dataframe(df.head(), use_container_width=True)
                
            except Exception as e:
                st.error(f"❌ Error reading file {uploaded_file.name}: {str(e)}")
    
    # Cleaning options
    st.subheader("🧹 Cleaning Options")
    
    col1, col2 = st.columns(2)
    with col1:
        cleaning_method = st.radio(
            "Choose cleaning method:",
            options=[
                "Remove Rows with Any Null",
                "Remove Rows with All Nulls",
                "Drop Null Columns (All nulls)",
                "Forward Fill (fill down)",
                "Backward Fill (fill up)",
                "Drop Columns with Any Null"
            ],
            help="Select how you want to handle null values"
        )
    
    with col2:
        if cleaning_method in ["Forward Fill (fill down)", "Backward Fill (fill up)"]:
            fill_limit = st.number_input(
                "Fill limit (consecutive nulls to fill):",
                min_value=1,
                max_value=100,
                value=1
            )
        else:
            fill_limit = None
    
    # Clean data button
    if st.button("🚀 Clean Data", type="primary", use_container_width=True):
        st.session_state.cleaned_data = {}
        progress_bar = st.progress(0)
        
        for idx, (file_name, df) in enumerate(dataframes.items()):
            try:
                # Apply cleaning method
                if cleaning_method == "Remove Rows with Any Null":
                    cleaned_df = df.dropna()
                
                elif cleaning_method == "Remove Rows with All Nulls":
                    cleaned_df = df.dropna(how='all')
                
                elif cleaning_method == "Drop Null Columns (All nulls)":
                    cleaned_df = df.dropna(axis=1, how='all')
                
                elif cleaning_method == "Forward Fill (fill down)":
                    cleaned_df = df.fillna(method='ffill', limit=fill_limit)
                
                elif cleaning_method == "Backward Fill (fill up)":
                    cleaned_df = df.fillna(method='bfill', limit=fill_limit)
                
                elif cleaning_method == "Drop Columns with Any Null":
                    cleaned_df = df.dropna(axis=1, how='any')
                
                st.session_state.cleaned_data[file_name] = cleaned_df
                # Save cleaned CSV to disk
                base_name = Path(file_name).stem
                csv_path = OUTPUT_DIR / f"{base_name}_cleaned.csv"
                cleaned_df.to_csv(csv_path, index=False)

                # Also save Excel if engine available
                if excel_available and EXCEL_ENGINE:
                    try:
                        excel_path = OUTPUT_DIR / f"{base_name}_cleaned.xlsx"
                        cleaned_df.to_excel(excel_path, index=False, engine=EXCEL_ENGINE)
                    except Exception:
                        # ignore excel save errors but continue
                        pass
                progress_bar.progress((idx + 1) / len(dataframes))
                
            except Exception as e:
                st.error(f"❌ Error cleaning {file_name}: {str(e)}")
        
        if st.session_state.cleaned_data:
            st.success("✅ Data cleaning completed!")
    
    # Display cleaned data
    if st.session_state.cleaned_data:
        st.subheader("✨ Cleaned Data Results")
        
        for file_name, cleaned_df in st.session_state.cleaned_data.items():
            with st.expander(f"📄 {file_name}"):
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Rows", cleaned_df.shape[0])
                with col2:
                    st.metric("Columns", cleaned_df.shape[1])
                with col3:
                    null_count = cleaned_df.isnull().sum().sum()
                    st.metric("Remaining Nulls", null_count)
                
                st.write("**Cleaned Data Preview:**")
                st.dataframe(cleaned_df.head(10), use_container_width=True)
        
        # Download section
        st.subheader("📥 Download Cleaned Files")
        st.write("Choose format for download:")
        
        col1, col2 = st.columns(2)
        
        with col1:
            if st.button("⬇️ Download as CSV", use_container_width=True):
                # Create ZIP file with all CSVs
                import zipfile
                zip_buffer = io.BytesIO()
                
                with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                    for file_name, cleaned_df in st.session_state.cleaned_data.items():
                        # Remove original extension
                        base_name = Path(file_name).stem
                        csv_filename = f"{base_name}_cleaned.csv"
                        
                        csv_buffer = io.StringIO()
                        cleaned_df.to_csv(csv_buffer, index=False)
                        zip_file.writestr(csv_filename, csv_buffer.getvalue())
                
                zip_buffer.seek(0)
                st.download_button(
                    label="Download ZIP (CSV files)",
                    data=zip_buffer,
                    file_name="cleaned_data.zip",
                    mime="application/zip"
                )
        
        with col2:
            if not excel_available:
                st.info("Excel download disabled: install 'openpyxl' or 'xlsxwriter' to enable.")
            else:
                if st.button("⬇️ Download as Excel", use_container_width=True):
                    # Create Excel file with sheets
                    excel_buffer = io.BytesIO()
                    
                    with pd.ExcelWriter(excel_buffer, engine=EXCEL_ENGINE) as writer:
                        for idx, (file_name, cleaned_df) in enumerate(st.session_state.cleaned_data.items()):
                            base_name = Path(file_name).stem
                            sheet_name = base_name[:31]  # Excel sheet name limit
                            cleaned_df.to_excel(writer, sheet_name=sheet_name, index=False)
                    
                    excel_buffer.seek(0)
                    st.download_button(
                        label="Download Excel (All sheets)",
                        data=excel_buffer,
                        file_name="cleaned_data.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
        
        # Summary statistics
        st.subheader("📈 Cleaning Summary")
        summary_data = []
        
        for file_name in dataframes.keys():
            original_rows = dataframes[file_name].shape[0]
            cleaned_rows = st.session_state.cleaned_data[file_name].shape[0]
            rows_removed = original_rows - cleaned_rows
            
            summary_data.append({
                'File': file_name,
                'Original Rows': original_rows,
                'Cleaned Rows': cleaned_rows,
                'Rows Removed': rows_removed,
                'Removal %': f"{(rows_removed/original_rows*100):.2f}%" if original_rows > 0 else "0%"
            })
        
        summary_df = pd.DataFrame(summary_data)
        st.dataframe(summary_df, use_container_width=True)

        st.markdown("---")
        st.markdown("### 📂 Saved cleaned files on disk")
        files_saved = list(OUTPUT_DIR.glob('*_cleaned.*'))
        if files_saved:
            for p in files_saved:
                st.write(f"- {p.name}")
        else:
            st.write("No cleaned files saved on disk.")

else:
    st.info("👆 Start by uploading CSV or Excel files in the uploader above.")
    
    # Display sample usage
    with st.expander("📖 See Sample Data"):
        sample_data = pd.DataFrame({
            'Name': ['Alice', 'Bob', None, 'David'],
            'Age': [25, None, 30, 35],
            'Department': ['HR', 'IT', 'Finance', None],
            'Salary': [50000, 60000, 55000, 70000]
        })
        st.write("**Sample data with null values:**")
        st.dataframe(sample_data)
        st.write("After cleaning with 'Remove Rows with Any Null':")
        st.dataframe(sample_data.dropna())

# Footer
st.markdown("---")
st.markdown("""
<div style='text-align: center'>
    <p>🔧 Data Cleaner v1.0 | Powered by Streamlit</p>
    <p>Upload your files and clean null values in seconds!</p>
</div>
""", unsafe_allow_html=True)

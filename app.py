import streamlit as st
import pandas as pd
import os
import json
import re
from datetime import datetime
import tempfile
import gspread
from gspread_dataframe import set_with_dataframe
from google.oauth2.service_account import Credentials

# Page config
st.set_page_config(
    page_title="Google Sheets Data Uploader",
    page_icon="📊",
    layout="wide"
)

# Title
st.title("📊 Google Sheets Data Uploader")
st.markdown("---")

# Sidebar for configuration
with st.sidebar:
    st.header("⚙️ Configuration")
    
    # Data type selection
    data_type = st.radio(
        "Select Data Type:",
        ["Xnurta ADS", "Sellerboard Total"],
        help="Choose the type of data you want to process"
    )
    
    # Google Sheet ID
    sheet_id = st.text_input(
        "Google Sheet ID:",
        value="1n2Ug3joJwsuuSsrx6T92Zi_dihht7KzIebRTGpKnehc",
        help="Enter your Google Sheet ID"
    )
    
    st.markdown("---")
    st.markdown("### 📋 Instructions")
    st.markdown("""
    1. Upload JSON credentials
    2. Upload ASIN.txt file
    3. Upload Excel data files
    4. Click 'Process & Upload'
    """)

# Main content area
col1, col2 = st.columns(2)

with col1:
    st.subheader("🔑 Credentials")
    credentials_file = st.file_uploader(
        "Upload JSON Credentials",
        type=['json'],
        help="Upload your Google Service Account JSON file"
    )
    
    if credentials_file:
        st.success(f"✅ Loaded: {credentials_file.name}")

with col2:
    st.subheader("📄 ASIN List")
    asin_file = st.file_uploader(
        "Upload ASIN.txt",
        type=['txt'],
        help="Upload text file containing ASIN list"
    )
    
    if asin_file:
        st.success(f"✅ Loaded: {asin_file.name}")

st.markdown("---")

st.subheader("📁 Data Files")
data_files = st.file_uploader(
    "Upload Excel Data Files (.xlsx)",
    type=['xlsx'],
    accept_multiple_files=True,
    help="Upload one or more Excel files to process"
)

if data_files:
    st.success(f"✅ {len(data_files)} file(s) uploaded")
    with st.expander("View uploaded files"):
        for idx, file in enumerate(data_files, 1):
            st.write(f"{idx}. {file.name}")

st.markdown("---")

# Process button
if st.button("🚀 Process & Upload to Google Sheets", type="primary", use_container_width=True):
    
    # Validation
    if not credentials_file:
        st.error("❌ Please upload JSON credentials")
    elif not asin_file:
        st.error("❌ Please upload ASIN.txt file")
    elif not data_files:
        st.error("❌ Please upload at least one Excel data file")
    elif not sheet_id:
        st.error("❌ Please enter Google Sheet ID")
    else:
        try:
            with st.spinner("🔄 Processing files..."):
                
                # 1. Read ASIN list
                st.info("📖 Reading ASIN list...")
                asin_content = asin_file.read().decode('utf-8')
                asin_list = [line.strip() for line in asin_content.split('\n') if line.strip()]
                st.success(f"✅ Found {len(asin_list)} ASINs")
                
                # 2. Load credentials
                st.info("🔑 Loading credentials...")
                cred_dict = json.load(credentials_file)
                scopes = [
                    "https://www.googleapis.com/auth/spreadsheets",
                    "https://www.googleapis.com/auth/drive"
                ]
                creds = Credentials.from_service_account_info(cred_dict, scopes=scopes)
                client = gspread.authorize(creds)
                st.success("✅ Credentials loaded")
                
                # 3. Process data files
                st.info(f"📊 Processing {len(data_files)} data file(s)...")
                all_data = []
                
                for file in data_files:
                    file_name = file.name
                    
                    # Parse date based on data type
                    date_obj = None
                    
                    if data_type == "Xnurta ADS":
                        # Format: _YYYYMMDD_
                        match = re.search(r'_(\d{8})_', file_name)
                        if match:
                            date_str = match[1]
                            date_obj = datetime.strptime(date_str, "%Y%m%d")
                    else:  # Sellerboard
                        # Format: dd_mm_yyyy
                        match = re.search(r'(\d{2}_\d{2}_\d{4})', file_name)
                        if match:
                            date_str = match[1]
                            date_obj = datetime.strptime(date_str, "%d_%m_%Y")
                    
                    if date_obj:
                        df = pd.read_excel(file)
                        
                        if data_type == "Xnurta ADS":
                            # Add date and ASIN columns for Xnurta
                            df['date'] = date_obj
                            df['ASIN'] = df['Portfolio'].astype(str).str[:10]
                            
                            # Filter by ASIN list
                            df = df[df['ASIN'].isin(asin_list)]
                            
                            # Reorder columns
                            cols = ['Campaign type', 'ASIN'] + [col for col in df.columns 
                                                                if col not in ['Campaign type', 'ASIN']]
                            df = df[cols]
                        else:  # Sellerboard
                            # Add Date column
                            df['Date'] = date_obj.strftime('%Y-%m-%d')
                            
                            # Filter by ASIN list
                            df = df[df['ASIN'].isin(asin_list)]
                        
                        all_data.append(df)
                        st.write(f"✓ Processed: {file_name} ({len(df)} rows)")
                    else:
                        st.warning(f"⚠️ Cannot parse date from: {file_name}")
                
                if not all_data:
                    st.error("❌ No valid data files processed")
                else:
                    # 4. Merge all data
                    st.info("🔗 Merging data...")
                    merged_df = pd.concat(all_data, ignore_index=True)
                    st.success(f"✅ Merged {len(merged_df)} total rows")
                    
                    # Show preview
                    with st.expander("👀 Preview merged data"):
                        st.dataframe(merged_df.head(20))
                        st.write(f"Total rows: {len(merged_df)}")
                        st.write(f"Total columns: {len(merged_df.columns)}")
                    
                    # 5. Upload to Google Sheets
                    st.info("☁️ Uploading to Google Sheets...")
                    
                    # Determine worksheet name
                    worksheet_name = "DATA_XN_ADS" if data_type == "Xnurta ADS" else "DATA_SB_TOTAL"
                    
                    spreadsheet = client.open_by_key(sheet_id)
                    worksheet = spreadsheet.worksheet(worksheet_name)
                    
                    # Clear existing data
                    worksheet.clear()
                    
                    # Upload new data
                    set_with_dataframe(worksheet, merged_df)
                    
                    st.success(f"✅ Successfully uploaded to worksheet: {worksheet_name}")
                    st.balloons()
                    
                    # Show summary
                    st.markdown("---")
                    st.subheader("📈 Upload Summary")
                    col1, col2, col3 = st.columns(3)
                    with col1:
                        st.metric("Files Processed", len(data_files))
                    with col2:
                        st.metric("Total Rows", len(merged_df))
                    with col3:
                        st.metric("Unique ASINs", merged_df['ASIN'].nunique())
                    
                    st.success(f"🔗 [Open Google Sheet](https://docs.google.com/spreadsheets/d/{sheet_id})")
        
        except Exception as e:
            st.error(f"❌ Error: {str(e)}")
            st.exception(e)

# Footer
st.markdown("---")
st.markdown(
    """
    <div style='text-align: center; color: gray;'>
    Made with ❤️ using Streamlit | Upload your data safely to Google Sheets
    </div>
    """,
    unsafe_allow_html=True
)
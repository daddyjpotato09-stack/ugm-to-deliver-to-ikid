import streamlit as st
import pandas as pd
import io
from datetime import datetime

st.set_page_config(page_title="UGM to IKID Inventory Replenishment Hub", layout="wide")

st.title("📦 UGM to IKID 3PL Inventory Replenishment Hub")
st.write("Upload your **Master Inventory Baseline** and **Daily 3PL Export** to generate the physical pick and delivery sheet.")

col1, col2 = st.columns(2)

with col1:
    master_file = st.file_uploader("1. Upload Master Baseline File (.xlsx)", type=["xlsx", "xls"])

with col2:
    tpl_file = st.file_uploader("2. Upload Daily 3PL Export File (.xlsx)", type=["xlsx", "xls"])

if master_file and tpl_file:
    try:
        df_master = pd.read_excel(master_file)
        df_tpl = pd.read_excel(tpl_file)
        
        req_master = ['SKU Name', 'Virtual', 'Maintaining']
        req_tpl = ['SKU Name', 'On Hand']
        
        missing_master = [c for c in req_master if c not in df_master.columns]
        missing_tpl = [c for c in req_tpl if c not in df_tpl.columns]
        
        if missing_master or missing_tpl:
            if missing_master:
                st.error(f"Master file missing required columns: {missing_master}")
            if missing_tpl:
                st.error(f"3PL Export file missing required columns: {missing_tpl}")
        else:
            # Clean SKU strings for exact matching
            df_master['SKU Name'] = df_master['SKU Name'].astype(str).str.strip()
            df_tpl['SKU Name'] = df_tpl['SKU Name'].astype(str).str.strip()
            
            title_col = 'Title' if 'Title' in df_master.columns else 'SKU Name'
            df_m_clean = df_master[['SKU Name', title_col, 'Virtual', 'Maintaining']].copy()
            df_m_clean['Virtual'] = pd.to_numeric(df_m_clean['Virtual'], errors='coerce').fillna(0)
            df_m_clean['Maintaining'] = pd.to_numeric(df_m_clean['Maintaining'], errors='coerce').fillna(0)
            
            df_t_clean = df_tpl[['SKU Name', 'On Hand']].copy()
            df_t_clean['3PL Total System On Hand'] = pd.to_numeric(df_t_clean['On Hand'], errors='coerce').fillna(0)
            df_t_clean = df_t_clean.drop(columns=['On Hand'])
            
            # Merge datasets on SKU Name
            merged = pd.merge(df_m_clean, df_t_clean, on='SKU Name', how='inner')
            
            # Inventory calculation logic
            merged['3PL Physical Stocks Remaining'] = merged['3PL Total System On Hand'] - merged['Virtual']
            merged['Actual Movement'] = merged['Maintaining'] - merged['3PL Physical Stocks Remaining']
            merged['Replenishment Qty'] = merged['Actual Movement'].apply(lambda x: max(0, int(x)))
            
            # Filter moving items requiring replenishment
            moving_items = merged[merged['Replenishment Qty'] > 0].copy()
            
            # Format output columns
            export_df = pd.DataFrame({
                'SKU Name': moving_items['SKU Name'],
                'Title': moving_items[title_col],
                'Maintaining': moving_items['Maintaining'].astype(int),
                'Physical Stocks Target': moving_items['Maintaining'].astype(int),
                'Virtual Stocks': moving_items['Virtual'].astype(int),
                '3PL Physical Stocks Remaining': moving_items['3PL Physical Stocks Remaining'].astype(int),
                'Actual Movement (Products Out)': moving_items['Actual Movement'].astype(int),
                'Replenishment Quantity Needed': moving_items['Replenishment Qty'].astype(int)
            })
            
            # Dashboard Overview Metrics
            st.markdown("---")
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Total Master SKUs", len(df_master))
            m2.metric("Matched 3PL SKUs", len(merged))
            m3.metric("Moving SKUs to Replenish", len(export_df))
            m4.metric("Total Pick Units Needed", int(export_df['Replenishment Quantity Needed'].sum()))
            
            st.subheader("📋 Replenishment Delivery List (Moving Items Only)")
            st.dataframe(export_df, use_container_width=True)
            
            # Dynamic filename generation: UGM-to-deliver-to-IKID-MMM-DD-YYYY.xlsx
            today_str = datetime.now().strftime("%b-%d-%Y")
            dynamic_filename = f"UGM-to-deliver-to-IKID-{today_str}.xlsx"
            
            # Generate downloadable Excel file in memory
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                export_df.to_excel(writer, index=False, sheet_name='Delivery Pick List')
            excel_data = output.getvalue()
            
            st.download_button(
                label=f"📥 Download {dynamic_filename}",
                data=excel_data,
                file_name=dynamic_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
    except Exception as e:
        st.error(f"Error processing files: {e}")
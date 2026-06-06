import streamlit as st
import engine as eng
import re 

st.set_page_config(page_title="YTD Recon Software", layout="wide")


# --- 1. Session State Initialization ---
if 'yearly_data' not in st.session_state:
    months = ["January", "February", "March", "April", "May", "June", 
              "July", "August", "September", "October", "November", "December"]
    st.session_state.yearly_data = {m: {"file": None, "sheet_mapping": {}, "col_mapping": {}} for m in months}

st.title("📅 Year-to-Date Reconciliation Platform")

# --- 2. Sidebar "Pockets" ---
st.sidebar.title("Monthly Pockets")
for month in st.session_state.yearly_data.keys():
    with st.sidebar.expander(f"📁 {month}"):
        uploaded_file = st.file_uploader(f"Source: {month}", type=["xlsx"], key=f"file_up_{month}")
        if uploaded_file:
            st.session_state.yearly_data[month]["file"] = uploaded_file
            st.success(f"{month} Loaded")

# --- 3. Main Interface ---
schema_file = st.file_uploader("📋 Upload Master Yearly Schema (Template)", type=["xlsx"])

if schema_file:
    active_months = [m for m, data in st.session_state.yearly_data.items() if data["file"] is not None]
    
    if not active_months:
        st.info("👈 Please upload at least one month's source data in the sidebar to begin.")
    else:
        st.divider()
        selected_month = st.selectbox("Select Month to Configure", options=active_months)
        
        st.subheader(f"📍 Mapping Configuration: {selected_month}")
        
        current_month_data = st.session_state.yearly_data[selected_month]
        source_file = current_month_data["file"]
        
        source_sheets = eng.get_excel_info(source_file)
        schema_sheets = eng.get_excel_info(schema_file)
        
        previously_selected = list(current_month_data["sheet_mapping"].keys())
        
        selected_sheets = st.multiselect(
            f"Sheets to Reconcile in {selected_month}", 
            options=source_sheets,
            default=previously_selected, 
            key=f"sheets_sel_{selected_month}"
        )
        
        for sheet in selected_sheets:
            with st.expander(f"Mapping: {sheet}", expanded=True):
                existing_col = current_month_data["col_mapping"].get(sheet)
                existing_dest = current_month_data["sheet_mapping"].get(sheet, "")
                
                saved_target_sheet = existing_dest.split("!")[0] if "!" in existing_dest else schema_sheets[0]
                
                left_col, arrow_col, right_col = st.columns([4, 1, 5])
                
                with left_col:
                    st.caption("SOURCE DATA")
                    available_cols = eng.get_column_names(source_file, sheet)
                    default_idx = available_cols.index(existing_col) if existing_col in available_cols else 0
                    
                    current_month_data["col_mapping"][sheet] = st.selectbox(
                        "Column to Sum", options=available_cols, index=default_idx, key=f"src_col_{selected_month}_{sheet}"
                    )
                
                with arrow_col:
                    st.markdown("<h2 style='text-align: center; padding-top: 15px;'>➡️</h2>", unsafe_allow_html=True)
                
                with right_col:
                    st.caption("SCHEMA DESTINATION")
                    d_c1, d_c2, d_c3 = st.columns([3, 3, 2])
                    
                    with d_c1:
                        sh_idx = schema_sheets.index(saved_target_sheet) if saved_target_sheet in schema_sheets else 0
                        dest_sheet = st.selectbox("Target Sheet", options=schema_sheets, index=sh_idx, key=f"dest_sh_{selected_month}_{sheet}")
                    
                    with d_c2:
                        schema_cols = eng.get_column_names(schema_file, dest_sheet)
                        saved_col_letter = ""
                        if "!" in existing_dest:
                            parts = existing_dest.split("!")[1]
                            saved_col_letter = re.sub(r'\d+', '', parts)
                        
                        col_default_idx = 0
                        for idx, col_name in enumerate(schema_cols):
                            if eng.get_column_letter_from_name(schema_file, dest_sheet, col_name) == saved_col_letter:
                                col_default_idx = idx
                                break

                        target_col_name = st.selectbox("Target Column", options=schema_cols, index=col_default_idx, key=f"dest_col_{selected_month}_{sheet}")
                    
                    with d_c3:
                        # --- NEW SELECTBOX ROW LOGIC ---
                        # Create list of rows (1 to 100)
                        row_options = list(range(1, 101))
                        
                        # Extract previously saved row
                        match = re.search(r'\d+', existing_dest)
                        saved_row = int(match.group()) if match else 1
                        
                        # Determine the index (e.g., Row 10 is at index 9)
                        row_index = row_options.index(saved_row) if saved_row in row_options else 0
                        
                        target_row = st.selectbox(
                            "Row", 
                            options=row_options, 
                            index=row_index, 
                            key=f"dest_row_{selected_month}_{sheet}"
                        )

                    # Update final mapping
                    col_letter = eng.get_column_letter_from_name(schema_file, dest_sheet, target_col_name)
                    current_month_data["sheet_mapping"][sheet] = f"{dest_sheet}!{col_letter}{target_row}"

        # --- 4. Execution ---
        st.divider()
        if st.button("🚀 Run Full Yearly Reconciliation", type="primary", use_container_width=True):
            try:
                with st.spinner("Compiling Year-to-Date Data..."):
                    output_data = eng.run_yearly_recon(st.session_state.yearly_data, schema_file)
                    st.success("Yearly Reconciliation Complete!")
                    st.download_button(
                        label="📥 Download Yearly Master Report",
                        data=output_data,
                        file_name="Yearly_Reconciled_Report.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
            except Exception as e:
                st.error(f"Error during yearly run: {e}")

import streamlit as st
import pandas as pd
from rapidfuzz import process, fuzz
import io
import re

# set page config
st.set_page_config(
    page_title="Port Invoice Excel Reconciliation",
    page_icon="⚓",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Initialize session state for language
if 'language' not in st.session_state:
    st.session_state['language'] = 'ar'

# Translations Dictionary
translations = {
    'en': {
        'title': "Port Invoice Excel Reconciliation",
        'header_branding': "BY Ali Naser Sawad IT applications support department",
        'upload_file_a': "Upload Original File (File A)",
        'upload_file_b': "Upload Comparison File (File B)",
        'select_sheet_a': "Select Sheet for File A",
        'select_sheet_b': "Select Sheet for File B",
        'key_column_a': "Select Matching Columns in File A (e.g. Vessel + Company)",
        'key_column_b': "Select Matching Key Column in File B",
        'add_columns_b': "Select Columns from File B to Add to File A",
        'compare_column_a': "Select Value Column in File A (e.g., Total Amount)",
        'compare_column_b': "Select Value Column in File B (e.g., Total Amount)",
        'process_btn': "Process Reconciliation",
        'results_title': "Reconciliation Results",
        'download_btn': "Download Excel Report",
        'sidebar_lang': "Language / اللغة",
        'status_match': "Match",
        'status_mismatch': "Mismatch",
        'status_not_found_b': "Not Found in File B",
        'status_unmatched_b': "Unmatched Row from File B",
        'metric_total_a': "Total Rows in File A",
        'metric_total_b': "Total Rows in File B",
        'metric_matches': "Exact/Fuzzy Matches",
        'metric_mismatches': "Value Mismatches",
        'metric_unmatched_b': "Unmatched Rows from File B (Appended)",
        'fuzzy_threshold': "Fuzzy Matching Threshold (0-100)",
        'fuzzy_explanation': "Higher value means stricter matching (100 = Exact match). 85-90 is good for company names.",
        'step_1': "Step 1: Upload Files",
        'step_1_desc': "Upload both Excel files you want to compare.",
        'step_2': "Step 2: Column Mapping",
        'step_2_desc': "Select the columns that represent unique identifiers (like Invoice No, Voyage No) and values to compare.",
        'step_3': "Step 3: Process",
        'step_3_desc': "Click the button to run the reconciliation.",
        'error_no_file': "Please upload both files to proceed.",
    },
    'ar': {
        'title': "مطابقات اكسلات فواتير الميناء",
        'header_branding': "BY Ali Naser Sawad IT applications support department",
        'upload_file_a': "تحميل الملف الأصلي (الملف الأول)",
        'upload_file_b': "تحميل ملف المقارنة (الملف الثاني)",
        'select_sheet_a': "اختر ورقة العمل للملف الأول",
        'select_sheet_b': "اختر ورقة العمل للملف الثاني",
        'key_column_a': "اختر أعمدة المفتاح في الملف الأول (مثل اسم السفينة + اسم الشركة)",
        'key_column_b': "اختر عمود المفتاح المطابق في الملف الثاني",
        'add_columns_b': "اختر أعمدة من الملف الثاني لإضافتها للملف الأول",
        'compare_column_a': "اختر عمود القيمة في الملف الأول (مثلاً الإجمالي)",
        'compare_column_b': "اختر عمود القيمة في الملف الثاني للمقارنة",
        'process_btn': "بدء المطابقة",
        'results_title': "نتائج المطابقة",
        'download_btn': "تحميل تقرير الإكسل",
        'sidebar_lang': "الغة / Language",
        'status_match': "تطابق",
        'status_mismatch': "عدم تطابق في القيمة",
        'status_not_found_b': "غير موجود في الملف الثاني",
        'status_unmatched_b': "صف غير موجود في الملف الأول (تم إلحاقه)",
        'metric_total_a': "إجمالي الصفوف في الملف الأول",
        'metric_total_b': "إجمالي الصفوف في الملف الثاني",
        'metric_matches': "طابق (تام/تقريبي)",
        'metric_mismatches': "اختلاف في القيمة",
        'metric_unmatched_b': "صفوف غير مطابقة من الملف الثاني (تم إلحاقها)",
        'fuzzy_threshold': "دقة المطابقة التقريبية (0-100)",
        'fuzzy_explanation': "القيمة الأعلى تعني مطابقة أدق (100 = تطابق تام). 85-90 مناسبة لأسماء الشركات.",
        'step_1': "الخطوة 1: تحميل الملفات",
        'step_1_desc': "قم بتحميل ملفي الإكسل المراد مطابقتهما.",
        'step_2': "الخطوة 2: تحديد الأعمدة",
        'step_2_desc': "حدد الأعمدة التي تمثل المعرفات الفريدة (مثل رقم الفاتورة) والقيم المراد مجارنتها.",
        'step_3': "الخطوة 3: المعالجة",
        'step_3_desc': "اضغط على الزر لبدء عملية المطابقة.",
        'error_no_file': "يرجى تحميل كلا الملفين للمتابعة.",
    }
}

# Helper Function to get text
def get_text(key):
    lang = st.session_state['language']
    return translations[lang].get(key, key)

# Sidebar for Language
with st.sidebar:
    st.header("⚙️ Settings / الإعدادات")
    lang_choice = st.radio(
        get_text('sidebar_lang'),
        ('العربية', 'English'),
        index=0 if st.session_state['language'] == 'ar' else 1
    )
    
    if lang_choice == 'العربية':
        st.session_state['language'] = 'ar'
    else:
        st.session_state['language'] = 'en'

    st.markdown("---")
    fuzzy_threshold = st.slider(
        get_text('fuzzy_threshold'),
        min_value=50, max_value=100, value=85,
        help=get_text('fuzzy_explanation')
    )

# Apply RTL for Arabic
if st.session_state['language'] == 'ar':
    st.markdown("""
        <style>
            .stApp {
                direction: rtl;
                text-align: right;
            }
            .stMarkdown, .stButton, .stRadio, .stSelectbox, .stFileUploader, .stMetric {
                text-align: right;
            }
            h1, h2, h3, h4, h5, h6 {
                text-align: right;
                font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            }
            .stDataFrame {
                direction: ltr; /* Keep tables LTR generally better for numbers but can be changed */
            }
        </style>
    """, unsafe_allow_html=True)
else:
     st.markdown("""
        <style>
            .stApp {
                direction: ltr;
                text-align: left;
            }
        </style>
    """, unsafe_allow_html=True)


# Main Header
st.title(get_text('title'))
st.markdown(f"**{get_text('header_branding')}**")
st.markdown("---")


# File Upload Section
col1, col2 = st.columns(2)

uploaded_file_a = col1.file_uploader(get_text('upload_file_a'), type=['xlsx', 'xls', 'csv'], key="file_a")
uploaded_file_b = col2.file_uploader(get_text('upload_file_b'), type=['xlsx', 'xls', 'csv'], key="file_b")

def load_data(file):
    if file is None:
        return None
    try:
        if file.name.endswith('.csv'):
            return pd.read_csv(file)
        else:
            xl = pd.ExcelFile(file)
            if len(xl.sheet_names) > 1:
                return xl
            else:
                return pd.read_excel(file)
    except Exception as e:
        st.error(f"Error loading file: {e}")
        return None

data_a = load_data(uploaded_file_a)
data_b = load_data(uploaded_file_b)

df_a = None
df_b = None

# Sheet Selection Logic
if data_a:
    if isinstance(data_a, pd.ExcelFile):
        sheet_a = col1.selectbox(get_text('select_sheet_a'), data_a.sheet_names)
        df_a = pd.read_excel(uploaded_file_a, sheet_name=sheet_a)
    else:
        df_a = data_a

if data_b:
    if isinstance(data_b, pd.ExcelFile):
        sheet_b = col2.selectbox(get_text('select_sheet_b'), data_b.sheet_names)
        df_b = pd.read_excel(uploaded_file_b, sheet_name=sheet_b)
    else:
        df_b = data_b

    # Updated Normalization Function for Arabic/English Company Names
    def normalize_company_name(name):
        if not isinstance(name, str):
            return str(name)
        
        # Pre-clean for mapping check
        name_clean = name.strip()
        
        # Apply Manual Mappings First (Exact or Substring match from the Manual Tool)
        if 'manual_mappings' in st.session_state:
             for key, val in st.session_state['manual_mappings'].items():
                 # key is from File A (the "master"), val is from File B (the "target")
                 # BUT wait, we normalize both A and B. 
                 # If this name is from A, we want to map it to B? Or vice versa?
                 # Actually, we normalize to a COMMON representation.
                 # If user says "A = B", we should probably change A to B, or B to A.
                 # Let's say we normalize everything to the lowercase version of the "Target" (B).
                 
                 # Check if the current name is the Key (from A)
                 if key == name_clean:
                     return val.lower().strip() # Return mapped value directly
                 
                 # Check if it's the Value (from B) - keep it as is (or lower)
                 if val == name_clean:
                     return val.lower().strip()

        name = name.lower().strip()

        # Remove common prefixes first
        prefixes = ["the ", "al ", "el ", "شركة ", "agent ", "messrs ", "السادة "]
        for prefix in prefixes:
            if name.startswith(prefix):
                name = name[len(prefix):].strip()

        # Remove common suffixes - order matters (longer first)
        suffixes = [
            " co", " ltd", " inc", " limited", " corporation", " services", " marine",
            " llc", " s.a.r.l", " s.a.", " shipping", " agency", " agencies",
            " logistics", " group", " holding", " international",
            " للخدمات البحرية", " للملاحة", " للخدمات الملاحية", " للتجارة", " للمقاولات",
            " المحدودة", " للخدمات", " البحرية", " وكالة", " وكالات", " والتوكيلات",
            " غروب", " القابضة", " الدولية"
        ]
        
        for suffix in suffixes:
            if name.endswith(suffix):
                name = name[:-len(suffix)].strip()
        
        # Replace special chars with space (e.g. MU.MAYSORA -> MU MAYSORA) for better tokenization
        name = re.sub(r'[^\w\s]', ' ', name)
        
        # Remove extra spaces
        name = re.sub(r'\s+', ' ', name).strip()
                
        return name

    if df_a is not None and df_b is not None:
        st.markdown("### " + get_text('step_2_desc'))

        # Initialize session state for mappings if not exists
        if 'manual_mappings' not in st.session_state:
            st.session_state['manual_mappings'] = {}

        # Column Selection
        col_sel_1, col_sel_2 = st.columns(2)
        
        # Multi-Column Matching
        key_cols_a = col_sel_1.multiselect(
            get_text('key_column_a'), 
            df_a.columns,
            help="Select one or more columns to match on (e.g. Vessel Name AND Company Name)."
        )
        
        # Mapping B columns to A keys
        key_cols_b = []
        if key_cols_a:
            st.markdown("**Map Columns from File B to File A Keys:**")
            cols_map_container = st.container()
            for col_a in key_cols_a:
                col_b = cols_map_container.selectbox(f"Match '{col_a}' with:", df_b.columns, key=f"map_{col_a}")
                key_cols_b.append(col_b)
            
            # --- Manual Mapping UI ---
            with st.expander("🛠️ Manual Mapping / تخصيص المطابقات يدوياً", expanded=False):
                st.info("Here you can manually link a specific value from File A to a value in File B (e.g. Link 'Golden Masts' to 'Al-Sawari'). This overrides the auto-match.")
                
                # We need to pick WHICH key column to map on if multiple are selected.
                # Simplification: Allow mapping on the FIRST key column usually (Company Name or Vessel)
                target_key_col_idx = 0
                if len(key_cols_a) > 1:
                    target_key_col_idx = st.selectbox("Select Column to Map Values For:", range(len(key_cols_a)), format_func=lambda x: key_cols_a[x])
                
                col_a_name = key_cols_a[target_key_col_idx]
                col_b_name = key_cols_b[target_key_col_idx]
                
                # Get Unique Values
                unique_a = sorted(df_a[col_a_name].astype(str).unique())
                unique_b = sorted(df_b[col_b_name].astype(str).unique())
                
                m_col1, m_col2, m_col3 = st.columns([2, 2, 1])
                val_a_select = m_col1.selectbox(f"Value from File A ({col_a_name})", unique_a, key="val_a_manual")
                val_b_select = m_col2.selectbox(f"Value from File B ({col_b_name})", unique_b, key="val_b_manual")
                
                if m_col3.button("Add Mapping / إضافة"):
                    st.session_state['manual_mappings'][val_a_select] = val_b_select
                    st.success(f"Mapped: {val_a_select} -> {val_b_select}")
                
                # Display Current Mappings
                if st.session_state['manual_mappings']:
                    st.write("Current Mappings:")
                    # Convert to DF for display
                    mapping_df = pd.DataFrame(list(st.session_state['manual_mappings'].items()), columns=['File A Value', 'File B Value'])
                    st.dataframe(mapping_df, hide_index=True)
                    
                    if st.button("Clear All Mappings / مسح الكل"):
                        st.session_state['manual_mappings'] = {}
                        st.experimental_rerun()
             # -------------------------

        # Allow adding ANY column from B
        avail_cols_b = [c for c in df_b.columns if c not in key_cols_b] 
        cols_to_add = col_sel_2.multiselect(get_text('add_columns_b'), avail_cols_b)
        
        compare_val_a = col_sel_1.selectbox(get_text('compare_column_a'), [c for c in df_a.columns if c not in key_cols_a])
        compare_val_b = col_sel_2.selectbox(get_text('compare_column_b'), df_b.columns) 
        
        if st.button(get_text('process_btn'), type="primary"):
            if not key_cols_a:
                st.error("Please select at least one key column to match on.")
            else:
                with st.spinner("Processing... / جاري المعالجة..."):
                    
                    # 1. Prepare Data Copies
                    df_a_processed = df_a.copy()
                    df_b_processed = df_b.copy()
                    
                    # Normalize Keys
                    # Create normalized versions for matching columns
                    for i, col in enumerate(key_cols_a):
                        df_a_processed[f'norm_key_{i}'] = df_a_processed[col].astype(str).apply(normalize_company_name)
                    
                    for i, col in enumerate(key_cols_b):
                        df_b_processed[f'norm_key_{i}'] = df_b_processed[col].astype(str).apply(normalize_company_name)

                    matches = [] 
                    results = []
                    
                    # Prepare B for faster lookup? 
                    # If multiple keys, we iterate. Optimization: Index by first key if possible?
                    # For fuzzy matching across multiple columns, we need to compare A row vs ALL B rows (or a subset).
                    # Let's do simple iteration first as dataset size is likely small (<5000 rows).
                    
                    b_indices = df_b_processed.index.tolist()
                    used_b_indices = set()
                    output_rows = []
                    
                    # Process Rows from A
                    for idx_a, row_a in df_a_processed.iterrows():
                        best_match_idx = None
                        best_match_score = 0
                        
                        # Find best match in B
                        for idx_b in b_indices:
                            row_b = df_b_processed.loc[idx_b]
                            
                            # Calculate average score across all keys
                            current_total_score = 0
                            
                            for i in range(len(key_cols_a)):
                                key_a_val = row_a[f'norm_key_{i}']
                                key_b_val = row_b[f'norm_key_{i}']
                                
                                # Use token_set_ratio
                                score = fuzz.token_set_ratio(key_a_val, key_b_val)
                                current_total_score += score
                            
                            avg_score = current_total_score / len(key_cols_a)
                            
                            if avg_score > best_match_score:
                                best_match_score = avg_score
                                best_match_idx = idx_b
                        
                        # Check threshold
                        status = get_text('status_not_found_b')
                        matched_key_display = None
                        
                        # Setup new row dict based on A
                        # Drop temp cols
                        new_row = {k: v for k, v in row_a.items() if not k.startswith('norm_key_')}
                        val_a = row_a[compare_val_a]

                        if best_match_score >= fuzzy_threshold and best_match_idx is not None:
                            real_idx_b = best_match_idx
                            row_b = df_b.loc[real_idx_b] # Get from original B
                            val_b = row_b[compare_val_b]
                            
                            used_b_indices.add(real_idx_b)

                            # Add columns from B
                            for col in cols_to_add:
                                new_row[col] = row_b[col]
                            
                            # Compare Values
                            try:
                                val_a_clean = str(val_a).replace(',', '').strip()
                                val_b_clean = str(val_b).replace(',', '').strip()
                                
                                if val_a_clean == '' or val_a_clean.lower() == 'nan': val_a_clean = 0
                                if val_b_clean == '' or val_b_clean.lower() == 'nan': val_b_clean = 0
                                
                                num_a = float(val_a_clean)
                                num_b = float(val_b_clean)
                                
                                if abs(num_a - num_b) < 1.0:
                                    status = get_text('status_match')
                                else:
                                    status = f"{get_text('status_mismatch')} ({val_a} vs {val_b})"
                            except:
                                if str(val_a).strip() == str(val_b).strip():
                                    status = get_text('status_match')
                                else:
                                    status = f"{get_text('status_mismatch')} ({val_a} vs {val_b})"
                                
                            matched_key_display = f"{row_b[key_cols_b[0]]}..." # Show first key
                        else:
                            # No match found
                            for col in cols_to_add:
                                new_row[col] = None
                            matched_key_display = "No Match"
                            best_match_score = 0 # reset if threshold not met
                        
                        new_row['Match Score'] = best_match_score
                        new_row['Matched Key'] = matched_key_display
                        new_row['Status'] = status
                        
                        output_rows.append(new_row)
                    
                    # Process Unmatched from B
                    all_b_indices = set(df_b.index)
                    unmatched_b_indices = all_b_indices - used_b_indices
                    
                    unmatched_rows_b_list = []
                    
                    for idx_b in unmatched_b_indices:
                        row_b = df_b.loc[idx_b]
                        
                        # Create row with nulls for A cols
                        new_row_b = {col: None for col in df_a.columns}
                        
                        # Fill B columns
                        for col in cols_to_add:
                            new_row_b[col] = row_b[col]
                        
                        # Put the key from B into A's key column for reference
                        # Use first key column of A to store the B key info
                        if key_cols_a:
                             new_row_b[key_cols_a[0]] = f"[{row_b[key_cols_b[0]]}]"
                        
                        if compare_val_b in row_b and compare_val_a in new_row_b:
                             new_row_b[compare_val_a] = row_b[compare_val_b]

                        new_row_b['Status'] = get_text('status_unmatched_b')
                        new_row_b['Match Score'] = 0
                        
                        unmatched_rows_b_list.append(new_row_b)
            
            # Construct Final DataFrame
            final_df = pd.DataFrame(output_rows)
            
            if unmatched_rows_b_list:
                df_unmatched = pd.DataFrame(unmatched_rows_b_list)
                final_df = pd.concat([final_df, df_unmatched], ignore_index=True)
                
            # Metrics
            st.divider()
            m1, m2, m3, m4 = st.columns(4)
            m1.metric(get_text('metric_total_a'), len(df_a))
            m2.metric(get_text('metric_total_b'), len(df_b))
            
            # Simple counts based on Status string
            match_txt = get_text('status_match')
            mismatch_txt = get_text('status_mismatch')
            unmatched_txt = get_text('status_unmatched_b')
            
            count_match = final_df['Status'].apply(lambda x: 1 if match_txt in str(x) else 0).sum()
            count_mismatch = final_df['Status'].apply(lambda x: 1 if mismatch_txt in str(x) else 0).sum()
            count_unmatched_b = len(unmatched_rows_b_list)
            
            m3.metric(get_text('metric_matches'), int(count_match))
            m4.metric(get_text('metric_unmatched_b'), int(count_unmatched_b))
            
            # Display
            st.write(f"**{get_text('results_title')}**")
            
            def highlight_status(row):
                s = str(row['Status'])
                if match_txt in s:
                    return ['background-color: #d4edda'] * len(row)
                elif mismatch_txt in s:
                    return ['background-color: #fff3cd'] * len(row)
                elif unmatched_txt in s:
                    return ['background-color: #e2e3e5'] * len(row)
                else: 
                    return ['background-color: #f8d7da'] * len(row)

            try:
                st.dataframe(final_df.style.apply(highlight_status, axis=1), use_container_width=True)
            except:
                st.dataframe(final_df)
                
            # Export
            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
                final_df.to_excel(writer, sheet_name='Reconciliation', index=False)
                workbook = writer.book
                worksheet = writer.sheets['Reconciliation']
                
                # Add a simple format for the header
                header_fmt = workbook.add_format({'bold': True, 'bg_color': '#D3D3D3', 'border': 1})
                for col_num, value in enumerate(final_df.columns.values):
                    worksheet.write(0, col_num, value, header_fmt)
                    
            buffer.seek(0)
            st.download_button(
                label=get_text('download_btn'),
                data=buffer,
                file_name="Port_Reconciliation_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

else:
    if not (uploaded_file_a and uploaded_file_b):
        st.info(get_text('step_1_desc'))

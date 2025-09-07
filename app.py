import streamlit as st
import pandas as pd
from extract_mcqs import (
    extract_questions_from_docx,
    extract_questions_from_text,
    extract_questions_from_pdf,
    extract_questions_from_docx_paragraphs,
    to_excel_bytes,
)
import pdfplumber
from docx import Document
from pdf2docx import Converter
from io import BytesIO
import tempfile
import os

# Initialize session state variables at the very top
if 'current_df' not in st.session_state:
    st.session_state.current_df = pd.DataFrame()
if 'extracted' not in st.session_state:
    st.session_state.extracted = False
if 'raw_text' not in st.session_state:
    st.session_state.raw_text = ""
if 'file_uploaded' not in st.session_state:
    st.session_state.file_uploaded = False
if 'text_extracted' not in st.session_state:
    st.session_state.text_extracted = False
if 'widget_key' not in st.session_state:
    st.session_state.widget_key = 0
if 'show_preview' not in st.session_state:
    st.session_state.show_preview = False

def process_and_display(df):
    """Helper function to display results, summary, chart/table, and download button, with editing features."""
    if df.empty:
        st.warning("No questions were found in the input. Please check the format.")
        return

    # Reset index and set Sr No to ensure it's a clean, ordered integer sequence
    df = df.reset_index(drop=True)
    df.index = df.index + 1
    df['Sr No'] = df.index
    
    # Store DataFrame in session state and set extraction flag
    st.session_state.current_df = df.copy()
    st.session_state.extracted = True
    
    st.success(f"Successfully extracted {len(df)} questions!")
    st.write("### Data Summary & Visualization")
    # Compute summary stats
    empty_counts = st.session_state.current_df.isnull().sum() + (st.session_state.current_df == '').sum()
    filled_counts = len(st.session_state.current_df) - empty_counts
    percent_filled = (filled_counts / len(st.session_state.current_df) * 100).round(1)
    # Find Sr No of empty cells for each column
    empty_sr_nos = {}
    for col in st.session_state.current_df.columns:
        mask = st.session_state.current_df[col].isnull() | (st.session_state.current_df[col] == '')
        empty_sr_nos[col] = ', '.join(st.session_state.current_df.loc[mask, 'Sr No'].astype(str)) if 'Sr No' in st.session_state.current_df.columns else ', '.join(map(str, st.session_state.current_df.index[mask] + 1))
    summary_df = pd.DataFrame({
        'Empty Cells': empty_counts,
        'Filled Cells': filled_counts,
        '% Filled': percent_filled,
        'Empty Sr Nos': pd.Series(empty_sr_nos)
    })
    st.dataframe(summary_df, use_container_width=True)

    st.write("### Data Editing & Export")
    edit_tab, fill_tab, add_tab = st.tabs(["Edit Table", "Fill Only Empty Cells", "Add Manual Rows"])

    # --- Edit Table Tab ---
    with edit_tab:
        st.write("You can edit any cell in the table below. The exported Excel will use your changes.")
        st.info("💡 **Tip:** Make all your edits at once, then download. Switching tabs may cause the table to refresh.")
        
        edited_df = st.data_editor(
            st.session_state.current_df, 
            use_container_width=True, 
            num_rows="dynamic", 
            key=f"edit_full_{st.session_state.widget_key}"
        )
        
        # Update session state with edited DataFrame
        if not edited_df.equals(st.session_state.current_df):
            st.session_state.current_df = edited_df.copy()
            st.success("✅ Changes saved to session state!")
        
        st.write("#### Download Edited Table")
        col1, col2 = st.columns(2)
        with col1:
            excel_bytes = to_excel_bytes(st.session_state.current_df)
            st.download_button(
                label="📥 Download Excel File",
                data=excel_bytes,
                file_name="Questions_Extracted.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"download_excel_{st.session_state.widget_key}"
            )
        with col2:
            csv_bytes = st.session_state.current_df.to_csv(index=False).encode('utf-8')
            st.download_button(
                label="📥 Download CSV File",
                data=csv_bytes,
                file_name="Questions_Extracted.csv",
                mime="text/csv",
                key=f"download_csv_{st.session_state.widget_key}"
            )

    # --- Fill Only Empty Cells Tab ---
    with fill_tab:
        # Build a DataFrame of empty cells: Sr No, Column, Value
        empty_cells = []
        for idx, row in st.session_state.current_df.iterrows():
            for col in st.session_state.current_df.columns:
                if pd.isnull(row[col]) or row[col] == '':
                    empty_cells.append({
                        'Sr No': row['Sr No'] if 'Sr No' in row else idx + 1,
                        'Column': col,
                        'Value': ''
                    })
        if empty_cells:
            empty_cells_df = pd.DataFrame(empty_cells)
            st.write("Fill in the empty cells below. After filling, click 'Apply to Main Table'.")
            
            # Store empty cells in session state if not already stored
            if 'empty_cells_df' not in st.session_state:
                st.session_state.empty_cells_df = empty_cells_df.copy()
            
            filled_cells_df = st.data_editor(
                st.session_state.empty_cells_df, 
                use_container_width=True, 
                num_rows="dynamic", 
                key=f"edit_empty_{st.session_state.widget_key}"
            )
            
            # Update session state with edited data
            if not filled_cells_df.equals(st.session_state.empty_cells_df):
                st.session_state.empty_cells_df = filled_cells_df.copy()
            
            if st.button("Apply to Main Table", key=f"apply_empty_{st.session_state.widget_key}"):
                # Update the main DataFrame with the filled values
                for _, row in st.session_state.empty_cells_df.iterrows():
                    sr_no = row['Sr No']
                    col = row['Column']
                    val = row['Value']
                    # Find the row in df with this Sr No
                    mask = (st.session_state.current_df['Sr No'] == str(sr_no)) | (st.session_state.current_df['Sr No'] == int(sr_no))
                    st.session_state.current_df.loc[mask, col] = val
                st.success("Filled values have been applied to the main table. Switch to 'Edit Table' to see or export.")
                st.session_state.widget_key += 1
                st.rerun()
        else:
            st.info("No empty cells to fill!")

    # --- Add Manual Rows Tab ---
    with add_tab:
        st.write("Add new MCQ rows manually. Fill in the details below and click 'Add Row'.")
        
        # Get the next Sr No
        if len(st.session_state.current_df) > 0:
            try:
                max_sr = max([int(str(x)) for x in st.session_state.current_df['Sr No'] if str(x).isdigit()])
                next_sr = max_sr + 1
            except:
                next_sr = len(st.session_state.current_df) + 1
        else:
            next_sr = 1
        
        with st.form(f"add_manual_row_{st.session_state.widget_key}"):
            sr_no = st.number_input("Sr No", value=next_sr, min_value=1, step=1, key=f"sr_no_{st.session_state.widget_key}")
            question_text = st.text_area("Question Text", height=100, key=f"question_text_{st.session_state.widget_key}")
            col1, col2 = st.columns(2)
            with col1:
                option1 = st.text_input("Option 1", key=f"option1_{st.session_state.widget_key}")
                option2 = st.text_input("Option 2", key=f"option2_{st.session_state.widget_key}")
            with col2:
                option3 = st.text_input("Option 3", key=f"option3_{st.session_state.widget_key}")
                option4 = st.text_input("Option 4", key=f"option4_{st.session_state.widget_key}")
            solution_text = st.text_input("Solution Text (e.g., (2) Option 2)", key=f"solution_text_{st.session_state.widget_key}")
            
            if st.form_submit_button("Add Row"):
                if question_text.strip():  # Only add if question is not empty
                    new_row = {
                        'Sr No': str(sr_no),
                        'Question Text': question_text.strip(),
                        'Option 1 Text': option1.strip(),
                        'Option 2 Text': option2.strip(),
                        'Option 3 Text': option3.strip(),
                        'Option 4 Text': option4.strip(),
                        'Solution Text': solution_text.strip()
                    }
                    # Add to session state DataFrame
                    st.session_state.current_df = pd.concat([st.session_state.current_df, pd.DataFrame([new_row])], ignore_index=True)
                    st.session_state.widget_key += 1
                    st.success(f"Row {sr_no} added successfully! Switch to 'Edit Table' to see the updated table.")
                    st.rerun()
                else:
                    st.error("Question Text is required!")

def reset_session_state():
    """Reset all session state variables"""
    st.session_state.current_df = pd.DataFrame()
    st.session_state.extracted = False
    st.session_state.raw_text = ""
    st.session_state.file_uploaded = False
    st.session_state.text_extracted = False
    st.session_state.widget_key = 0
    st.session_state.show_preview = False
    if 'empty_cells_df' in st.session_state:
        del st.session_state.empty_cells_df
    st.rerun()

def main():
    """Streamlit UI for MCQ Extraction."""
    st.set_page_config(page_title="MCQ Extractor", page_icon="📝", layout="wide")

    st.title("📝 Dynamic MCQ Extractor")
    st.write(
        "Extract multiple-choice questions from raw text or a `.docx` file "
        "and convert them into a downloadable Excel file."
    )
    
    # Add reset button in the top right
    col1, col2, col3 = st.columns([1, 1, 1])
    with col3:
        if st.button("🔄 Reset App", key="reset_app_btn"):
            reset_session_state()
    
    # Show current status
    if st.session_state.extracted and not st.session_state.current_df.empty:
        st.info(f"📊 Currently loaded: {len(st.session_state.current_df)} questions")

    tab1, tab2 = st.tabs(["Paste Text", "Upload DOCX File"])

    with tab1:
        st.header("Paste Raw Text")
        text_input = st.text_area(
            "Paste your questions here:",
            height=250,
            placeholder="1. What is ...?\n(1) Option A\n(2) Option B\nSol. Answer (1)",
            key=f"text_input_{st.session_state.widget_key}"
        )
        if st.button("Extract from Text", key=f"text_button_{st.session_state.widget_key}"):
            if text_input:
                with st.spinner("Processing text..."):
                    st.session_state.raw_text = text_input
                    st.session_state.text_extracted = True
                    df_questions = extract_questions_from_text(text_input)
                    process_and_display(df_questions)
            else:
                st.info("Please paste some text to process.")

    with tab2:
        st.header("Upload a DOCX or PDF File")
        uploaded_file = st.file_uploader(
            "Choose a DOCX or PDF file",
            type=['docx', 'pdf'],
            help="Upload a .docx or .pdf file with standard MCQ formatting.",
            key=f"file_uploader_{st.session_state.widget_key}"
        )
        show_raw = st.checkbox("Show Extracted Raw Text (for debugging)", key=f"show_raw_{st.session_state.widget_key}")
        raw_text = None
        if uploaded_file is not None:
            st.session_state.file_uploaded = True
            file_type = uploaded_file.name.lower().split('.')[-1]
            if file_type == 'pdf':
                st.info("You can extract from specific pages. Enter page numbers or ranges (e.g., 2-4,6):")
                page_range_str = st.text_input("Pages to extract (leave blank for all):", value="", key=f"pdf_pages_{st.session_state.widget_key}")
                if page_range_str.strip():
                    page_range = []
                    for part in page_range_str.split(','):
                        if '-' in part:
                            start, end = part.split('-')
                            page_range.extend(list(range(int(start)-1, int(end))))
                        else:
                            page_range.append(int(part)-1)
                else:
                    page_range = None
                if st.button("Extract Questions from PDF", key=f"pdf_extract_btn_{st.session_state.widget_key}"):
                    with st.spinner("Extracting text from PDF and parsing MCQs..."):
                        import pdfplumber
                        text_lines = []
                        with pdfplumber.open(uploaded_file) as pdf:
                            if page_range is not None:
                                pages = [pdf.pages[i] for i in page_range if 0 <= i < len(pdf.pages)]
                            else:
                                pages = pdf.pages
                            for page in pages:
                                page_text = page.extract_text()
                                if page_text:
                                    lines = [line for line in page_text.split('\n') if line.strip()]
                                    text_lines.extend(lines)
                        raw_text = '\n'.join(text_lines)
                        st.session_state.raw_text = raw_text
                        st.session_state.text_extracted = True
                        df_questions = extract_questions_from_text(raw_text)
                        process_and_display(df_questions)
                    if show_raw and raw_text:
                        with st.expander("Raw Extracted Text", expanded=False):
                            st.code(raw_text)
            elif file_type == 'docx':
                st.info("You can extract by paragraph range or by page range (estimated by paragraphs per page).")
                extract_mode = st.radio("Extraction Mode", ["Paragraphs", "Pages"], horizontal=True, key=f"extract_mode_{st.session_state.widget_key}")
                doc = Document(uploaded_file)
                content = [p.text for p in doc.paragraphs if p.text.strip()]
                total_paragraphs = len(content)
                if extract_mode == "Paragraphs":
                    start_par = st.number_input("Start Paragraph (1-based)", min_value=1, value=1, step=1, key=f"start_par_{st.session_state.widget_key}")
                    end_par = st.number_input("End Paragraph (inclusive)", min_value=start_par, value=min(start_par+9, total_paragraphs), step=1, key=f"end_par_{st.session_state.widget_key}")
                    if show_raw:
                        selected = content[start_par-1:end_par]
                        raw_text = '\n'.join(selected)
                    if st.button("Extract Questions from File", key=f"docx_extract_btn_{st.session_state.widget_key}"):
                        with st.spinner("Processing file..."):
                            df_questions = extract_questions_from_docx_paragraphs(uploaded_file, start_par, end_par)
                            st.session_state.raw_text = '\n'.join(content[start_par-1:end_par])
                            st.session_state.text_extracted = True
                            process_and_display(df_questions)
                    if show_raw and raw_text:
                        with st.expander("Raw Extracted Text", expanded=False):
                            st.code(raw_text)
                else:  # Pages mode
                    paragraphs_per_page = st.number_input("Paragraphs per Page (estimate)", min_value=1, value=30, step=1, key=f"par_per_page_{st.session_state.widget_key}")
                    total_pages = (total_paragraphs + paragraphs_per_page - 1) // paragraphs_per_page
                    start_page = st.number_input("Start Page (1-based)", min_value=1, value=1, step=1, max_value=total_pages, key=f"start_page_{st.session_state.widget_key}")
                    end_page = st.number_input("End Page (inclusive)", min_value=start_page, value=min(start_page+2, total_pages), step=1, max_value=total_pages, key=f"end_page_{st.session_state.widget_key}")
                    # Map page range to paragraph range
                    start_par = (start_page - 1) * paragraphs_per_page + 1
                    end_par = min(end_page * paragraphs_per_page, total_paragraphs)
                    st.write(f"This will extract paragraphs {start_par} to {end_par} (out of {total_paragraphs})")
                    if show_raw:
                        selected = content[start_par-1:end_par]
                        raw_text = '\n'.join(selected)
                    if st.button("Extract Questions from Selected Pages", key=f"docx_pages_extract_btn_{st.session_state.widget_key}"):
                        with st.spinner("Processing file..."):
                            df_questions = extract_questions_from_docx_paragraphs(uploaded_file, start_par, end_par)
                            st.session_state.raw_text = '\n'.join(content[start_par-1:end_par])
                            st.session_state.text_extracted = True
                            process_and_display(df_questions)
                    if show_raw and raw_text:
                        with st.expander("Raw Extracted Text", expanded=False):
                            st.code(raw_text)

    # Display current data if extracted
    if st.session_state.extracted and not st.session_state.current_df.empty:
        st.markdown("---")
        st.header("📊 Current Extracted Data")
        
        # Check if there are any empty cells
        has_empty_cells = st.session_state.current_df.isnull().any().any() or (st.session_state.current_df == '').any().any()
        
        if has_empty_cells:
            st.warning("⚠️ Some cells are empty. Use the 'Fill Empty Cells' section below to complete the data.")
            
            # Show main table with empty cells highlighted
            st.subheader("📋 Main Table (Empty cells highlighted in red)")
            
            # Create a styled dataframe to highlight empty cells
            def highlight_empty_cells(val):
                if pd.isnull(val) or val == '':
                    return 'background-color: #ffcccc'  # Light red background
                return ''
            
            styled_df = st.session_state.current_df.style.applymap(highlight_empty_cells)
            st.dataframe(styled_df, use_container_width=True)
            
            # Empty cells filling section
            st.markdown("---")
            st.header("🔧 Fill Empty Cells")
            
            # Build empty cells table
            empty_cells = []
            for idx, row in st.session_state.current_df.iterrows():
                for col in st.session_state.current_df.columns:
                    if pd.isnull(row[col]) or row[col] == '':
                        empty_cells.append({
                            'Sr No': row['Sr No'] if 'Sr No' in row else idx + 1,
                            'Column': col,
                            'Current Value': row[col] if not pd.isnull(row[col]) else '',
                            'New Value': ''
                        })
            
            if empty_cells:
                st.write("**Fill in the empty cells below. After filling, preview and apply changes to the main table.**")
                
                # Store empty cells in session state if not already stored
                if 'empty_cells_df' not in st.session_state:
                    st.session_state.empty_cells_df = pd.DataFrame(empty_cells)
                
                # Display empty cells table for editing
                filled_cells_df = st.data_editor(
                    st.session_state.empty_cells_df, 
                    use_container_width=True, 
                    num_rows="dynamic", 
                    key=f"edit_empty_cells_{st.session_state.widget_key}",
                    column_config={
                        "Sr No": st.column_config.NumberColumn("Sr No", disabled=True),
                        "Column": st.column_config.TextColumn("Column", disabled=True),
                        "Current Value": st.column_config.TextColumn("Current Value", disabled=True),
                        "New Value": st.column_config.TextColumn("New Value", help="Enter the new value here")
                    }
                )
                
                # Update session state with edited data
                if not filled_cells_df.equals(st.session_state.empty_cells_df):
                    st.session_state.empty_cells_df = filled_cells_df.copy()
                
                # Preview changes
                if st.button("👁️ Preview Changes", key=f"preview_changes_{st.session_state.widget_key}"):
                    st.session_state.show_preview = True
                    st.rerun()
                
                # Show preview if requested
                if st.session_state.get('show_preview', False):
                    st.subheader("📋 Preview of Changes")
                    
                    # Create preview table
                    preview_data = []
                    for _, row in st.session_state.empty_cells_df.iterrows():
                        if row['New Value'].strip():  # Only show rows with new values
                            preview_data.append({
                                'Sr No': row['Sr No'],
                                'Column': row['Column'],
                                'Old Value': row['Current Value'],
                                'New Value': row['New Value']
                            })
                    
                    if preview_data:
                        preview_df = pd.DataFrame(preview_data)
                        st.dataframe(preview_df, use_container_width=True)
                        
                        # Apply changes button
                        col1, col2, col3 = st.columns([1, 1, 1])
                        with col1:
                            if st.button("✅ Apply Changes", key=f"apply_changes_{st.session_state.widget_key}"):
                                # Apply changes to main table
                                for _, row in st.session_state.empty_cells_df.iterrows():
                                    if row['New Value'].strip():
                                        sr_no = row['Sr No']
                                        col = row['Column']
                                        val = row['New Value'].strip()
                                        # Find the row in main df with this Sr No
                                        mask = (st.session_state.current_df['Sr No'] == str(sr_no)) | (st.session_state.current_df['Sr No'] == int(sr_no))
                                        st.session_state.current_df.loc[mask, col] = val
                                
                                # Clear preview and empty cells
                                st.session_state.show_preview = False
                                if 'empty_cells_df' in st.session_state:
                                    del st.session_state.empty_cells_df
                                st.session_state.widget_key += 1
                                st.success("✅ Changes applied successfully!")
                                st.rerun()
                        
                        with col2:
                            if st.button("❌ Cancel", key=f"cancel_changes_{st.session_state.widget_key}"):
                                st.session_state.show_preview = False
                                st.rerun()
                    else:
                        st.info("No changes to preview. Please fill in some values first.")
            else:
                st.success("🎉 No empty cells found! All data is complete.")
        else:
            st.success("🎉 All cells are filled! No empty data found.")
        
        # Show the regular editing interface
        process_and_display(st.session_state.current_df)

    st.markdown("---")
    st.info("Created by a Gemini-powered AI assistant.")

if __name__ == "__main__":
    main() 

import re
import pandas as pd
from docx import Document
from io import BytesIO
import PyPDF2
import pdfplumber


def clean_text(text):
    """Removes extra whitespace and newlines from a string."""
    return ' '.join(text.strip().split())

def _preprocess_mcq_text(text):
    import re
    # Insert newline before question numbers (e.g., 34. or 35))
    text = re.sub(r'(\s|^)(\d{1,3}[\.|\)])\s', r'\1\n\2 ', text)
    # Insert newline before option numbers (e.g., 1), 2), 3), 4), up to 10)
    text = re.sub(r'(\s|^)(\(?\s*[1-9][0-9]?\s*\)?[\.|\)])\s', r'\1\n\2 ', text)
    return text

def _parse_questions_from_text(full_text):
    """
    Robustly parses MCQ data from a block of text. Handles flexible formats and skips images/figures.
    Args:
        full_text (str): The string containing all questions.
    Returns:
        pd.DataFrame: A DataFrame with the extracted questions.
    """
    import re
    questions_data = []
    # Preprocess: insert line breaks before question and option numbers
    full_text = _preprocess_mcq_text(full_text)
    # Regex for question start: e.g., 1. or 1)
    q_start_pat = re.compile(r'(?m)^(\d{1,3})[\.|\)]\s')
    # Regex for options: e.g., 1) ... 2) ... (across lines)
    multiline_opt_pat = re.compile(r'\(?(\d{1,2})\)?\s+([\s\S]*?)(?=\s*\(?\d{1,2}\)|$)')
    # Regex for solution: e.g., Sol. Answer (2) - more flexible
    sol_pat = re.compile(r'(?:sol|solution|ans)\.?:?\s*answer\s*\(?\s*([1-4])\s*\)?', re.IGNORECASE)
    # Find all question starts
    matches = list(q_start_pat.finditer(full_text))
    for idx, match in enumerate(matches):
        start = match.start()
        end = matches[idx+1].start() if idx+1 < len(matches) else len(full_text)
        block = full_text[start:end].strip()
        lines = [l for l in block.split('\n') if l.strip()]
        if not lines:
            continue
        # First line: question number and text
        q_start = re.match(r'^(\d{1,3})[\.|\)]\s*(.*)', lines[0])
        if not q_start:
            continue
        sr_no = q_start.group(1)
        q_text_lines = [q_start.group(2)]
        i = 1
        # Accumulate question text until first option
        while i < len(lines) and not re.search(r'\(?\d{1,2}\)?', lines[i]):
            if re.search(r'(figure|diagram|image|img|table)', lines[i], re.IGNORECASE):
                i += 1
                continue
            q_text_lines.append(lines[i].strip())
            i += 1
        q_text = ' '.join(q_text_lines)
        # Concatenate all remaining lines for robust option extraction
        options_str = ' '.join(lines[i:])
        # Remove solution lines from options string to avoid contamination
        options_str = re.sub(r'(?:sol|solution|ans)\.?:?\s*answer\s*\(?\s*[1-4]\s*\)?.*?(?=\s*\(?\d{1,2}\)|$)', '', options_str, flags=re.IGNORECASE)
        options = {}
        for opt_num, opt_val in multiline_opt_pat.findall(options_str):
            options[opt_num] = opt_val.strip().replace('\n', ' ')
        # Only keep first 4 options
        option_texts = [options.get(str(n), '') for n in range(1, 5)]
        # Look for solution in the entire block (not just remaining lines)
        solution_text = ''
        sol_match = sol_pat.search(block)
        if sol_match:
            sol_num = sol_match.group(1)
            solution_text = options.get(sol_num, '')
        # Build row
        row = {
            'Sr No': sr_no,
            'Question Text': q_text.strip(),
            'Option 1 Text': option_texts[0],
            'Option 2 Text': option_texts[1],
            'Option 3 Text': option_texts[2],
            'Option 4 Text': option_texts[3],
            'Solution Text': solution_text
        }
        questions_data.append(row)
    columns = ['Sr No', 'Question Text', 'Option 1 Text', 'Option 2 Text', 'Option 3 Text', 'Option 4 Text', 'Solution Text']
    return pd.DataFrame(questions_data, columns=columns)

def extract_questions_from_docx(file_path):
    """
    Extracts multiple-choice questions from a .docx file.

    Args:
        file_path (str or file-like object): The path or file object for the .docx file.

    Returns:
        pd.DataFrame: A DataFrame with the extracted questions.
    """
    try:
        doc = Document(file_path)
        content = [p.text for p in doc.paragraphs if p.text.strip()]
        full_text = "\n".join(content)
        return _parse_questions_from_text(full_text)
    except Exception as e:
        print(f"Error reading the DOCX file: {e}")
        return pd.DataFrame()

def extract_questions_from_text(text_content):
    """
    Extracts multiple-choice questions from a raw text string.

    Args:
        text_content (str): The raw string containing MCQs.

    Returns:
        pd.DataFrame: A DataFrame with the extracted questions.
    """
    if not text_content or not text_content.strip():
        return pd.DataFrame()
    return _parse_questions_from_text(text_content)

def extract_questions_from_pdf(pdf_file, page_range=None):
    """
    Extracts multiple-choice questions from a PDF file using pdfplumber.
    Args:
        pdf_file: A file-like object for the PDF.
        page_range: Optional list of 0-based page indices to extract from.
    Returns:
        pd.DataFrame: A DataFrame with the extracted questions.
    """
    try:
        with pdfplumber.open(pdf_file) as pdf:
            if page_range is not None:
                pages = [pdf.pages[i] for i in page_range if 0 <= i < len(pdf.pages)]
            else:
                pages = pdf.pages
            text_lines = []
            for page in pages:
                page_text = page.extract_text()
                if page_text:
                    # Split into lines, skip empty or whitespace-only lines
                    lines = [line for line in page_text.split('\n') if line.strip()]
                    text_lines.extend(lines)
            text = '\n'.join(text_lines)
        return extract_questions_from_text(text)
    except Exception as e:
        print(f"Error reading the PDF file: {e}")
        return pd.DataFrame()

def extract_questions_from_docx_paragraphs(docx_file, start_par, end_par):
    """
    Extracts MCQs from a DOCX file, only from paragraphs in the given range (1-based, inclusive).
    Args:
        docx_file: file-like object or path
        start_par: int, starting paragraph number (1-based)
        end_par: int, ending paragraph number (1-based, inclusive)
    Returns:
        pd.DataFrame
    """
    try:
        doc = Document(docx_file)
        content = [p.text for p in doc.paragraphs if p.text.strip()]
        # Paragraphs are 1-based for user, so adjust indices
        selected = content[start_par-1:end_par]
        full_text = "\n".join(selected)
        return extract_questions_from_text(full_text)
    except Exception as e:
        print(f"Error reading the DOCX file: {e}")
        return pd.DataFrame()

def to_excel_bytes(df):
    """
    Converts a DataFrame to an in-memory Excel file (bytes).

    Args:
        df (pd.DataFrame): The DataFrame to convert.

    Returns:
        bytes: The Excel file as bytes.
    """
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Questions')
    return output.getvalue()


def save_to_excel(df, output_filename):
    """
    Saves the extracted question data to an Excel file.

    Args:
        df (pd.DataFrame): The DataFrame containing question data.
        output_filename (str): The name of the output Excel file.
    """
    if df.empty:
        print("No data to save.")
        return

    try:
        df.to_excel(output_filename, index=False)
        print(f"\n✅ File '{output_filename}' has been created successfully.")
    except Exception as e:
        print(f"Error saving to Excel file: {e}")

def main():
    """Main function to run the extraction process."""
    docx_file = 'sample_questions.docx'
    output_excel_file = 'Questions_Extracted.xlsx'
    
    # This main function will now use the text extraction for demonstration
    sample_text_content = """
    1. What is the capital of France?
    (1) Berlin (2) Madrid (3) Paris (4) Rome
    Sol. Answer (3)

    2. Which planet is known as the Red Planet?
    This is a common question.
    (1) Earth (2) Mars (3) Jupiter (4) Venus
    Solution: Answer (2)
    """
    
    questions_df = extract_questions_from_text(sample_text_content)
    
    if not questions_df.empty:
        save_to_excel(questions_df, output_excel_file)
    else:
        print("Could not extract any questions from the text.")

if __name__ == '__main__':
    main() 
from docx import Document
from glob import glob
import os
import win32com.client
from win32com.client import constants
import pandas as pd
import re
from pdf2docx import Converter

main_dir = r"C:\PATH\TO\YOUR\FOLDER"  # Change this to your folder path
print("Main directory being used:", main_dir)

docx_dir = os.path.join(main_dir, 'docxs')
os.makedirs(docx_dir, exist_ok=True)

cleaned_dir = os.path.join(main_dir, 'cleaned docxs')
os.makedirs(cleaned_dir, exist_ok=True)
print("Clean directory being used:", cleaned_dir)


def convert_pdf_to_docx(pdf_path, docx_path):
    cv = Converter(pdf_path)
    cv.convert(docx_path, start=0, end=None)
    cv.close()

def save_as_docx(word, path):
    try:
        doc = word.Documents.Open(path)
        doc.Activate()
        new_file_abs = os.path.splitext(os.path.abspath(path))[0] + ".docx"
        word.ActiveDocument.SaveAs(
            new_file_abs, FileFormat=constants.wdFormatXMLDocument
        )
        doc.Close(False)
    except Exception as e:
        print(f"Error converting {path}: {e}")


doc_paths = glob(os.path.join(main_dir, '*.doc'))

word = win32com.client.gencache.EnsureDispatch('Word.Application')
word.Visible = False
for doc_path in doc_paths:
    save_as_docx(word, doc_path)
    try:
        os.remove(doc_path)
    except Exception as e:
        print(f"Error deleting DOC file {doc_path}: {e}")

word.Quit()

pdf_paths = glob(os.path.join(main_dir, '*.pdf'))
for pdf_path in pdf_paths:
    docx_path = os.path.splitext(pdf_path)[0] + '.docx'
    convert_pdf_to_docx(pdf_path, docx_path)
    try:
        os.remove(pdf_path)
    except Exception as e:
        print(f"Error deleting PDF file {pdf_path}: {e}")

word = win32com.client.Dispatch("Word.Application")
def rtf_to_docx(rtf_path, docx_path):
    word = win32com.client.gencache.EnsureDispatch("Word.Application")
    word.Visible = False
    doc = word.Documents.Open(rtf_path)
    doc.SaveAs(docx_path, FileFormat=16)
    doc.Close()
    word.Quit()


rtf_paths = glob(os.path.join(main_dir, '*.rtf'))
for rtf_path in rtf_paths:
    docx_path = os.path.splitext(rtf_path)[0] + '.docx'
    rtf_to_docx(rtf_path, docx_path)
    try:
        os.remove(rtf_path)
    except Exception as e:
        print(f"Error deleting RTF file {rtf_path}: {e}")



def iter_cells(table):
    for r, row in enumerate(table.rows):
        for c, cell in enumerate(row.cells):
            # Skip merged cells (horizontal or vertical)
            if (r > 0 and c < len(table.rows[r - 1].cells) and cell._tc is table.rows[r - 1].cells[c]._tc) \
                or (c > 0 and cell._tc is row.cells[c - 1]._tc):
                continue
            yield cell

def extract_text_from_docx(src_path, dst_path):
    doc = Document(src_path)
    text_only_doc = Document()
    for para in doc.paragraphs:
        if para.text.strip():
            text_only_doc.add_paragraph(para.text)
    for table in doc.tables:
        for cell in iter_cells(table):
            for paragraph in cell.paragraphs:
                if paragraph.text.strip():
                    text_only_doc.add_paragraph(paragraph.text)
    text_only_doc.save(dst_path)


for filename in os.listdir(main_dir):
     if filename.lower().endswith('.docx'):
         src_path = os.path.join(main_dir, filename)
         dst_path = os.path.join(docx_dir, filename)
         extract_text_from_docx(src_path, dst_path)


def get_paragraphs_docx(filepath):
	doc = Document(filepath)
	return [p.text for p in doc.paragraphs if p.text.strip()]


# Create a DataFrame with paragraphs arranged as requested
data = []
for filename in os.listdir(docx_dir):
    if filename.lower().endswith('.docx'):
        filepath = os.path.join(docx_dir, filename)
        paragraphs = get_paragraphs_docx(filepath)
        idx = next((i for i, p in enumerate(paragraphs)
                    if p.strip().startswith(('На серии', '1. На серии', 'Интерпретация', 'Состояние', 'При спиральной компьютерной томографии', 'Описание исследования', 'На  серии', 'Из анамнеза'))), None) # sometimes you need to manually add or remove triggers here
        if idx is not None:
            main_para = paragraphs[idx]
            after = paragraphs[idx+1:]
            before = paragraphs[:idx]
            row = [main_para] + after + before
        else:
            row = paragraphs
        data.append([filename] + row)

# Find max number of columns
max_cols = max(len(row) for row in data)
columns = ['file'] + [f'paragraph_{i}' for i in range(1, max_cols)]
df = pd.DataFrame(data, columns=columns)

df.to_csv(os.path.join(main_dir, 'all_paragraphs.csv'), index=False, encoding='utf-8-sig') 

def is_deletable(cell):
    if not isinstance(cell, str):
        return False
    cell = cell.strip()
    # Date patterns
    date_pattern = r'^[«"“]?\s*(\d{1,2})?[»"”]?\s*[а-яА-Я]+\s*\d{4}\s*г(?:\.|ода)?'
    date_pattern_simple = r'^[«»"“”]*\s*\d{4}\s*г(?:\.|ода)?'
    date_pattern_month_only = r'^[«"“]?\d{1,2}[»"”]?\s+[а-яА-Я]+\s*\d{4}\s*г(?:\.|ода)?'
    date_pattern_day_word_dot = r'^[«"“]?\d{1,2}[»"”]?\s+[а-яА-Я]+[»"”]?\s*.'
    date_pattern_day_word_year = r'^[«"“]?\d{1,2}[»"”]?\s+[а-яА-Я]+[»"”]?\s*\d{4}\s*(года|г\.|\.)?'
    date_pattern_day_word_year_quotes = r'^\s*[«"“]?\s*\d{1,2}\s*[»"”]?\s+[а-яА-Я]+\s+\d{4}\s*(года|г\.|\.)?'
    if (re.match(date_pattern, cell) or
        re.match(date_pattern_simple, cell) or
        re.match(date_pattern_month_only, cell) or
        re.match(date_pattern_day_word_dot, cell) or
        re.match(date_pattern_day_word_year, cell) or
        re.match(date_pattern_day_word_year_quotes, cell)):
        return True
    # Clinic names
    clinic_keywords = [
        'ВОЕННО-МЕДИЦИНСКАЯ АКАДЕМИЯ', 'САНКТ-ПЕТЕРБУРГСКОЕ', 'БЮДЖЕТНОЕ УЧРЕЖДЕНИЕ ЗДРАВООХРАНЕНИЯ', 'ГОРОДСКОЙ КОНСУЛЬТАТИВНО-ДИАГНОСТИЧЕСКИЙ ЦЕНТР', 'ОТДЕЛ ЛУЧЕВОЙ ДИАГНОСТИКИ', 'ОТДЕЛЕНИЕ ЛУЧЕВОЙ ДИАГНОСТИКИ', 'КАФЕДРА РЕНТГЕНОЛОГИИ И РАДИОЛОГИИ'
    ]
    if any(cell.startswith(k) or k in cell for k in clinic_keywords):
        return True
    # Signature or doctor
    if ('Подпись врача' in cell or '_______' in cell or 'Врач' in cell):
        return True
    # Starts with 'Рекомендовано:'
    if cell.startswith('Рекомендован') or cell.startswith('РЕКОМЕНДОВАН') or cell.startswith('Рекомендован:') or cell.startswith('Фамилия') or cell.startswith('Пациент:'):
        return True
    return False

def trim_row(row):
    for i, cell in enumerate(row):
        if is_deletable(cell):
            return row[:i]
    return row

trimmed_data = []
for row in data:
    trimmed_row = [row[0]] + trim_row(row[1:])
    trimmed_data.append(trimmed_row)

max_cols_trimmed = max(len(row) for row in trimmed_data)
columns_trimmed = ['file'] + [f'paragraph_{i}' for i in range(1, max_cols_trimmed)]
df_trimmed = pd.DataFrame(trimmed_data, columns=columns_trimmed)
df_trimmed.to_csv(os.path.join(main_dir, 'all_paragraphs_trimmed.csv'), index=False, encoding='utf-8-sig')
print(f'Trimmed DataFrame saved to {os.path.join(main_dir, "all_paragraphs_trimmed.csv")}')


for row in trimmed_data:
    filename = row[0]
    paragraphs = row[1:]
    # Remove date substrings and clean paragraphs
    date_pattern = re.compile(r'[«"“]?\s*(\d{1,2}\s*)?[»"”]?\s*[а-яА-Я]+\s+\d{4}\s*года')
    year_pattern = re.compile(r'\b\d{4}\s*г\.?\b')
    filtered_paragraphs = []
    for p in paragraphs:
        # Remove date
        p = date_pattern.sub('', p)
        p = year_pattern.sub('', p)
        # Remove unwanted words
        p = p.replace('Протокол обследования:', '').replace('Протокол обследования', '').replace('Протокол  исследования:', '').replace('Протокол  исследования', '')
        # Remove spaces/tabs
        p = p.strip()
        # Remove leading =, -, or combinations
        p = re.sub(r'^[=\-]+', '', p)
        # Remove paragraph if it only contains symbols
        if not re.search(r'[а-яА-Яa-zA-Z]', p):
            continue
        filtered_paragraphs.append(p)
    text = '\n'.join(filtered_paragraphs)
    # Remove .docx extension for txt file
    base_filename = os.path.splitext(filename)[0] + '.txt'
    out_path = os.path.join(cleaned_dir, base_filename)
    with open(out_path, 'w', encoding='utf-8') as f:
        f.write(text)




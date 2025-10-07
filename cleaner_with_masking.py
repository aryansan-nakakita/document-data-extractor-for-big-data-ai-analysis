import os
import glob
import re
import spacy
import cv2
import pytesseract
import fitz  # PyMuPDF
from docx import Document
import json
import numpy as np
import pandas as pd
from PIL import Image
import unicodedata
import traceback
import win32com.client # <-- NEW: For modern COM automation of Microsoft Word

# --- 1. CONFIGURATION ---
pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe' # Windows example
INPUT_FOLDER = r"C:\document extractor 50 files"
OUTPUT_FOLDER = r"C:\document extractor cleaned 50 files"

# --- 2. LOAD MODELS ---
try:
    nlp_en = spacy.load("en_core_web_sm")
    nlp_ja = spacy.load("ja_core_news_sm")
except OSError:
    print("Spacy models not found. Please run:")
    print("python -m spacy download en_core_web_sm")
    print("python -m spacy download ja_core_news_sm")
    exit()

# --- 3. INTELLIGENT PII & TEXT CLEANING LOGIC (Your Logic, Unchanged) ---

phone_pattern_intl = re.compile(r'(\+?\d{1,3}[-.\s]?)?\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}')
phone_pattern_jp = re.compile(r'0\d{1,4}[-(]?\d{1,4}[-)]?\d{4}')
email_pattern = re.compile(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b')

def preprocess_structured_data(text):
    if not isinstance(text, str): return text
    rules = [
        (r'(?i)^\s*MESSRS\s*[:：]\s*.+', 'MESSRS : [REDACTED]'),
        (r'(?i)^\s*ATTN\.?\s*[:：]\s*.+', 'ATTN : [REDACTED]'),
        (r'(?i)^\s*REFER\.?\s*[:：]\s*.+', 'REFER : [REDACTED]'),
    ]
    for pattern, replacement in rules:
        text = re.sub(pattern, replacement, text, flags=re.MULTILINE)
    return text

def is_pii(text):
    if not isinstance(text, str) or not text or text.isspace():
        return False
    if phone_pattern_intl.fullmatch(text) or phone_pattern_jp.fullmatch(text) or email_pattern.fullmatch(text):
        return True
    return False

def clean_text(text):
    if not isinstance(text, str):
        return ""
    text = preprocess_structured_data(text)
    words = re.findall(r'\S+', text)
    cleaned_words = ['[REDACTED]' if is_pii(word) else word for word in words]
    return ' '.join(cleaned_words)

# --- NEW: LANGUAGE DETECTION FUNCTION ---
def detect_language(text):
    if not isinstance(text, str) or not text.strip():
        return "unknown"
    japanese_char_count = 0
    for char in text:
        try:
            if 'Hiragana' in unicodedata.name(char) or \
               'Katakana' in unicodedata.name(char) or \
               'CJK UNIFIED IDEOGRAPH' in unicodedata.name(char):
                japanese_char_count += 1
        except ValueError:
            continue
    if (japanese_char_count / len(text)) > 0.3:
        return "ja"
    else:
        return "en"

# --- 4. NEW, ROBUST OCR & PROCESSING FUNCTIONS (WITH MODERN .doc SUPPORT) ---

def preprocess_for_ocr(image):
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    thresh = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 11, 2)
    return thresh

def detect_orientation(image):
    try:
        osd = pytesseract.image_to_osd(image, config='--psm 0 -c min_characters_to_try=5')
        angle = int(re.search(r'Orientation in degrees:\s+(\d+)', osd).group(1))
        print(f"  -> DEBUG: Detected orientation: {angle} degrees.")
        return angle
    except Exception as e:
        print(f"  -> WARNING: Could not detect orientation. Error: {e}. Assuming 0 degrees.")
        return 0

def process_scanned_pdf(pdf_path):
    print(f"Processing scanned PDF: {os.path.basename(pdf_path)}...")
    doc = fitz.open(pdf_path)
    structured_data = {"source_file": os.path.basename(pdf_path), "elements": []}
    for page_num in range(len(doc)):
        page = doc.load_page(page_num)
        pix = page.get_pixmap(dpi=300)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        img_cv = cv2.cvtColor(np.array(img), cv2.COLOR_RGB2BGR)
        processed_img = preprocess_for_ocr(img_cv)
        angle_to_rotate = detect_orientation(processed_img)
        if angle_to_rotate != 0:
            (h, w) = processed_img.shape[:2]
            center = (w // 2, h // 2)
            M = cv2.getRotationMatrix2D(center, angle_to_rotate, 1.0)
            corrected_img = cv2.warpAffine(processed_img, M, (w, h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_REPLICATE, borderValue=(255,255,255))
        else:
            corrected_img = processed_img
        debug_filename = f"debug_corrected_{os.path.basename(pdf_path)}_page_{page_num + 1}.png"
        debug_img_path = os.path.join(OUTPUT_FOLDER, debug_filename)
        cv2.imwrite(debug_img_path, corrected_img)
        print(f"  -> DEBUG: Saved orientation-corrected image to '{debug_filename}'.")
        custom_config = r'--oem 3 --psm 4 -l eng+jpn'
        ocr_text = pytesseract.image_to_string(corrected_img, config=custom_config)
        if page_num == 0:
            print(f"  -> DEBUG: Raw OCR output for page 1:\n---\n{ocr_text}\n---")
        if ocr_text.strip():
            detected_lang = detect_language(ocr_text)
            structured_data["elements"].append({
                "type": "paragraph", 
                "text": clean_text(ocr_text),
                "page": page_num + 1,
                "language": detected_lang
            })
        else:
            print(f"  -> WARNING: OCR produced no text for page {page_num + 1}.")
    return structured_data

def process_docx(doc_path):
    """Processes a .docx file with intelligent language detection."""
    print(f"Processing DOCX: {os.path.basename(doc_path)}...")
    doc = Document(doc_path)
    structured_data = {"source_file": os.path.basename(doc_path), "elements": []}
    for para in doc.paragraphs:
        if para.text.strip():
            detected_lang = detect_language(para.text)
            cleaned_para_text = clean_text(para.text)
            element = {"type": "paragraph", "text": cleaned_para_text, "language": detected_lang}
            if "Heading" in para.style.name:
                element["type"] = "heading"
                element["level"] = para.style.name.split()[-1] if para.style.name.split()[-1].isdigit() else 1
            structured_data["elements"].append(element)
    for table in doc.tables:
        table_data = {"type": "table", "headers": [], "rows": []}
        for i, row in enumerate(table.rows):
            cleaned_row = [clean_text(cell.text) for cell in row.cells]
            if i == 0:
                table_data["headers"] = cleaned_row
            else:
                table_data["rows"] = cleaned_row
        structured_data["elements"].append(table_data)
    return structured_data

# --- NEW: Function to process old .doc files using COM automation ---
def process_doc(doc_path):
    """Processes a .doc file by automating Microsoft Word."""
    print(f"Processing DOC: {os.path.basename(doc_path)}...")
    word = None
    try:
        # Create a Word application instance
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False # Run Word in the background

        # Open the document
        doc = word.Documents.Open(os.path.abspath(doc_path))
        
        # Extract all text from the document
        full_text = doc.Content.Text
        
        # Close the document without saving changes
        doc.Close(False)
        
        if full_text and full_text.strip():
            detected_lang = detect_language(full_text)
            cleaned_text = clean_text(full_text)
            
            structured_data = {
                "source_file": os.path.basename(doc_path), 
                "elements": [{
                    "type": "paragraph", 
                    "text": cleaned_text,
                    "language": detected_lang
                }]
            }
            return structured_data
        else:
            print("  -> WARNING: No text found in this .doc file.")
            return None

    except Exception as e:
        print(f"  -> ERROR: Could not process .doc file with Word. Error: {e}")
        print("  -> Please ensure Microsoft Word is installed on this computer.")
        return None
    finally:
        # IMPORTANT: Always quit the Word application to free up memory
        if word:
            word.Quit()

def process_text_based_pdf(pdf_path):
    """Processes a text-based PDF with intelligent language detection."""
    print(f"Processing text-based PDF: {os.path.basename(pdf_path)}...")
    doc = fitz.open(pdf_path)
    structured_data = {"source_file": os.path.basename(pdf_path), "elements": []}
    for page_num in range(len(doc)):
        page = doc.load_page(page_num)
        blocks = page.get_text("dict")["blocks"]
        for b in blocks:
            if 'lines' in b:
                para_text = ""
                for line in b['lines']:
                    for span in line['spans']:
                        para_text += span['text']
                if para_text.strip():
                    detected_lang = detect_language(para_text)
                    cleaned_para_text = clean_text(para_text)
                    is_heading = False
                    font_sizes = [span['size'] for line in b['lines'] for span in line['spans']]
                    if font_sizes:
                        avg_font_size = np.mean(font_sizes)
                        if any(size > avg_font_size * 1.2 for size in font_sizes):
                            is_heading = True
                    element_type = "heading" if is_heading else "paragraph"
                    structured_data["elements"].append({
                        "type": element_type, 
                        "text": cleaned_para_text,
                        "page": page_num + 1,
                        "language": detected_lang
                    })
        tables = page.find_tables()
        for table in tables:
            table_data = {"type": "table", "headers": [], "rows": [], "page": page_num + 1}
            try:
                df = table.to_pandas()
                table_data["headers"] = [clean_text(h) for h in df.columns.tolist()]
                table_data["rows"] = df.map(clean_text).values.tolist()
                structured_data["elements"].append(table_data)
            except Exception as e:
                print(f"    -> Could not parse table on page {page_num + 1}: {e}")
    return structured_data

# --- 5. MAIN EXECUTION (UPDATED FOR .doc FILES) ---
if __name__ == "__main__":
    if not os.path.exists(OUTPUT_FOLDER):
        os.makedirs(OUTPUT_FOLDER)
        print(f"Created output directory: {OUTPUT_FOLDER}")

    file_paths_pdf = glob.glob(os.path.join(INPUT_FOLDER, '*.pdf'))
    file_paths_docx = glob.glob(os.path.join(INPUT_FOLDER, '*.docx'))
    file_paths_doc = glob.glob(os.path.join(INPUT_FOLDER, '*.doc'))
    file_paths = file_paths_pdf + file_paths_docx + file_paths_doc

    print(f"\n--- FILE SCAN RESULTS ---")
    print(f"Found {len(file_paths_pdf)} PDF files.")
    print(f"Found {len(file_paths_docx)} DOCX files.")
    print(f"Found {len(file_paths_doc)} DOC files.")
    print(f"Total files to process: {len(file_paths)}")
    if len(file_paths) > 0:
        print("Files found:")
        for path in file_paths:
            print(f"  - {os.path.basename(path)}")
    print("-------------------------\n")

    if not file_paths:
        print(f"No PDF, DOCX, or DOC files found in '{INPUT_FOLDER}'. Please check the path and file extensions.")
    else:
        print(f"Starting processing for {len(file_paths)} files...")
        for i, file_path in enumerate(file_paths):
            base_name = os.path.splitext(os.path.basename(file_path))[0]
            print(f"\n[{i+1}/{len(file_paths)}] Processing: {os.path.basename(file_path)}")
            structured_content = None
            try:
                if file_path.endswith('.docx'):
                    structured_content = process_docx(file_path)
                elif file_path.endswith('.doc'):
                    structured_content = process_doc(file_path)
                elif file_path.endswith('.pdf'):
                    doc = fitz.open(file_path)
                    full_text = "".join([page.get_text() for page in doc])
                    if len(full_text.strip()) < 50:
                        print("  -> Heuristic: Detected as scanned PDF.")
                        structured_content = process_scanned_pdf(file_path)
                    else:
                        print("  -> Heuristic: Detected as text-based PDF.")
                        structured_content = process_text_based_pdf(file_path)
                
                if structured_content and structured_content.get("elements"):
                    json_path = os.path.join(OUTPUT_FOLDER, f"{base_name}.json")
                    with open(json_path, 'w', encoding='utf-8') as f:
                        json.dump(structured_content, f, indent=4, ensure_ascii=False)
                    
                    txt_path = os.path.join(OUTPUT_FOLDER, f"{base_name}.txt")
                    with open(txt_path, 'w', encoding='utf-8') as f:
                        for el in structured_content["elements"]:
                            if el["type"] == "table":
                                f.write("--- TABLE ---\n")
                                f.write(" | ".join(el["headers"]) + "\n")
                                for row in el["rows"]:
                                    f.write(" | ".join(row) + "\n")
                                f.write("-------------\n\n")
                            else:
                                f.write(el["text"] + "\n\n")
                    
                    print(f"  -> SUCCESS: Saved cleaned files.")
                else:
                    print("  -> WARNING: No cleanable content found in this file.")
            
            except Exception as e:
                print(f"  -> !! FATAL ERROR processing this file !!")
                print(f"  -> Error Type: {type(e).__name__}")
                print(f"  -> Error Message: {e}")
                print("  -> Full Traceback:")
                traceback.print_exc()
                print("  -> Skipping this file and continuing to the next one.\n")
            
    print("\nProcessing complete.")
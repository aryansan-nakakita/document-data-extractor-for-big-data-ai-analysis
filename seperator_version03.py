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

# --- 3. INTELLIGENT PII & TEXT CLEANING LOGIC (MODIFIED AS REQUESTED) ---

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

# --- 4. NEW, ROBUST OCR & PROCESSING FUNCTIONS ---

def preprocess_for_ocr(image):
    """Applies advanced preprocessing to an image for better OCR accuracy."""
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    thresh = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 11, 2)
    # We are removing the deskewing here because we will handle rotation separately.
    return thresh

def detect_orientation(image):
    """
    Uses Tesseract's OSD to detect the orientation of the text in an image.
    Returns the angle to rotate the image to make it upright.
    """
    try:
        # Use Tesseract's OSD (Orientation and Script Detection) mode
        osd = pytesseract.image_to_osd(image, config='--psm 0 -c min_characters_to_try=5')
        # The output contains a line like "Orientation in degrees: 90"
        angle = int(re.search(r'Orientation in degrees:\s+(\d+)', osd).group(1))
        print(f"  -> DEBUG: Detected orientation: {angle} degrees.")
        return angle
    except Exception as e:
        print(f"  -> WARNING: Could not detect orientation. Error: {e}. Assuming 0 degrees.")
        return 0

def process_scanned_pdf(pdf_path):
    """Processes a scanned PDF with orientation detection and improved OCR."""
    print(f"Processing scanned PDF: {os.path.basename(pdf_path)}...")
    doc = fitz.open(pdf_path)
    structured_data = {"source_file": os.path.basename(pdf_path), "elements": []}
    
    for page_num in range(len(doc)):
        page = doc.load_page(page_num)
        pix = page.get_pixmap(dpi=300)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        img_cv = cv2.cvtColor(np.array(img), cv2.COLOR_RGB2BGR)
        
        # Apply basic preprocessing
        processed_img = preprocess_for_ocr(img_cv)

        # --- NEW: Detect and Correct Orientation ---
        angle_to_rotate = detect_orientation(processed_img)
        if angle_to_rotate != 0:
            # Rotate the image to be upright
            (h, w) = processed_img.shape[:2]
            center = (w // 2, h // 2)
            M = cv2.getRotationMatrix2D(center, angle_to_rotate, 1.0)
            corrected_img = cv2.warpAffine(processed_img, M, (w, h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_REPLICATE, borderValue=(255,255,255))
        else:
            corrected_img = processed_img

        # --- DEBUGGING STEP ---
        # Save the ORIENTATION-CORRECTED image to a file.
        debug_filename = f"debug_corrected_{os.path.basename(pdf_path)}_page_{page_num + 1}.png"
        debug_img_path = os.path.join(OUTPUT_FOLDER, debug_filename)
        cv2.imwrite(debug_img_path, corrected_img)
        print(f"  -> DEBUG: Saved orientation-corrected image to '{debug_filename}'.")

        # --- OCR STRATEGY ---
        # Use a stable PSM mode for the final OCR.
        custom_config = r'--oem 3 --psm 4 -l eng+jpn'
        
        ocr_text = pytesseract.image_to_string(corrected_img, config=custom_config)
        
        if page_num == 0:
            print(f"  -> DEBUG: Raw OCR output for page 1:\n---\n{ocr_text}\n---")
        
        if ocr_text.strip():
            structured_data["elements"].append({
                "type": "paragraph", 
                "text": clean_text(ocr_text),
                "page": page_num + 1
            })
        else:
            print(f"  -> WARNING: OCR produced no text for page {page_num + 1}.")
            
    return structured_data

# --- The other processing functions (process_docx, process_text_based_pdf) remain the same ---

def process_docx(doc_path):
    print(f"Processing DOCX: {os.path.basename(doc_path)}...")
    doc = Document(doc_path)
    structured_data = {"source_file": os.path.basename(doc_path), "elements": []}
    for para in doc.paragraphs:
        if para.text.strip():
            element = {"type": "paragraph", "text": clean_text(para.text)}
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
                table_data["rows"].append(cleaned_row)
        structured_data["elements"].append(table_data)
    return structured_data

def process_text_based_pdf(pdf_path):
    print(f"Processing text-based PDF: {os.path.basename(pdf_path)}...")
    doc = fitz.open(pdf_path)
    structured_data = {"source_file": os.path.basename(pdf_path), "elements": []}
    for page_num in range(len(doc)):
        page = doc.load_page(page_num)
        blocks = page.get_text("dict")["blocks"]
        font_sizes = []
        for b in blocks:
            if 'lines' in b:
                for line in b['lines']:
                    for span in line['spans']:
                        font_sizes.append(span['size'])
        if not font_sizes: continue
        avg_font_size = np.mean(font_sizes)
        for b in blocks:
            if 'lines' in b:
                para_text = ""
                is_heading = False
                for line in b['lines']:
                    for span in line['spans']:
                        if not is_heading and span['size'] > avg_font_size * 1.2:
                            is_heading = True
                        para_text += span['text']
                if para_text.strip():
                    element_type = "heading" if is_heading else "paragraph"
                    structured_data["elements"].append({
                        "type": element_type, 
                        "text": clean_text(para_text),
                        "page": page_num + 1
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

# --- 5. MAIN EXECUTION ---
if __name__ == "__main__":
    if not os.path.exists(OUTPUT_FOLDER):
        os.makedirs(OUTPUT_FOLDER)
        print(f"Created output directory: {OUTPUT_FOLDER}")

    file_paths = glob.glob(os.path.join(INPUT_FOLDER, '*.pdf')) + \
                 glob.glob(os.path.join(INPUT_FOLDER, '*.docx'))

    if not file_paths:
        print(f"No PDF or DOCX files found in {INPUT_FOLDER}.")
    else:
        print(f"Found {len(file_paths)} files to process.")
        for file_path in file_paths:
            base_name = os.path.splitext(os.path.basename(file_path))[0]
            structured_content = None
            try:
                if file_path.endswith('.docx'):
                    structured_content = process_docx(file_path)
                elif file_path.endswith('.pdf'):
                    doc = fitz.open(file_path)
                    full_text = "".join([page.get_text() for page in doc])
                    if len(full_text.strip()) < 50:
                        structured_content = process_scanned_pdf(file_path)
                    else:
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
                    
                    print(f"  -> Saved structured JSON and flattened TXT for {os.path.basename(file_path)}.")
                else:
                    print(f"  -> No cleanable content found in {os.path.basename(file_path)}.")
            except Exception as e:
                print(f"  -> ERROR processing {os.path.basename(file_path)}: {e}")
            
    print("\nProcessing complete.")
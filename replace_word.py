import re
import os
import io
import cv2
import shutil
import tempfile
import zipfile
import numpy as np
from datetime import datetime, timezone
from lxml import etree
from PIL import Image
import pytesseract
from zipfile import ZipFile, ZIP_DEFLATED
import pythoncom
import win32com.client
import olefile
from docx import Document
import time
import subprocess

# ------------------------
# Patterns & stopwords
# ------------------------
stopwords = {
    "CEO", "CTO", "CFO", "COO", "CIO",
    "PRESIDENT", "VP", "SVP", "EVP", "VIP", "EXEC", "DIRECTOR",
    "CHAIRMAN", "PARTNER", "FOUNDER", "OWNER", "LEAD", "CHAIR",
    "MANAGER", "SUPERVISOR", "ADMINISTRATOR", "COORDINATOR",
    "ENGINEER", "ENGINEERING", "DEVELOPER", "ARCHITECT",
    "TECHNOLOGY", "IT", "SOFTWARE", "HARDWARE", "OPERATIONS",
    "SALES", "MARKETING", "FINANCE", "HR", "LEGAL",
    "SUPPORT", "CUSTOMER", "RELATIONS", "ACCOUNTING",
    "MR", "MRS", "MS", "MISS", "DR", "PROF",
    "JR", "SR", "II", "III", "IV", "Board", "Construction", "Intake", "Lawyer", "2020.05.26", "Amazon", "CMO"
}

stopwords_pattern = re.compile(r"\b(?:{})\b".format("|".join(stopwords)), re.IGNORECASE)

# sherry_pattern = re.compile(r"(?i)(?<!\w)sherry(?=[\s\.,;:!?)]|\b)")
sherry_pattern = re.compile(
    # r"(?i)(?<![A-Za-z0-9])[^\w]*sherry[^\w]*(?![A-Za-z0-9])"
    r"(?i)(?<![A-Za-z0-9])sherry(?![A-Za-z0-9])[\s\.,;:!?]*"
)

date_pattern = re.compile(r"""
    (?:\d{4}[-/]\d{2}[-/]\d{2}) |
    (?:\d{2}[-/]\d{2}[-/]\d{4}) |
    (?:\d{8}) |
    (?:\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{4}\b) |
    (?:\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*,?\s+\d{4})
""", re.VERBOSE | re.IGNORECASE)

special_char_pattern = re.compile(r"[(),]")

# OCR blocked words (case-insensitive)
BLOCKED_WORDS = {"MARY", "ELIZABETH", "CAREER", "CEO", "RESUME", "Writer"}

# -----------------------------
# Define regex patterns
# -----------------------------
linkedin_pattern = re.compile(r"""
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    linkedin\.com/(?:in|pub|profile)/[A-Za-z0-9_.\-/%?=&#]+
""", re.IGNORECASE | re.VERBOSE)

social_pattern = re.compile(r"""
(
    @[\w.]{1,30}
  | (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?linkedin\.com/(?:in|pub|profile|company|school|groups)/[A-Za-z0-9_.\-/%?=&#]+
  | (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?facebook\.com/[A-Za-z0-9_.\-/?=&#]+
  | (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?(?:x\.com|twitter\.com)/[A-Za-z0-9_]+
  | (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?instagram\.com/[A-Za-z0-9_.\-/?=&#]+
  | (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?tiktok\.com/@[A-Za-z0-9_.\-]+
  | (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?youtube\.com/(?:c/|channel/|user/|@)?[A-Za-z0-9_\-]+
  | (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?reddit\.com/(?:u|user|r)/[A-Za-z0-9_\-]+
  | (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?pinterest\.com/[A-Za-z0-9_.\-/?=&#]+
  | (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?threads\.net/@[A-Za-z0-9_.\-]+
  | (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?mastodon\.social/@?[A-Za-z0-9_.\-]+
)
""", re.IGNORECASE | re.VERBOSE)

postal_pattern = re.compile(r"""
    \b\d{5}(?:-\d{4})?\b(?![-\d]) |
    \b[ABCEGHJ-NPRSTVXY]\d[ABCEGHJ-NPRSTV-Z][ -]?\d[ABCEGHJ-NPRSTV-Z]\d\b |
    \b[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}\b
""", re.VERBOSE | re.IGNORECASE)

phone_pattern = re.compile(r"""
(?<![/=])                 
(?:\+?\d{1,3}[\s.-]?)?    
(?:\(?\d{3}\)?[\s.-]?)    
\d{3}[\s.-]?\d{4}         
(?!\d)(?!/)               
""", re.VERBOSE)

email_pattern = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")

# Map patterns to replacement text
patterns = {
    email_pattern: "[REDACTED EMAIL]",
    linkedin_pattern: "[REDACTED LinkedIn]",
    social_pattern: "[REDACTED SOCIAL MEDIA]",
    postal_pattern: "[REDACTED ZIP CODE]",
    phone_pattern: "[REDACTED PHONE NUMBER]",
    re.compile(r"cindy", re.IGNORECASE): "[REDACTED ASSOCIATE]",
    re.compile(r"cynthia", re.IGNORECASE): "[REDACTED ASSOCIATE]",
    re.compile(r"mary elizabeth", re.IGNORECASE): "[REDACTED ASSOCIATE]",
    re.compile(r"mary bradford", re.IGNORECASE): "[REDACTED ASSOCIATE]",
    # re.compile(r".*", re.DOTALL): "",
    # re.compile(r"maryelizabethbradford.com", re.IGNORECASE): "[REMOVED Associate Email]",
    # re.compile(r"Maryelizabethbradford\.com", re.IGNORECASE): "[REMOVED]",
    re.compile(r"maryelizabethbradford\.com", re.IGNORECASE): "[REDACTED ASSOCIATE EMAIL]",
    re.compile(r"CEORESUMEWRITER\.com", re.IGNORECASE): "[REDACTED ASSOCIATE EMAIL]",
    # re.compile(r"(https?://)?(www\.)?Maryelizabethbradford\.com", re.IGNORECASE): "[REMOVED Associate Email]",
    # re.compile(r"\s*Maryelizabethbradford\.com\s*", re.IGNORECASE): "[REMOVED Associate Email]",
    # re.compile(r"sherry", re.IGNORECASE): "[REMOVED Associate]",
}

# Path to Tesseract executable
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# Namespaces
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/"
}

# ------------------------
# Helper Functions
# ------------------------

def get_docx_last_saved(file_path):
    try:
        if not zipfile.is_zipfile(file_path):
            return None
        doc = Document(file_path)
        modified = doc.core_properties.modified
        if modified:
            return modified.astimezone(timezone.utc)
    except Exception:
        return None
    return None

def get_doc_last_saved(file_path):
    try:
        if olefile.isOleFile(file_path):
            ole = olefile.OleFileIO(file_path)
            props = ole.get_metadata()
            if props.last_saved_time:
                return props.last_saved_time.astimezone(timezone.utc)
    except Exception:
        return None
    return None

def clean_name(text: str) -> str:
    # Example regex patterns (you should define these globally)
    date_pattern = re.compile(r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b")
    stopwords_pattern = re.compile(r"\b(resume|blueprint|final|draft)\b", re.IGNORECASE)
    special_char_pattern = re.compile(r"[(),]")

    # Remove dates
    text = date_pattern.sub("", text)
    
    # Split at first stopword
    parts = stopwords_pattern.split(text, maxsplit=1)
    text = parts[0] if parts else text
    
    # Remove special characters ((), ,)
    text = special_char_pattern.sub("", text)
    
    # Remove all numbers
    text = re.sub(r"\d+", "", text)
    
    # Strip extra spaces and dashes
    return text.strip(" -")

# def convert_doc_to_docx(input_path, output_path):
#     pythoncom.CoInitialize()
#     word = None
#     try:
#         word = win32com.client.DispatchEx("Word.Application")
#         word.Visible = False
#         word.DisplayAlerts = 0
#         doc = word.Documents.Open(input_path)
#         doc.SaveAs(output_path, FileFormat=16)  # FileFormat=16 → DOCX
#         doc.Close(False)
#         time.sleep(0.5)
#     except Exception as e:
#         print(f"❌ Error converting {input_path}: {e}")
#     finally:
#         if word:
#             try: 
#                 word.Quit()
#             except: 
#                 pass
#             del word
#         pythoncom.CoUninitialize()

# def convert_doc_to_docx(input_path, output_path):
#     try:
#         subprocess.run([
#             "soffice", "--headless", "--convert-to", "docx", "--outdir",
#             os.path.dirname(output_path), input_path
#         ], check=True)
#         print(f"✅ Converted using LibreOffice: {output_path}")
#     except Exception as e:
#         print(f"❌ LibreOffice conversion failed: {e}")

# def convert_doc_to_docx(input_path, output_path, output_file_name):
#     """
#     Converts a .doc file to .docx using LibreOffice.

#     Args:
#         input_path (str): Full path to the .doc file.
#         output_path (str): Full path where the .docx should be saved.
#     """
#     input_path = os.path.abspath(input_path)
#     output_dir = os.path.dirname(os.path.abspath(output_path))
#     os.makedirs(output_dir, exist_ok=True)

#     # Full path to LibreOffice executable
#     soffice_exe = r"C:\Program Files\LibreOffice\program\soffice.exe"

#     try:
#         subprocess.run([
#             soffice_exe,
#             "--headless",
#             "--convert-to", "docx",
#             "--outdir", output_dir,
#             input_path
#         ], check=True)
#     except subprocess.CalledProcessError as e:
#         #print(f"❌ LibreOffice conversion failed: {e}")
#         return None
#     except FileNotFoundError:
#         #print(f"❌ Cannot find LibreOffice executable at: {soffice_exe}")
#         return None

#     # Verify output
#     # output_file = os.path.join(output_dir, os.path.splitext(os.path.basename(input_path))[0] + ".docx")
#     output_file = os.path.join(output_dir, output_file_name)
#     if os.path.exists(output_file):
#         #print(f"✅ Converted: {output_file}")
#         return output_file
#     else:
#         #print(f"⚠ Conversion complete but output not found in {output_dir}")
#         return None

def convert_doc_to_docx(input_path, output_path, output_file_name):
    input_path = os.path.abspath(input_path)
    output_dir = os.path.dirname(os.path.abspath(output_path))
    os.makedirs(output_dir, exist_ok=True)

    soffice_exe = r"C:\Program Files\LibreOffice\program\soffice.exe"

    try:
        subprocess.run([
            soffice_exe,
            "--headless",
            "--convert-to", "docx",
            "--outdir", output_dir,
            input_path
        ], check=True)
    except subprocess.CalledProcessError:
        return None
    except FileNotFoundError:
        return None

    # LibreOffice will save with the same basename as input
    converted_file = os.path.join(
        output_dir,
        os.path.splitext(os.path.basename(input_path))[0] + ".docx"
    )

    final_output = os.path.join(output_dir, output_file_name)

    if os.path.exists(converted_file):
        # Rename/move to expected name
        if converted_file != final_output:
            os.replace(converted_file, final_output)
        return final_output
    else:
        return None


def get_unique_filename(base_path):
    """Ensure no overwrite when saving output files"""
    base, ext = os.path.splitext(base_path)
    counter = 1
    candidate = base_path
    while os.path.exists(candidate):
        candidate = f"{base}_({counter}){ext}"
        counter += 1
    return candidate

def replace_text_in_xml(xml_content, patterns):
    tree = etree.fromstring(xml_content)

    # WordprocessingML text
    for t in tree.findall(".//w:t", NS):
        if t.text:
            for pattern, replacement in patterns.items():
                if pattern.search(t.text):
                    #print(f"Replacing '{t.text}' with '{replacement}'")
                    t.text = pattern.sub(replacement, t.text)

    # DrawingML text (shapes, SmartArt, charts, etc.)
    for parent in tree.findall(".//a:p", {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}):
        text_elements = parent.findall(".//a:t", {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"})
        if not text_elements:
            continue

        # Combine all text
        combined_text = "".join([t.text or "" for t in text_elements])
        original_text = combined_text

        # Apply all patterns
        for pattern, replacement in patterns.items():
            if pattern.search(combined_text):
                combined_text = pattern.sub(replacement, combined_text)

        # If changed, redistribute
        if combined_text != original_text:
            #print(f"Replacing DrawingML combined '{original_text}' with '{combined_text}'")
            # Clear all but first
            text_elements[0].text = combined_text
            for t in text_elements[1:]:
                t.text = ""

    return etree.tostring(tree, encoding="utf-8", xml_declaration=True)

def strip_metadata(core_xml):
    """Remove metadata fields from core.xml"""
    tree = etree.fromstring(core_xml)

    # Elements to clear
    tags_to_clear = [
        "dc:creator", "cp:lastModifiedBy", "dc:title", "dc:subject",
        "dc:description", "cp:keywords", "cp:category", "cp:contentStatus",
        "dc:language", "cp:version"
    ]
    for tag in tags_to_clear:
        for elem in tree.findall(tag, NS):
            elem.text = ""

    # Dates → reset to 1900-01-01
    for tag in ["dcterms:created", "dcterms:modified", "cp:lastPrinted"]:
        for elem in tree.findall(tag, NS):
            elem.text = datetime(1900, 1, 1).isoformat()

    # Revision → reset to 1
    for elem in tree.findall("cp:revision", NS):
        elem.text = "1"

    return etree.tostring(tree, encoding="utf-8", xml_declaration=True)

def remove_headers_footers(document_xml):
    """Remove all header and footer references from document.xml"""
    tree = etree.fromstring(document_xml)
    # Remove header and footer references inside section properties
    for ref_tag in ["w:headerReference", "w:footerReference"]:
        for elem in tree.findall(f".//{ref_tag}", NS):
            parent = elem.getparent()
            parent.remove(elem)
    return etree.tostring(tree, encoding="utf-8", xml_declaration=True)

def remove_hyperlinks_from_rels(rels_xml, patterns):
    """Remove hyperlink relationships entirely if their Target matches regex patterns."""
    parser = etree.XMLParser(remove_blank_text=True)
    tree = etree.fromstring(rels_xml, parser)

    # Iterate over a copy of children (so we can safely remove)
    for rel in list(tree):
        target = rel.get("Target")
        if not target:
            continue

        for pattern, _ in patterns.items():
            if pattern.search(target):
                #print(f"Removing hyperlink relationship: {target}")
                tree.remove(rel)   # works now since rel is a direct child
                break

    return etree.tostring(tree, encoding="utf-8", xml_declaration=True)


def unwrap_hyperlinks_from_document(document_xml, patterns):
    """Unwrap w:hyperlink elements so text remains but link is gone if target matches patterns."""
    tree = etree.fromstring(document_xml)

    # Find all hyperlink elements
    for hyperlink in tree.findall(".//w:hyperlink", NS):
        # Just unwrap (keep children)
        parent = hyperlink.getparent()
        idx = parent.index(hyperlink)

        # Move all children (runs) up into parent
        for child in list(hyperlink):
            parent.insert(idx, child)
            idx += 1

        # Remove the hyperlink wrapper
        parent.remove(hyperlink)

    return etree.tostring(tree, encoding="utf-8", xml_declaration=True)

def clean_name(text: str) -> str:
    # Remove dates
    text = date_pattern.sub("", text)
    
    # Split at first stopword
    parts = stopwords_pattern.split(text, maxsplit=1)
    text = parts[0] if parts else text
    
    # Remove special characters ((), ,)
    text = special_char_pattern.sub("", text)
    
    # Remove all numbers
    text = re.sub(r"\d+", "", text)
    
    # Strip extra spaces and dashes
    return text.strip(" -")

def build_patterns(cleaned_folder_name, global_patterns):
        # --- build name-based patterns ---
        # folder_clean = clean_name(folder_name)
        name_parts = cleaned_folder_name.split()
        name_patterns = {}
        for part in name_parts:
            single = r"(?<!\w)" + re.escape(part) + r"(?!\w)"
            name_patterns[re.compile(single, re.IGNORECASE)] = "[REDACTED CLIENT NAME]"

        # merge global + name-specific patterns
        return {**global_patterns, **name_patterns}

def remove_drawings(xml_content, patterns):
    """Remove <w:drawing> and <w:pict> elements if their text matches any regex pattern."""
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    tree = etree.fromstring(xml_content)

    patterns_list = list(patterns.keys())

    # Find all <w:drawing> and <w:pict> elements
    for drawing in tree.xpath('//w:drawing | //w:pict', namespaces=ns):
        texts = drawing.xpath('.//w:t', namespaces=ns)
        # Check all patterns
        if any(t.text and any(p.search(t.text) for p in patterns_list) for t in texts):
            #print("Removing element with matching text:", [t.text for t in texts])
            parent = drawing.getparent()
            parent.remove(drawing)

    return etree.tostring(tree, encoding="utf-8", xml_declaration=True)

# -----------------------------
# Utility: detect .wdp images in DOCX
# -----------------------------
def has_wdp_images(docx_path):
    with ZipFile(docx_path, "r") as zip_ref:
        for name in zip_ref.namelist():
            if name.lower().endswith(".wdp"):
                #print(f"⚠️ Found WDP image: {name}")
                return True
    return False


# -----------------------------
# Remove ALL images
# -----------------------------
def remove_all_images(docx_path, output_path):
    doc = Document(docx_path)
    for shape in doc.inline_shapes:
        p = shape._inline.getparent()
        p.getparent().remove(p)
    doc.save(output_path)
    #print(f"✅ All images removed (WDP detected) → {output_path}")

# -----------------------------
# OCR-based image removal
# -----------------------------
def remove_flagged_images(docx_path, output_path, blocked_words):
    """Remove images from DOCX if OCR text matches blocked words."""
    tmp_dir = tempfile.mkdtemp()
    try:
        # Extract DOCX
        with ZipFile(docx_path, 'r') as zip_ref:
            zip_ref.extractall(tmp_dir)

        # Parse document.xml
        doc_xml_path = os.path.join(tmp_dir, "word/document.xml")
        tree = etree.parse(doc_xml_path)
        root = tree.getroot()

        # Map rId → <w:drawing>
        rid_to_element = {}
        for drawing in root.findall(".//w:drawing", namespaces=NS):
            blip = drawing.find(".//a:blip", namespaces=NS)
            if blip is not None:
                rId = blip.get(f"{{{NS['r']}}}embed")
                if rId:
                    rid_to_element[rId] = drawing

        # Parse relationships
        rels_path = os.path.join(tmp_dir, "word/_rels/document.xml.rels")
        rels_tree = etree.parse(rels_path)
        rels_root = rels_tree.getroot()

        to_remove_rId = []
        to_remove_files = []

        for rel in rels_root.findall("Relationship", namespaces={"": "http://schemas.openxmlformats.org/package/2006/relationships"}):
            rId = rel.get("Id")
            target = rel.get("Target")
            if "media/" in target:
                img_path = os.path.join(tmp_dir, "word", target.replace("/", os.sep))
                if os.path.exists(img_path):
                    pil_img = Image.open(img_path)
                    cv_img = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)
                    gray = cv2.cvtColor(cv_img, cv2.COLOR_BGR2GRAY)
                    _, thresh = cv2.threshold(gray, 150, 255, cv2.THRESH_BINARY)

                    text = pytesseract.image_to_string(thresh)
                    #print(f"\n--- OCR result for {target} ---\n{text}")

                    if any(word.upper() in text.upper() for word in blocked_words):
                        #print(f"⛔ Removing {target}")
                        to_remove_rId.append(rId)
                        to_remove_files.append(img_path)

        # Remove flagged images from XML + rels
        for rId in to_remove_rId:
            elem = rid_to_element.get(rId)
            if elem is not None:
                parent = elem.getparent()
                parent.remove(elem)
            for rel in rels_root.findall("Relationship", namespaces={"": "http://schemas.openxmlformats.org/package/2006/relationships"}):
                if rel.get("Id") == rId:
                    rels_root.remove(rel)

        # Save changes
        tree.write(doc_xml_path, xml_declaration=True, encoding="UTF-8", standalone="yes")
        rels_tree.write(rels_path, xml_declaration=True, encoding="UTF-8", standalone="yes")

        # Delete flagged image files
        for f in to_remove_files:
            os.remove(f)

        # Repackage DOCX
        with ZipFile(output_path, 'w', ZIP_DEFLATED) as zip_out:
            for foldername, subfolders, filenames in os.walk(tmp_dir):
                for filename in filenames:
                    file_path = os.path.join(foldername, filename)
                    archive_name = os.path.relpath(file_path, tmp_dir)
                    zip_out.write(file_path, archive_name)

    finally:
        shutil.rmtree(tmp_dir)

    #print(f"\n✅ OCR image cleanup complete. Cleaned file saved at: {output_path}")

# -----------------------------
# Main pipeline
# -----------------------------
def replace_docx_text(file_path, output_path, patterns, blocked_words):
    """Pipeline: OCR image cleanup + XML text redaction + metadata cleanup."""
    tmp_out = output_path.replace(".docx", "_tmp.docx")

    # 1. IMAGE CLEANUP: choose method
    if has_wdp_images(file_path):
        remove_all_images(file_path, tmp_out)
    else:
        remove_flagged_images(file_path, tmp_out, blocked_words)

    # Second pass: run your existing XML/text/metadata cleanup
    with zipfile.ZipFile(tmp_out, 'r') as docx:
        files = {name: docx.read(name) for name in docx.namelist()}

    with zipfile.ZipFile(output_path, 'w') as new_docx:
        for name, data in files.items():
            if name.endswith("document.xml"):
                data = remove_drawings(data, patterns)
                data = replace_text_in_xml(data, patterns)
                data = unwrap_hyperlinks_from_document(data, patterns)
                data = remove_headers_footers(data)

            elif "header" in name or "footer" in name:
                data = replace_text_in_xml(data, patterns)

            elif name == "docProps/core.xml":
                data = strip_metadata(data)

            elif name.startswith("word/drawings/") or name.startswith("word/charts/"):
                data = remove_drawings(data, patterns)
                data = replace_text_in_xml(data, patterns)

            elif name.endswith(".rels"):
                data = remove_hyperlinks_from_rels(data, patterns)

            new_docx.writestr(name, data)

    os.remove(tmp_out)  # cleanup
    #print("✅ All sensitive text/images replaced successfully!")


# # -----------------------------
# # Run Script
# # -----------------------------
# if __name__ == "__main__":
#     input_path = r"C:\Users\98adt\Downloads\SHERRY COMES JUNE 5, 2020\Sherry Blueprint Questions answered - Copy.docx"
#     output_path = r"C:\Users\98adt\Downloads\doc_to_docx\output_redacted.docx"

#     replace_docx_text(input_path, output_path, patterns, BLOCKED_WORDS)




# ------------------------
# Main script
# ------------------------
# parent_dir = r"C:\Users\98adt\Downloads"
# output_dir = r"C:\Users\98adt\Downloads\doc_to_docx"
parent_dir = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy"
output_dir = r"C:\Users\98adt\Downloads\blueprint_redacted"
os.makedirs(output_dir, exist_ok=True)

for folder in os.listdir(parent_dir):
    if not folder[0].isdigit() and not folder.startswith(("Process and Instructions", "Blueprint Redesign", "Client Email Templates")):
        folder_path = os.path.join(parent_dir, folder)
        if not os.path.isdir(folder_path):
            continue

        most_recent_file = None
        most_recent_time = None

        for root, dirs, files in os.walk(folder_path):
            for file in files:
                if "blueprint" in file.lower() and file.lower().endswith((".docx", ".docx")):
                    file_path = os.path.join(root, file)
                    file_time = get_docx_last_saved(file_path) if file.lower().endswith(".docx") else get_doc_last_saved(file_path)
                    if file_time and (most_recent_time is None or file_time > most_recent_time):
                        most_recent_time = file_time
                        most_recent_file = file_path

        if most_recent_file and most_recent_time:
            key = clean_name(folder)
            timestamp = most_recent_time.strftime("%Y-%m-%d_%H-%M-%S")
            output_file = get_unique_filename(os.path.join(output_dir, f"{timestamp}.docx"))

            if most_recent_file.lower().endswith(".doc"):
                # convert_doc_to_docx(most_recent_file, output_file)
                convert_doc_to_docx(most_recent_file, output_dir, output_file)
            else:
                try:
                    Document(most_recent_file).save(output_file)
                except Exception as e:
                    print(f"⚠️ Skipping {most_recent_file} (save error: {e})")
                    continue

            # If you have text-cleaning functions, you can call them here
            # clean_docx(output_file, key)

            print(f"{key}: {most_recent_file} | {timestamp}")

            replace_docx_text(output_file, output_file, build_patterns(key, patterns), BLOCKED_WORDS)

            # print(f"{key}: {most_recent_file} | {timestamp}")

print("✅ Done")
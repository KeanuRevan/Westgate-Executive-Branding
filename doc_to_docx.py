import os
import re
import time
import zipfile
from datetime import datetime, timezone
import olefile
import pythoncom
import win32com.client
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_COLOR_INDEX
import copy
import cv2
import pytesseract
import io
from PIL import Image
import numpy as np
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn
import zipfile
from lxml import etree

# Path to Tesseract executable
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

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

# linkedin_pattern = re.compile(r"""
#     (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
#     linkedin\.com/(?:in|pub|profile|company|school|groups)/[A-Za-z0-9_.\-/%?=&#]+/?
# """, re.IGNORECASE | re.VERBOSE)

# linkedin_pattern = re.compile(r"""
#     (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?   # optional protocol + subdomain
#     linkedin\.com/(?:in|pub)/[A-Za-z0-9_.\-/%]+/?   # only profiles
# """, re.IGNORECASE | re.VERBOSE)

linkedin_pattern = re.compile(r"""
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    linkedin\.com/(?:in|pub|profile)/[A-Za-z0-9_.\-/%?=&#]+
""", re.IGNORECASE | re.VERBOSE)

social_pattern = re.compile(r"""
(
    # ------------------------
    # @handles (general)
    # ------------------------
    @[\w.]{1,30}

  | # ------------------------
    # LinkedIn
    # ------------------------
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    linkedin\.com/(?:in|pub|profile|company|school|groups)/[A-Za-z0-9_.\-/%?=&#]+

  | # Facebook
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    facebook\.com/[A-Za-z0-9_.\-/?=&#]+

  | # Twitter / X
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    (?:x\.com|twitter\.com)/[A-Za-z0-9_]+

  | # Instagram
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    instagram\.com/[A-Za-z0-9_.\-/?=&#]+

  | # TikTok
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    tiktok\.com/@[A-Za-z0-9_.\-]+

  | # YouTube
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    youtube\.com/(?:c/|channel/|user/|@)?[A-Za-z0-9_\-]+

  | # Reddit
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    reddit\.com/(?:u|user|r)/[A-Za-z0-9_\-]+

  | # Pinterest
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    pinterest\.com/[A-Za-z0-9_.\-/?=&#]+

  | # Threads
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    threads\.net/@[A-Za-z0-9_.\-]+

  | # Mastodon
    (?:https?://)?(?:[a-z]{2,3}\.)?(?:www\.)?
    mastodon\.social/@?[A-Za-z0-9_.\-]+
)
""", re.IGNORECASE | re.VERBOSE)

# social_pattern = re.compile(r"""
#     (?:                                  # Group URLs or handles
#         # Social media URLs
#         (?:https?://)?(?:www\.)?
#         (?:twitter\.com/[A-Za-z0-9_]+
#         |facebook\.com/[A-Za-z0-9_.\-]+
#         |instagram\.com/[A-Za-z0-9_.\-]+
#         |tiktok\.com/@[A-Za-z0-9_.\-]+)
#         |
#         # Social media handles (e.g., @username)
#         (?<!\w)@[A-Za-z0-9_.\-]+
#     )
# """, re.IGNORECASE | re.VERBOSE)

postal_pattern = re.compile(r"""
    \b\d{5}(?:-\d{4})?\b(?![-\d]) |
    \b[ABCEGHJ-NPRSTVXY]\d[ABCEGHJ-NPRSTV-Z][ -]?\d[ABCEGHJ-NPRSTV-Z]\d\b |
    \b[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}\b
""", re.VERBOSE | re.IGNORECASE)

phone_pattern = re.compile(r"""
(?<![/=])                 # don't match if preceded by / or =
(?:\+?\d{1,3}[\s.-]?)?    # optional country code
(?:\(?\d{3}\)?[\s.-]?)    # area code
\d{3}[\s.-]?\d{4}         # main number
(?!\d)(?!/)               # don't match if followed by more digits or /
""", re.VERBOSE)

email_pattern = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")

patterns = {
    email_pattern: "[EMAIL REMOVED]",
    linkedin_pattern: "[LinkedIn REMOVED]",
    social_pattern: "[SOCIAL MEDIA REMOVED]",
    postal_pattern: "[ZIP CODE REMOVED]",
    phone_pattern: "[PHONE NUMBER REMOVED]",
    # sherry_pattern: "[REMOVED SHERRY]"
}

# Blocked keywords (case-insensitive)
BLOCKED_WORDS = {"MARY", "ELIZABETH", "CAREER"}

# ------------------------
# Utility functions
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

def get_unique_filename(path):
    base, ext = os.path.splitext(path)
    candidate = path
    counter = 1
    while os.path.exists(candidate):
        candidate = f"{base}_({counter}){ext}"
        counter += 1
    return candidate

def strip_metadata(doc):
    core = doc.core_properties
    for f in ["author","category","comments","content_status","identifier","keywords","language","subject","title","version"]:
        setattr(core, f, "")
    for f in ["created","modified","last_printed"]:
        setattr(core, f, datetime(1900,1,1))
    for f in ["revision"]:
        setattr(core, f, 1)
    return doc

def clean_docx(file_path, folder_name, patterns={}):
    try:
        doc = Document(file_path)
        strip_metadata(doc)  # your existing metadata cleanup

        # --- WordprocessingML namespace ---
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

        # --- build name-based patterns ---
        folder_clean = clean_name(folder_name)
        name_parts = folder_clean.split()
        name_patterns = {}
        for part in name_parts:
            single = r"(?<!\w)" + re.escape(part) + r"(?!\w)"
            name_patterns[re.compile(single, re.IGNORECASE)] = "[REMOVED NAME]"

        # merge global + name-specific patterns
        all_patterns = {**patterns, **name_patterns}

        # --- run-by-run replacement ---
        def replace_text_in_paragraph(para, patterns, highlight=True):
            for run in para.runs:
                original = run.text
                new = original
                for pattern, repl in patterns.items():
                    new = pattern.sub(repl, new)
                if new != original:
                    run.text = new
                    if highlight:
                        run.font.highlight_color = WD_COLOR_INDEX.PINK

        # --- 1. Body paragraphs ---
        for para in doc.paragraphs:
            replace_text_in_paragraph(para, all_patterns)

        # --- 2. Tables in body ---
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        replace_text_in_paragraph(para, all_patterns)

        # --- 3. Headers & footers ---
        for section in doc.sections:
            for para in section.header.paragraphs:
                replace_text_in_paragraph(para, all_patterns)
            for para in section.footer.paragraphs:
                replace_text_in_paragraph(para, all_patterns)
            # tables inside headers/footers
            for table in section.header.tables + section.footer.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for para in cell.paragraphs:
                            replace_text_in_paragraph(para, all_patterns)

        # --- 4. Textboxes & Shapes ---
        for shape in doc.element.xpath(".//w:txbxContent//w:p", namespaces=ns):
            para = Paragraph(shape, doc)
            replace_text_in_paragraph(para, all_patterns)

        # --- 5. Footnotes & Endnotes ---
        for note_tag in ["footnote", "endnote"]:
            for p in doc.element.xpath(f".//w:{note_tag}//w:p", namespaces=ns):
                para = Paragraph(p, doc)
                replace_text_in_paragraph(para, all_patterns)

        # --- 6. Comments ---
        for p in doc.element.xpath(".//w:comment//w:p", namespaces=ns):
            para = Paragraph(p, doc)
            replace_text_in_paragraph(para, all_patterns)

        # --- 7. Remove LinkedIn hyperlinks ---
        for rel in list(doc.part.rels.values()):
            if "hyperlink" in rel.reltype and "linkedin.com" in str(rel.target_ref).lower():
                del doc.part.rels[rel.rId]

        # --- 8. Clean raw XML content ---
        with zipfile.ZipFile(file_path) as docx_file:
            xml = docx_file.read("word/document.xml")
            tree = etree.fromstring(xml)
            for para in tree.findall(".//w:p", ns):
                texts = [t.text for t in para.findall(".//w:t", ns) if t.text]
                if texts:
                    full_text = ''.join(texts)
                    for pattern, repl in all_patterns.items():
                        full_text = pattern.sub(repl, full_text)
                    # Replace back into XML nodes
                    t_nodes = para.findall(".//w:t", ns)
                    if t_nodes:
                        t_nodes[0].text = full_text
                        for t in t_nodes[1:]:
                            t.text = ""

        doc.save(file_path)

    except Exception as e:
        print(f"⚠️ Skipping cleaning {file_path}: {e}")

def convert_doc_to_docx(input_path, output_path):
    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(input_path)
        doc.SaveAs(output_path, FileFormat=16)
        doc.Close(False)
        time.sleep(0.5)
    except Exception as e:
        print(f"❌ Error converting {input_path}: {e}")
    finally:
        if word:
            try: word.Quit()
            except: pass
            del word
        pythoncom.CoUninitialize()

# def clean_names_in_docx(docx_path, names_list, save_path=None, highlight=True):
#     """
#     Remove names from a Word document, regardless of punctuation or numbers attached.
    
#     :param docx_path: Path to the input .docx file
#     :param names_list: List of names to remove
#     :param save_path: Path to save cleaned document (if None, overwrites original)
#     :param highlight: If True, highlights removed text in pink
#     """
#     doc = Document(docx_path)
    
#     # Build regex pattern for all names, ignoring punctuation or numbers around them
#     # \b ensures word boundaries, [^\w]* allows any non-alphanumeric chars around the name
#     escaped_names = [re.escape(name) for name in names_list]
#     # pattern = re.compile(r'\b[^\w]*(' + '|'.join(escaped_names) + r')[^\w]*\b', re.IGNORECASE)
#     # pattern = re.compile(r'[^A-Za-z0-9]*(' + '|'.join(escaped_names) + r')[^A-Za-z0-9]*', re.IGNORECASE)
#     pattern = re.compile(
#     r'(?:[\u00A0\W\uFEFF]*?)(' + '|'.join(escaped_names) + r')(?:[\u00A0\W\uFEFF]*?)',
#     re.IGNORECASE | re.UNICODE
# )
    
#     for para in doc.paragraphs:
#         for run in para.runs:
#             if pattern.search(run.text):
#                 new_text = pattern.sub('[REMOVED]', run.text)
#                 if new_text != run.text:
#                     run.text = new_text
#                     if highlight:
#                         run.font.highlight_color = WD_COLOR_INDEX.PINK

#     if save_path:
#         doc.save(save_path)
#     else:
#         doc.save(docx_path)


# # Example usage:
# names_to_remove = ["Sherry", "Nick", "Jean Paul", "RICK MCDONALD"]

# def clean_names_guaranteed(docx_path, names_list, save_path=None, highlight=True):
#     """
#     Guaranteed removal of names from a DOCX, even if split across runs, 
#     with punctuation, or special characters around them.
    
#     ⚠️ This approach will strip formatting in replaced paragraphs
#        to guarantee full removal.
#     """
#     doc = Document(docx_path)

#     # Build regex pattern for all names
#     escaped_names = [re.escape(name) for name in names_list]
#     # Match names with surrounding punctuation/numbers allowed
#     pattern = re.compile(r'[^A-Za-z0-9]*(' + '|'.join(escaped_names) + r')[^A-Za-z0-9]*', re.IGNORECASE)

#     def replace_in_paragraph(para):
#         full_text = "".join(run.text for run in para.runs)
#         new_text = pattern.sub("[REMOVED NAME]", full_text)
#         if new_text != full_text:
#             # Clear all runs and rebuild with replacement
#             for run in para.runs:
#                 run.text = ""
#             run = para.add_run(new_text)
#             if highlight:
#                 run.font.highlight_color = WD_COLOR_INDEX.PINK

#     # Process body paragraphs
#     for para in doc.paragraphs:
#         replace_in_paragraph(para)

#     # Process tables too
#     for table in doc.tables:
#         for row in table.rows:
#             for cell in row.cells:
#                 for para in cell.paragraphs:
#                     replace_in_paragraph(para)

#     # Save result
#     if save_path:
#         doc.save(save_path)
#     else:
#         doc.save(docx_path)


# # Example usage
# names_to_remove = ["Sherry", "Nick", "Jean Paul", "RICK MCDONALD"]

# ------------------------
# Main script C:\Users\98adt\Downloads\
# ------------------------
parent_dir = r"C:\Users\98adt\Downloads"
# parent_dir = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy"
output_dir = r"C:\Users\98adt\Downloads\doc_to_docx"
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
                if "blueprint" in file.lower() and file.lower().endswith((".docx",".docx")):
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
                convert_doc_to_docx(most_recent_file, output_file)
            else:
                try:
                    Document(most_recent_file).save(output_file)
                except Exception as e:
                    print(f"⚠️ Skipping {most_recent_file} (save error: {e})")
                    continue

            # clean_names_in_docx(output_file, names_to_remove)
            # clean_names_guaranteed(output_file, names_to_remove)
            clean_docx(output_file, key)
            # clean_docx(output_file, key, patterns)
            print(f"{key}: {most_recent_file} | {timestamp}")

print("✅ Done")
import os
import re
from datetime import timezone
from docx import Document
import olefile  # pip install olefile
import zipfile

# Path to your parent directory
parent_dir = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy"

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

# Regex to match stopwords
stopwords_pattern = re.compile(r"\b(?:{})\b".format("|".join(stopwords)), re.IGNORECASE)

# Regex to match common date formats
date_pattern = re.compile(r"""
    (?:\d{4}[-/]\d{2}[-/]\d{2}) |        # 2022-07-14 or 2022/07/14
    (?:\d{2}[-/]\d{2}[-/]\d{4}) |        # 14/07/2022 or 07/14/2022
    (?:\d{8}) |                          # 20220714
    (?:\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{4}\b) | # July 14, 2022
    (?:\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*,?\s+\d{4})       # 14 July 2022
""", re.VERBOSE | re.IGNORECASE)

# Regex to remove unwanted special characters
special_char_pattern = re.compile(r"[(),]")

def get_docx_last_saved(file_path):
    """Extract 'Date last saved' from a .docx file."""
    try:
        # Ensure it's a valid ZIP package (.docx files are ZIPs)
        if not zipfile.is_zipfile(file_path):
            raise ValueError("Not a valid .docx file")
        doc = Document(file_path)
        modified = doc.core_properties.modified
        if modified:
            return modified.astimezone(timezone.utc)
    except Exception as e:
        print(f"⚠️ Skipping {file_path} (.docx error: {e})")
    return None

def get_doc_last_saved(file_path):
    """Extract 'Date last saved' from a .doc file using olefile."""
    try:
        if olefile.isOleFile(file_path):
            ole = olefile.OleFileIO(file_path)
            props = ole.get_metadata()
            if props.last_saved_time:
                # olefile returns naive datetime → assume local time
                return props.last_saved_time.astimezone(timezone.utc)
    except Exception as e:
        print(f"⚠️ Skipping {file_path} (.doc error: {e})")
    return None

def clean_name(text: str) -> str:
    """Clean folder/file name."""
    # Remove dates
    text = date_pattern.sub("", text)
    
    # Split at first stopword
    parts = stopwords_pattern.split(text, maxsplit=1)
    text = parts[0] if parts else text
    
    # Remove special characters ((), ,)
    text = special_char_pattern.sub("", text)
    
    # Strip extra spaces and dashes
    return text.strip(" -")































# Dictionary to store results
latest_blueprints = {}

# Loop through each top-level folder
for folder in os.listdir(parent_dir):
    if not folder[0].isdigit() and not folder.startswith(("Process and Instructions", "Blueprint Redesign", "Client Email Templates")): 
        folder_path = os.path.join(parent_dir, folder)
        if not os.path.isdir(folder_path):
            continue
        
        most_recent_file = None
        most_recent_time = None
        
        # Walk through subfolders
        for root, dirs, files in os.walk(folder_path):
            for file in files:
                if "blueprint" in file.lower() and file.lower().endswith((".docx", ".doc")):
                    file_path = os.path.join(root, file)

                    if file.lower().endswith(".docx"):
                        file_time = get_docx_last_saved(file_path)
                    else:
                        file_time = get_doc_last_saved(file_path)

                    if file_time and (most_recent_time is None or file_time > most_recent_time):
                        most_recent_time = file_time
                        most_recent_file = file_path
        
        # Save most recent blueprint for this folder
        if most_recent_file:
            key = "_".join(folder.split()) if len(folder.split()) > 2 else folder
            latest_blueprints[key] = most_recent_file

# Print results
for person, blueprint in latest_blueprints.items():
    print(f"{person}: {blueprint}")

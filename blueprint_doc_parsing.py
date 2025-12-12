# https://stackoverflow.com/questions/61242017/how-to-extract-metadata-from-docx-file-using-python


import os
import re
from datetime import datetime, timezone
from docx import Document
import olefile  # pip install olefile
import spacy
nlp = spacy.load("en_core_web_sm")

# search_term = "blueprint"
# search_root = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy"  # change this to your starting directory

# for root, dirs, files in os.walk(search_root):
#     print(root)
#     for name in files:
#         if search_term.lower() in name.lower():  # case-insensitive match
#             # print(os.path.join(root, name))
#             # print(name)
#             file_path = os.path.join(root, name)

#             # try:
#             #     # Open the Word document
#             #     doc = Document(file_path)

#             #     # Get the core properties
#             #     props = doc.core_properties

#             #     # Date last saved = 'modified' in core properties
#             #     print(f"File: {file_path}")
#             #     print(f"  Date last saved: {props.modified}")
#             #     # print("-" * 60)

#             # except Exception as e:
#             #     print(f"Could not read properties for {file_path}: {e}")
#             try:
#                 doc = Document(file_path)
#                 utc_time = doc.core_properties.modified  # datetime in UTC
#                 local_time = utc_time.astimezone() if utc_time else None

#                 print(f"\nFile: {file_path}")
#                 # print(f"Date last saved (UTC):   {utc_time}")
#                 print(f"Date last saved (Local): {local_time}")

#                 print(file_path)

#                 # print(root)
#             except Exception as e:
#                 print(f"\n[Error] Could not read {file_path}: {e}")


# # for root, dirs, files in os.walk(search_root):
# #     # print(files)

# #     # primary_folder = os.path.basename(root)   # just the folder name
# #     # print("Primary folder:", primary_folder)
# #     # # print("Full path:", root)
# #     # # print()
# #     print("Top-level folder:", os.path.basename(search_root))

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
stopwords_pattern = re.compile(
    r"\b(?:{})\b".format("|".join(stopwords)),
    re.IGNORECASE
)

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




# # Regex to match most email addresses
# email_pattern = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
# # email_pattern = r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b"

# # Regex to match common phone number patterns
# phone_pattern = re.compile(r"""
# (
#     # International format e.g. +1 123 456 7890 or +44 20 1234 5678
#     (\+\d{1,3}[\s-]?)? 

#     # Optional parentheses for area code
#     (\(?\d{1,4}\)?[\s.-]?)?

#     # Main number parts
#     (\d{1,4}[\s.-]?){2,4}

#     # Optional extension e.g., x123 or ext123
#     (\s*(ext|x|extension)\s*\d{1,5})?
# )
# """, re.VERBOSE)

# # Regex to match multiple social media URLs
# social_pattern = re.compile(
#     r"(https?:\/\/)?(www\.)?(linkedin\.com|facebook\.com|instagram\.com|twitter\.com|x\.com|tiktok\.com|youtube\.com|github\.com)\/[^\s]+",
#     re.IGNORECASE
# )

# address_pattern = re.compile(r"""
# (
#     # Street addresses (common worldwide patterns)
#     \d{1,6}\s+[A-Za-z0-9.,'’\-\s]+
#     (?:Street|St|Avenue|Ave|Road|Rd|Boulevard|Blvd|Lane|Ln|Drive|Dr|
#        Court|Ct|Square|Sq|Trail|Trl|Parkway|Pkwy|Circle|Cir|
#        Way|Place|Pl|Terrace|Ter|Highway|Hwy|Close|Crescent|Cres|Row|Alley|Ally)\b

#   | # US ZIP (12345 or 12345-6789)
#     \b\d{5}(?:-\d{4})?\b

#   | # Canada postal (K1A 0B1)
#     \b[ABCEGHJ-NPRSTVXY]\d[ABCEGHJ-NPRSTV-Z][ -]?\d[ABCEGHJ-NPRSTV-Z]\d\b

#   | # UK postcodes (SW1A 1AA)
#     \b[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}\b

#   | # Australia (e.g., 2000, 4006)
#     \b\d{4}\b

#   | # General Europe (NL 1234 AB, DE 12345, FR 75008, etc.)
#     \b\d{4,5}(?:\s?[A-Z]{2})?\b

#   | # India PIN codes (6 digits)
#     \b\d{6}\b
# )
# """, re.VERBOSE | re.IGNORECASE)

# # Improved regex for social media handles + URLs
# social_pattern = re.compile(r"""
# (
#     # @handles like @username
#     @[\w.]{1,30}

#   | # Social media URLs (http/https optional, www optional, including subdomains and paths)
#     (?:https?://)?(?:www\.)?
#     (?:twitter|x|instagram|ig|tiktok|tt|facebook|fb|linkedin|lnkd|
#        snapchat|sc|youtube|yt|pinterest|pin|reddit|rdt|threads|
#        mastodon|tumblr|tmb|weibo|vk)
#     \.[a-z]{2,3}(?:[^\s]*)?

#   | # Mentions like "Twitter @user" or "Instagram myprofile"
#     (?:twitter|x|instagram|ig|tiktok|tt|facebook|fb|linkedin|lnkd|
#        snapchat|sc|youtube|yt|pinterest|pin|reddit|rdt|threads|
#        mastodon|tumblr|tmb|weibo|vk)\s*@?\w+
# )
# """, re.VERBOSE | re.IGNORECASE)


def get_docx_last_saved(file_path):
    """Extract 'Date last saved' from a .docx file."""
    try:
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
                # olefile returns naive datetime → local time
                return props.last_saved_time.astimezone(timezone.utc)
    except Exception as e:
        print(f"⚠️ Skipping {file_path} (.doc error: {e})")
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

# Dictionary to store results
latest_blueprints = {}

# Loop through each top-level folder
for folder in os.listdir(parent_dir):
    if not folder[0].isdigit() and not folder.startswith(("Process and Instructions", "Blueprint Redesign", "Client Email Templates")): 
        folder_path = os.path.join(parent_dir, folder)
        if not os.path.isdir(folder_path):
            continue  # skip if not a folder
        
        most_recent_file = None
        most_recent_time = None
        
        # Walk through each subfolder
        for root, dirs, files in os.walk(folder_path):
            for file in files:
                if "blueprint" in file.lower() and file.lower().endswith((".docx", ".doc")):
                    file_path = os.path.join(root, file)

                    if file.lower().endswith(".docx"):
                        file_time = get_docx_last_saved(file_path)
                    else:
                        file_time = get_doc_last_saved(file_path)

                    if file_time is not None:
                        if most_recent_time is None or file_time > most_recent_time:
                            most_recent_time = file_time
                            most_recent_file = file_path
                            # print(f"\nFile: {file_path}")
                            # print(f"Date last saved (UTC): {most_recent_time}")
        
        # Save the most recent file for this folder (if found)
        if most_recent_file:
            # print(clean_name(folder))
            # if len(folder.split()) > 2:
            #     latest_blueprints["_".join(folder.split())] = most_recent_file
            # else: 
            latest_blueprints[clean_name(folder)] = most_recent_file

# Print results
for person, blueprint in latest_blueprints.items():
    print(f"{clean_name(person)}: {blueprint}")




    #                 doc = Document(file_path)
                # utc_time = doc.core_properties.modified  # datetime in UTC
#                 local_time = utc_time.astimezone() if utc_time else None

#                 print(f"\nFile: {file_path}")
#                 # print(f"Date last saved (UTC):   {utc_time}")
#                 print(f"Date last saved (Local): {local_time}")
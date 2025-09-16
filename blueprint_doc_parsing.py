# https://stackoverflow.com/questions/61242017/how-to-extract-metadata-from-docx-file-using-python


import os
import re
from docx import Document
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

def clean_name(text: str) -> str:
    # Remove dates
    text = date_pattern.sub("", text)
    
    # Split at first stopword
    parts = stopwords_pattern.split(text, maxsplit=1)
    text = parts[0] if parts else text
    
    # Remove special characters ((), ,)
    text = special_char_pattern.sub("", text)
    
    # Strip extra spaces, dashes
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
        most_recent_time = 0
        
        # Walk through each subfolder
        for root, dirs, files in os.walk(folder_path):
            for file in files:
                if "blueprint" in file.lower() and file.endswith((".docx", ".doc")):  # case-insensitive search
                # if "blueprint" in file.lower():  # case-insensitive search
                    file_path = os.path.join(root, file)
                    file_time = os.path.getmtime(file_path)  # last modified time

                    # doc = Document(file_path)
                    # utc_time = doc.core_properties.modified  # datetime in UTC
                    # local_time = utc_time.astimezone() if utc_time else None

                    # print(f"\nFile: {file_path}")
                    # # print(f"Date last saved (UTC):   {utc_time}")
                    # print(f"Date last saved (Local): {local_time}")

                    # print(file_path)
                    
                    if file_time > most_recent_time:
                        most_recent_time = file_time
                        most_recent_file = file_path
        
        # Save the most recent file for this folder (if found)
        if most_recent_file:



            # print(len(folder.split()))

            # folder = date_pattern.sub("", folder)


            if len(folder.split()) > 2:
                latest_blueprints[clean_name(folder)] = most_recent_file
            else: 
                latest_blueprints[folder] = most_recent_file

            #     text = folder

            #     doc = nlp(text)

            #     for ent in doc.ents:
            #         if ent.label_ == "PERSON":
            #             folder = ent.text

        
        # print(folder)
            # latest_blueprints[folder] = most_recent_file
            # latest_blueprints[clean_name(folder)] = most_recent_file

# Print results
for person, blueprint in latest_blueprints.items():

    # print(person)

    print(f"{person}: {blueprint}")

    # text = person

    # doc = nlp(text)

    # for ent in doc.ents:
    #     if ent.label_ == "PERSON":
    #         print("Name:", ent.text)


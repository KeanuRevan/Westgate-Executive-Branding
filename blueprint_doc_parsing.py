# https://stackoverflow.com/questions/61242017/how-to-extract-metadata-from-docx-file-using-python


import os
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

import os

# Path to your parent directory
parent_dir = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy"

# Dictionary to store results
latest_blueprints = {}

# Loop through each top-level folder
for folder in os.listdir(parent_dir):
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
        latest_blueprints[folder] = most_recent_file
    
    # print(folder)

# Print results
for person, blueprint in latest_blueprints.items():

    # print(person)

    # # print(f"{person}: {blueprint}")

    doc = nlp(person)

    for ent in doc.ents:
        if ent.label_ == "PERSON":
            print("Name:", ent.person)


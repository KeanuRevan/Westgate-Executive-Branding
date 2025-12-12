# from zipfile import ZipFile, ZIP_DEFLATED
# from lxml import etree
# from PIL import Image
# import pytesseract
# import cv2
# import numpy as np
# import os
# import shutil
# import tempfile

# # Path to your Tesseract executable
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# # Keywords to search for (case-insensitive)
# BLOCKED_WORDS = {"MARY", "ELIZABETH", "CAREER"}

# # Input and output DOCX
# # docx_path = r"C:\Users\98adt\Downloads\SHERRY COMES JUNE 5, 2020\Sherry Blueprint Questions answered - Copy.docx"
# docx_path = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\ANN DREW\Annie Drew Blueprint Follow-up Questions 2.docx"
# output_path = r"C:\Users\98adt\Downloads\doc_to_docx\pic.docx"

# # Namespaces
# NS = {
#     "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
#     "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
#     "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
#     "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
# }

# # Step 1: Extract DOCX to temp folder
# tmp_dir = tempfile.mkdtemp()
# with ZipFile(docx_path, 'r') as zip_ref:
#     zip_ref.extractall(tmp_dir)

# # Step 2: Parse document.xml
# doc_xml_path = os.path.join(tmp_dir, "word/document.xml")
# tree = etree.parse(doc_xml_path)
# root = tree.getroot()

# # Step 3: Map rId → element for removal
# rid_to_element = {}

# for drawing in root.findall(".//w:drawing", namespaces=NS):
#     blip = drawing.find(".//a:blip", namespaces=NS)
#     if blip is not None:
#         rId = blip.get(f"{{{NS['r']}}}embed")
#         if rId:
#             rid_to_element[rId] = drawing

# # Step 4: Parse relationships to find images
# rels_path = os.path.join(tmp_dir, "word/_rels/document.xml.rels")
# rels_tree = etree.parse(rels_path)
# rels_root = rels_tree.getroot()

# # Track images to remove
# to_remove_rId = []
# to_remove_files = []

# for rel in rels_root.findall("Relationship", namespaces={"": "http://schemas.openxmlformats.org/package/2006/relationships"}):
#     rId = rel.get("Id")
#     target = rel.get("Target")
#     if "media/" in target:
#         img_path = os.path.join(tmp_dir, "word", target.replace("/", os.sep))
#         if os.path.exists(img_path):
#             # # Skip WDP images
#             # if img_path.lower().endswith(".wdp"):
#             #     print(f"⚠️ Skipping {target} (WDP image not supported)")
#             #     continue
#             # try:
#             if img_path.lower().endswith(".wdp"):
#                 print(f"⛔ Removing {target} (WDP image)")
#                 to_remove_rId.append(rId)
#                 to_remove_files.append(img_path)
#                 continue
#             try:
#                 pil_img = Image.open(img_path)

#                 # OCR processing
#                 cv_img = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)
#                 gray = cv2.cvtColor(cv_img, cv2.COLOR_BGR2GRAY)
#                 _, thresh = cv2.threshold(gray, 150, 255, cv2.THRESH_BINARY)
#                 text = pytesseract.image_to_string(thresh)
#                 print(f"\n--- OCR result for {target} ---\n{text}")

#                 if any(word.upper() in text.upper() for word in BLOCKED_WORDS):
#                     print(f"⛔ Removing {target}")
#                     to_remove_rId.append(rId)
#                     to_remove_files.append(img_path)

#             except Exception as e:
#                 print(f"⚠️ Could not process {target}: {e}")

# # Step 5: Remove flagged images from XML
# for rId in to_remove_rId:
#     elem = rid_to_element.get(rId)
#     if elem is not None:
#         parent = elem.getparent()
#         parent.remove(elem)
#     # Also remove relationship entry
#     for rel in rels_root.findall("Relationship", namespaces={"": "http://schemas.openxmlformats.org/package/2006/relationships"}):
#         if rel.get("Id") == rId:
#             rels_root.remove(rel)

# # Step 6: Save updated XMLs
# tree.write(doc_xml_path, xml_declaration=True, encoding="UTF-8", standalone="yes")
# rels_tree.write(rels_path, xml_declaration=True, encoding="UTF-8", standalone="yes")

# # Step 7: Delete image files
# for f in to_remove_files:
#     os.remove(f)

# # Step 8: Repackage into new DOCX
# with ZipFile(output_path, 'w', ZIP_DEFLATED) as zip_out:
#     for foldername, subfolders, filenames in os.walk(tmp_dir):
#         for filename in filenames:
#             file_path = os.path.join(foldername, filename)
#             archive_name = os.path.relpath(file_path, tmp_dir)
#             zip_out.write(file_path, archive_name)

# # Step 9: Cleanup temp folder
# shutil.rmtree(tmp_dir)

# print(f"\n✅ Done. Cleaned file saved at: {output_path}")




# from zipfile import ZipFile, ZIP_DEFLATED
# from lxml import etree
# from PIL import Image
# import pytesseract
# import cv2
# import numpy as np
# import os
# import shutil
# import tempfile

# # Path to Tesseract executable
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# # Keywords to search for (case-insensitive)
# BLOCKED_WORDS = {"MARY", "ELIZABETH", "CAREER"}

# # Input and output DOCX
# docx_path = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\ANN DREW\Annie Drew Blueprint Follow-up Questions 2.docx"
# output_path = r"C:\Users\98adt\Downloads\doc_to_docx\pic.docx"

# # Namespaces
# NS = {
#     "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
#     "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
#     "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
#     "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
# }

# # Step 1: Extract DOCX to temp folder
# tmp_dir = tempfile.mkdtemp()
# with ZipFile(docx_path, 'r') as zip_ref:
#     zip_ref.extractall(tmp_dir)

# # Step 2: Parse document.xml
# doc_xml_path = os.path.join(tmp_dir, "word/document.xml")
# tree = etree.parse(doc_xml_path)
# root = tree.getroot()

# # Step 3: Map rId → element for removal
# rid_to_element = {}
# for drawing in root.findall(".//w:drawing", namespaces=NS):
#     blip = drawing.find(".//a:blip", namespaces=NS)
#     if blip is not None:
#         rId = blip.get(f"{{{NS['r']}}}embed")
#         if rId:
#             rid_to_element[rId] = drawing

# # Step 4: Parse relationships to find images
# rels_path = os.path.join(tmp_dir, "word/_rels/document.xml.rels")
# rels_tree = etree.parse(rels_path)
# rels_root = rels_tree.getroot()

# to_remove_rId = []
# to_remove_files = []

# for rel in rels_root.findall("Relationship", namespaces={"": "http://schemas.openxmlformats.org/package/2006/relationships"}):
#     rId = rel.get("Id")
#     target = rel.get("Target")
#     if "media/" in target:
#         img_path = os.path.join(tmp_dir, "word", target.replace("/", os.sep))
#         if os.path.exists(img_path):
#             # Remove WDP images
#             if img_path.lower().endswith(".wdp"):
#                 print(f"⛔ Removing {target} (WDP image)")
#                 to_remove_rId.append(rId)
#                 to_remove_files.append(img_path)
#                 continue
#             try:
#                 pil_img = Image.open(img_path)

#                 # OCR processing
#                 cv_img = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)
#                 gray = cv2.cvtColor(cv_img, cv2.COLOR_BGR2GRAY)
#                 _, thresh = cv2.threshold(gray, 150, 255, cv2.THRESH_BINARY)
#                 text = pytesseract.image_to_string(thresh)
#                 print(f"\n--- OCR result for {target} ---\n{text}")

#                 if any(word.upper() in text.upper() for word in BLOCKED_WORDS):
#                     print(f"⛔ Removing {target}")
#                     to_remove_rId.append(rId)
#                     to_remove_files.append(img_path)

#             except Exception as e:
#                 print(f"⚠️ Could not process {target}: {e}")

# # Step 5: Remove flagged images from XML
# for rId in to_remove_rId:
#     elem = rid_to_element.get(rId)
#     if elem is not None:
#         parent = elem.getparent()
#         parent.remove(elem)
#     for rel in rels_root.findall("Relationship", namespaces={"": "http://schemas.openxmlformats.org/package/2006/relationships"}):
#         if rel.get("Id") == rId:
#             rels_root.remove(rel)

# # Step 6: Save updated XMLs
# tree.write(doc_xml_path, xml_declaration=True, encoding="UTF-8", standalone="yes")
# rels_tree.write(rels_path, xml_declaration=True, encoding="UTF-8", standalone="yes")

# # Step 7: Delete image files
# for f in to_remove_files:
#     os.remove(f)

# # Step 8: Repackage into new DOCX
# with ZipFile(output_path, 'w', ZIP_DEFLATED) as zip_out:
#     for foldername, subfolders, filenames in os.walk(tmp_dir):
#         for filename in filenames:
#             file_path = os.path.join(foldername, filename)
#             archive_name = os.path.relpath(file_path, tmp_dir)
#             zip_out.write(file_path, archive_name)

# # Step 9: Cleanup temp folder
# shutil.rmtree(tmp_dir)

# print(f"\n✅ Done. Cleaned file saved at: {output_path}")



# from zipfile import ZipFile, ZIP_DEFLATED
# from lxml import etree
# from PIL import Image
# import pytesseract
# import cv2
# import numpy as np
# import os
# import shutil
# import tempfile

# # Path to Tesseract executable
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# # Keywords to search for (case-insensitive)
# BLOCKED_WORDS = {"MARY", "ELIZABETH", "CAREER"}

# # Input and output DOCX
# docx_path = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\ANN DREW\Annie Drew Blueprint Follow-up Questions 2.docx"
# output_path = r"C:\Users\98adt\Downloads\doc_to_docx\pic.docx"

# # Namespaces
# NS = {
#     "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
#     "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
#     "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
#     "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
# }

# RELS_NS = {"pr": "http://schemas.openxmlformats.org/package/2006/relationships"}

# # Step 1: Extract DOCX to temp folder
# tmp_dir = tempfile.mkdtemp()
# with ZipFile(docx_path, 'r') as zip_ref:
#     zip_ref.extractall(tmp_dir)

# # Step 2: Parse document.xml
# doc_xml_path = os.path.join(tmp_dir, "word/document.xml")
# tree = etree.parse(doc_xml_path)
# root = tree.getroot()

# # Step 3: Map rId → element for removal
# rid_to_element = {}
# for drawing in root.findall(".//w:drawing", namespaces=NS):
#     blip = drawing.find(".//a:blip", namespaces=NS)
#     if blip is not None:
#         rId = blip.get(f"{{{NS['r']}}}embed")
#         if rId:
#             rid_to_element[rId] = drawing

# # Step 4: Parse relationships to find images
# rels_path = os.path.join(tmp_dir, "word/_rels/document.xml.rels")
# rels_tree = etree.parse(rels_path)
# rels_root = rels_tree.getroot()

# to_remove_rId = []
# to_remove_files = []

# for rel in rels_root.findall("pr:Relationship", namespaces=RELS_NS):
#     rId = rel.get("Id")
#     target = rel.get("Target")
#     if "media/" in target:
#         img_path = os.path.join(tmp_dir, "word", target.replace("/", os.sep))
#         if os.path.exists(img_path):
#             # Remove WDP images immediately
#             if img_path.lower().endswith(".wdp"):
#                 print(f"⛔ Removing {target} (WDP image)")
#                 to_remove_rId.append(rId)
#                 to_remove_files.append(img_path)
#                 continue
#             try:
#                 # OCR processing
#                 pil_img = Image.open(img_path)
#                 cv_img = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)
#                 gray = cv2.cvtColor(cv_img, cv2.COLOR_BGR2GRAY)
#                 _, thresh = cv2.threshold(gray, 150, 255, cv2.THRESH_BINARY)
#                 text = pytesseract.image_to_string(thresh)
#                 print(f"\n--- OCR result for {target} ---\n{text}")

#                 if any(word.upper() in text.upper() for word in BLOCKED_WORDS):
#                     print(f"⛔ Removing {target} (contains blocked word)")
#                     to_remove_rId.append(rId)
#                     to_remove_files.append(img_path)
#             except Exception as e:
#                 print(f"⚠️ Could not process {target}: {e}")

# # Step 5: Remove flagged images from XML
# for rId in to_remove_rId:
#     elem = rid_to_element.get(rId)
#     if elem is not None:
#         parent = elem.getparent()
#         parent.remove(elem)
#     for rel in rels_root.findall("pr:Relationship", namespaces=RELS_NS):
#         if rel.get("Id") == rId:
#             rels_root.remove(rel)

# # Step 6: Save updated XMLs
# tree.write(doc_xml_path, xml_declaration=True, encoding="UTF-8", standalone="yes")
# rels_tree.write(rels_path, xml_declaration=True, encoding="UTF-8", standalone="yes")

# # Step 7: Delete image files
# for f in to_remove_files:
#     os.remove(f)

# # Step 8: Repackage into new DOCX
# with ZipFile(output_path, 'w', ZIP_DEFLATED) as zip_out:
#     for foldername, subfolders, filenames in os.walk(tmp_dir):
#         for filename in filenames:
#             file_path = os.path.join(foldername, filename)
#             archive_name = os.path.relpath(file_path, tmp_dir)
#             zip_out.write(file_path, archive_name)

# # Step 9: Cleanup temp folder
# shutil.rmtree(tmp_dir)

# print(f"\n✅ Done. Cleaned file saved at: {output_path}")


# import zipfile
# import os
# import shutil
# from lxml import etree
# from docx import Document

# def remove_wdp_images(docx_path, output_path):
#     # Create a temp directory to work with docx content
#     temp_dir = "temp_docx"
#     if os.path.exists(temp_dir):
#         shutil.rmtree(temp_dir)
#     os.makedirs(temp_dir)

#     # Extract docx (zip) contents
#     with zipfile.ZipFile(docx_path, 'r') as zip_ref:
#         zip_ref.extractall(temp_dir)

#     media_path = os.path.join(temp_dir, "word", "media")
#     if os.path.exists(media_path):
#         for filename in os.listdir(media_path):
#             if filename.lower().endswith(".wdp"):
#                 print(f"Removing: {filename}")
#                 os.remove(os.path.join(media_path, filename))

#     # Also remove references to .wdp images in document.xml
#     doc_xml_path = os.path.join(temp_dir, "word", "document.xml")
#     tree = etree.parse(doc_xml_path)
#     ns = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
#           'r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
    
#     # Find all drawing elements that reference .wdp files
#     for blip in tree.xpath('//a:blip', namespaces={'a':'http://schemas.openxmlformats.org/drawingml/2006/main'}):
#         embed = blip.attrib.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
#         if embed:
#             rels_path = os.path.join(temp_dir, "word", "_rels", "document.xml.rels")
#             rels_tree = etree.parse(rels_path)
#             for rel in rels_tree.xpath('//rel:Relationship', namespaces={'rel':'http://schemas.openxmlformats.org/package/2006/relationships'}):
#                 if rel.attrib['Id'] == embed and rel.attrib['Target'].lower().endswith('.wdp'):
#                     print(f"Removing relationship for: {rel.attrib['Target']}")
#                     rel.getparent().remove(rel)
#                     # Remove the blip element
#                     blip.getparent().remove(blip)

#             # Save the updated relationships
#             rels_tree.write(rels_path, xml_declaration=True, encoding='UTF-8')

#     # Save the updated document.xml
#     tree.write(doc_xml_path, xml_declaration=True, encoding='UTF-8')

#     # Repack the .docx
#     shutil.make_archive(output_path.replace('.docx',''), 'zip', temp_dir)
#     # Rename the .zip back to .docx
#     shutil.move(output_path.replace('.docx','') + '.zip', output_path)

#     # Clean up temp directory
#     shutil.rmtree(temp_dir)
#     print(f"Saved cleaned file as {output_path}")

# docx_path = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\ANN DREW\Annie Drew Blueprint Follow-up Questions 2.docx"
# output_path = r"C:\Users\98adt\Downloads\doc_to_docx\pic.docx"

# from docx import Document

# def remove_all_images(docx_path, output_path):
#     doc = Document(docx_path)
#     for shape in doc.inline_shapes:
#         # Remove the parent paragraph containing the image
#         p = shape._inline.getparent()
#         p.getparent().remove(p)
#     doc.save(output_path)

# # Example usage
# remove_all_images(docx_path, output_path)



# import zipfile
# import os
# from PIL import Image
# import pytesseract
# import io

# # Path to your Tesseract installation
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# def extract_text_from_images(docx_path):
#     text_results = {}
#     with zipfile.ZipFile(docx_path, 'r') as docx:
#         # Images are stored inside word/media/
#         for file in docx.namelist():
#             if file.startswith("word/media/") and file.lower().endswith((".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff")):
#                 with docx.open(file) as img_file:
#                     image_data = img_file.read()
#                     image = Image.open(io.BytesIO(image_data))

#                     # Run OCR
#                     try:
#                         text = pytesseract.image_to_string(image)
#                     except Exception as e:
#                         text = f"❌ OCR failed: {e}"

#                     text_results[file] = text.strip()
#     return text_results


# # Example usage
# results = extract_text_from_images(docx_path)

# for img_name, text in results.items():
#     print(f"\n--- OCR result for {img_name} ---\n{text}")
















# import zipfile
# import os
# import shutil
# from lxml import etree

# def remove_wdp_images(docx_path, output_path):
#     temp_dir = "temp_docx"
#     if os.path.exists(temp_dir):
#         shutil.rmtree(temp_dir)
#     os.makedirs(temp_dir)

#     # 1. Extract the .docx
#     with zipfile.ZipFile(docx_path, 'r') as zip_ref:
#         zip_ref.extractall(temp_dir)

#     # 2. Remove .wdp files in word/media/
#     media_dir = os.path.join(temp_dir, "word", "media")
#     if os.path.exists(media_dir):
#         for filename in os.listdir(media_dir):
#             if filename.lower().endswith(".wdp"):
#                 print(f"Removing {filename}")
#                 os.remove(os.path.join(media_dir, filename))

#     # 3. Clean up relationships pointing to .wdp files
#     rels_path = os.path.join(temp_dir, "word", "_rels", "document.xml.rels")
#     if os.path.exists(rels_path):
#         tree = etree.parse(rels_path)
#         for rel in tree.xpath('//rel:Relationship', namespaces={'rel':'http://schemas.openxmlformats.org/package/2006/relationships'}):
#             target = rel.attrib.get('Target', '').lower()
#             if target.endswith('.wdp'):
#                 print(f"Removing relationship to {target}")
#                 rel.getparent().remove(rel)
#         tree.write(rels_path, xml_declaration=True, encoding="UTF-8")

#     # 4. Repack into a new .docx
#     shutil.make_archive(output_path.replace('.docx',''), 'zip', temp_dir)
#     shutil.move(output_path.replace('.docx','') + '.zip', output_path)

#     # 5. Cleanup
#     shutil.rmtree(temp_dir)
#     print(f"✅ Cleaned file saved as {output_path}")

# # Example usage
# docx_path = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\ANN DREW\Annie Drew Blueprint Follow-up Questions 2.docx"
# output_path = r"C:\Users\98adt\Downloads\doc_to_docx\pic.docx"

# remove_wdp_images(docx_path, output_path)


import subprocess
import os

# def doc_to_docx_libreoffice(input_path, output_dir=None):
#     input_path = os.path.abspath(input_path)
#     if not output_dir:
#         output_dir = os.path.dirname(input_path)
    
#     subprocess.run([
#         "soffice",  # or full path to soffice.exe
#         "--headless",
#         "--convert-to", "docx",
#         "--outdir", output_dir,
#         input_path
#     ], check=True)
    
#     print(f"Converted {input_path} to {output_dir}")
#     return os.path.join(output_dir, os.path.splitext(os.path.basename(input_path))[0] + ".docx")

def doc_to_docx_libreoffice(input_path, output_dir=None):
    input_path = os.path.abspath(input_path)

    if not output_dir:
        output_dir = os.path.dirname(input_path)
    else:
        # Ensure output_dir is a directory, not a full file path
        output_dir = os.path.abspath(output_dir)
        os.makedirs(output_dir, exist_ok=True)

    # Full path to soffice.exe (safer than relying on PATH)
    soffice_exe = r"C:\Program Files\LibreOffice\program\soffice.exe"

    try:
        subprocess.run([
            soffice_exe,
            "--headless",
            "--convert-to", "docx",
            "--outdir", output_dir,
            input_path
        ], check=True)
    except subprocess.CalledProcessError as e:
        print(f"❌ LibreOffice conversion failed: {e}")
        return None
    except FileNotFoundError:
        print(f"❌ Cannot find LibreOffice executable at: {soffice_exe}")
        return None

    output_file = os.path.join(output_dir, os.path.splitext(os.path.basename(input_path))[0] + ".docx")
    if os.path.exists(output_file):
        print(f"✅ Converted: {output_file}")
        return output_file
    else:
        print(f"⚠ Conversion complete but output not found in {output_dir}")
        return None

docx_path = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\Anne Chute\Anne Chute Success-Blueprint-2016-3 Questions Dec 23.doc"
output_path = r"C:\Users\98adt\Downloads\doc_to_docx"

# Example usage
doc_to_docx_libreoffice(docx_path, output_path)

















# # Example usage
# remove_wdp_images(docx_path, output_path)



# from zipfile import ZipFile, ZIP_DEFLATED
# from lxml import etree
# from PIL import Image
# import pytesseract
# import io
# import cv2
# import numpy as np
# import os
# import shutil
# import tempfile
# from wand.image import Image as WandImage

# # Path to Tesseract executable
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# # Keywords to search for (case-insensitive)
# BLOCKED_WORDS = {"MARY", "ELIZABETH", "CAREER"}

# # Input and output DOCX
# docx_path = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\ANN DREW\Annie Drew Blueprint Follow-up Questions 2.docx"
# output_path = r"C:\Users\98adt\Downloads\doc_to_docx\pic.docx"

# # Namespaces
# NS = {
#     "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
#     "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
#     "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
#     "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
# }

# # Step 1: Extract DOCX to temp folder
# tmp_dir = tempfile.mkdtemp()
# with ZipFile(docx_path, 'r') as zip_ref:
#     zip_ref.extractall(tmp_dir)

# # Step 2: Parse document.xml
# doc_xml_path = os.path.join(tmp_dir, "word/document.xml")
# tree = etree.parse(doc_xml_path)
# root = tree.getroot()

# # Step 3: Map rId → element for removal
# rid_to_element = {}
# for drawing in root.findall(".//w:drawing", namespaces=NS):
#     blip = drawing.find(".//a:blip", namespaces=NS)
#     if blip is not None:
#         rId = blip.get(f"{{{NS['r']}}}embed")
#         if rId:
#             rid_to_element[rId] = drawing

# # Step 4: Parse relationships to find images
# rels_path = os.path.join(tmp_dir, "word/_rels/document.xml.rels")
# rels_tree = etree.parse(rels_path)
# rels_root = rels_tree.getroot()

# to_remove_rId = []
# to_remove_files = []

# for rel in rels_root.findall("Relationship", namespaces={"": "http://schemas.openxmlformats.org/package/2006/relationships"}):
#     rId = rel.get("Id")
#     target = rel.get("Target")
#     if "media/" in target:
#         img_path = os.path.join(tmp_dir, "word", target.replace("/", os.sep))
#         if os.path.exists(img_path):
#             try:
#                 # Convert WDP images using Wand
#                 if img_path.lower().endswith(".wdp"):
#                     tmp_png = os.path.join(tempfile.gettempdir(), os.path.basename(img_path) + ".png")
#                     with WandImage(filename=img_path) as img:
#                         img.format = 'png'
#                         img.save(filename=tmp_png)
#                     pil_img = Image.open(tmp_png)
#                 else:
#                     pil_img = Image.open(img_path)

#                 # OCR processing
#                 cv_img = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)
#                 gray = cv2.cvtColor(cv_img, cv2.COLOR_BGR2GRAY)
#                 _, thresh = cv2.threshold(gray, 150, 255, cv2.THRESH_BINARY)
#                 text = pytesseract.image_to_string(thresh)
#                 print(f"\n--- OCR result for {target} ---\n{text}")

#                 if any(word.upper() in text.upper() for word in BLOCKED_WORDS):
#                     print(f"⛔ Removing {target}")
#                     to_remove_rId.append(rId)
#                     to_remove_files.append(img_path)

#             except Exception as e:
#                 print(f"⚠️ Could not process {target}: {e}")

# # Step 5: Remove flagged images from XML
# for rId in to_remove_rId:
#     elem = rid_to_element.get(rId)
#     if elem is not None:
#         parent = elem.getparent()
#         parent.remove(elem)
#     for rel in rels_root.findall("Relationship", namespaces={"": "http://schemas.openxmlformats.org/package/2006/relationships"}):
#         if rel.get("Id") == rId:
#             rels_root.remove(rel)

# # Step 6: Save updated XMLs
# tree.write(doc_xml_path, xml_declaration=True, encoding="UTF-8", standalone="yes")
# rels_tree.write(rels_path, xml_declaration=True, encoding="UTF-8", standalone="yes")

# # Step 7: Delete image files
# for f in to_remove_files:
#     os.remove(f)

# # Step 8: Repackage into new DOCX
# with ZipFile(output_path, 'w', ZIP_DEFLATED) as zip_out:
#     for foldername, subfolders, filenames in os.walk(tmp_dir):
#         for filename in filenames:
#             file_path = os.path.join(foldername, filename)
#             archive_name = os.path.relpath(file_path, tmp_dir)
#             zip_out.write(file_path, archive_name)

# # Step 9: Cleanup temp folder
# shutil.rmtree(tmp_dir)

# print(f"\n✅ Done. Cleaned file saved at: {output_path}")






















# docx_path = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\ANN DREW\Annie Drew Blueprint Follow-up Questions 2.docx"
# output_path = r"C:\Users\98adt\Downloads\doc_to_docx\pic.docx"

# from docx import Document

# def remove_all_images(docx_path, output_path):
#     doc = Document(docx_path)
#     for shape in doc.inline_shapes:
#         # Remove the parent paragraph containing the image
#         p = shape._inline.getparent()
#         p.getparent().remove(p)
#     doc.save(output_path)

# # Example usage
# remove_all_images(docx_path, output_path)
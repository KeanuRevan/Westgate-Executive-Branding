# from PIL import Image
# from pytesseract import pytesseract

# # Defining paths to tesseract.exe
# # and the image we would be using
# path_to_tesseract = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
# image_path = r"C:\Users\98adt\OneDrive\Documents\Westgate-Executive-Branding\Picture1.png"
# # image_path = r"C:\Users\98adt\OneDrive\Documents\Westgate-Executive-Branding\text.png"

# # Opening the image & storing it in an image object
# img = Image.open(image_path)

# # Providing the tesseract executable
# # location to pytesseract library
# pytesseract.tesseract_cmd = path_to_tesseract

# # Passing the image object to image_to_string() function
# # This function will extract the text from the image
# text = pytesseract.image_to_string(img)

# # Displaying the extracted text
# print(text[:-1])






# import pytesseract
# from PIL import Image

# # If on Windows, set the tesseract path (adjust to where you installed it)
# # pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# path_to_tesseract = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
# image_path = r"C:\Users\98adt\OneDrive\Documents\Westgate-Executive-Branding\Picture1.png"
# # image_path = r"C:\Users\98adt\OneDrive\Documents\Westgate-Executive-Branding\text.png"

# # Open the image
# image = Image.open(image_path)

# # Extract text
# text = pytesseract.image_to_string(image)

# print("Extracted Text:")
# print(text)








# import cv2
# import pytesseract

# # Path to your Tesseract executable
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# image_path = r"C:\Users\98adt\OneDrive\Documents\Westgate-Executive-Branding\Picture1.png"
# # image_path = r"C:\Users\98adt\OneDrive\Documents\Westgate-Executive-Branding\text.png"

# # Read image
# img = cv2.imread(image_path)

# # Convert to grayscale
# gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

# # Apply thresholding
# _, thresh = cv2.threshold(gray, 150, 255, cv2.THRESH_BINARY)

# # OCR
# text = pytesseract.image_to_string(thresh)

# print(text)








import cv2
import pytesseract
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import os
import io
from PIL import Image
import numpy as np


# Path to your Tesseract executable
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# Keywords to search for (case-insensitive)
BLOCKED_WORDS = {"MARY", "ELIZABETH", "CAREER"}

# input_path = r"C:\Users\98adt\Downloads\SHERRY COMES JUNE 5, 2020\Sherry Blueprint Questions answered - Copy.docx"
docx_path = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\ANN DREW\Annie Drew Blueprint Follow-up Questions 2.docx"

# Input and output files
# docx_path = r"C:\Users\98adt\Downloads\SHERRY COMES JUNE 5, 2020\Sherry Blueprint Questions answered - Copy.docx"
output_path = r"C:\Users\98adt\Downloads\doc_to_docx\pic.docx"

# Load DOCX
doc = Document(docx_path)

# Track images to remove
to_remove = []

# Step 1: Loop through all relationships (images are stored here)
for rel in list(doc.part.rels.values()):
    if "image" in rel.target_ref:
        # Extract image data
        img_data = rel.target_part.blob

        # Load image into OpenCV
        pil_img = Image.open(io.BytesIO(img_data))
        cv_img = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)

        # Preprocess for OCR
        gray = cv2.cvtColor(cv_img, cv2.COLOR_BGR2GRAY)
        _, thresh = cv2.threshold(gray, 150, 255, cv2.THRESH_BINARY)

        # OCR
        text = pytesseract.image_to_string(thresh)
        text_upper = text.upper()

        print(f"\n--- OCR result ---\n{text}")

        # If blocked word found → mark image for removal
        if any(word in text_upper for word in BLOCKED_WORDS):
            # print("⛔ Removing image containing blocked word.")
            to_remove.append(rel.rId)

# # Step 2: Remove flagged images
# for rId in to_remove:
#     doc.part.drop_rel(rId)

# Step 3: Save new DOCX without flagged images
doc.save(output_path)

# print(f"\n✅ Done. Cleaned file saved at: {output_path}")

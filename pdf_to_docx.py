from pdf2docx import Converter
# Specify the file paths
pdf_file = r"C:\Users\98adt\Downloads\sherry_blueprint.pdf"
docx_file = r"C:\Users\98adt\Downloads\SHERRY COMES JUNE 5, 2020\file.docx"
# Create a Converter object
cv = Converter(pdf_file)
# Convert the PDF to DOCX
cv.convert(docx_file)
# Close the converter
cv.close()


    # input_path = r"C:\Users\98adt\Downloads\SHERRY COMES JUNE 5, 2020\Sherry Blueprint Questions answered - Copy.docx"
    # output_path = r"C:\Users\98adt\Downloads\doc_to_docx\output.docx"
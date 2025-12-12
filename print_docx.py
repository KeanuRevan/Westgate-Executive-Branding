import zipfile
from lxml import etree

# WordprocessingML namespace
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
}

def extract_text_from_xml(xml_content):
    tree = etree.fromstring(xml_content)
    texts = []

    # Recursive function to traverse elements
    def traverse(elem, path="root"):
        tag = etree.QName(elem.tag).localname
        text = "".join(elem.itertext()).strip()
        if text:
            texts.append(f"{path}/{tag}: {text}")
        for child in elem:
            traverse(child, path=f"{path}/{tag}")

    traverse(tree)
    return texts

def list_docx_elements(file_path):
    all_texts = []

    with zipfile.ZipFile(file_path) as docx:
        # Main document
        xml_content = docx.read("word/document.xml")
        all_texts += extract_text_from_xml(xml_content)

        # Headers
        headers = [name for name in docx.namelist() if "header" in name and name.endswith(".xml")]
        for header in headers:
            xml_content = docx.read(header)
            all_texts += extract_text_from_xml(xml_content)

        # Footers
        footers = [name for name in docx.namelist() if "footer" in name and name.endswith(".xml")]
        for footer in footers:
            xml_content = docx.read(footer)
            all_texts += extract_text_from_xml(xml_content)

    # Print all collected texts
    for item in all_texts:
        print(item)

if __name__ == "__main__":
    input_path = r"C:\Users\98adt\Downloads\SHERRY COMES JUNE 5, 2020\Sherry Blueprint Questions answered - Copy.docx"
    output_path = r"C:\Users\98adt\Downloads\doc_to_docx\output_redacted.docx"
    # list_docx_elements(input_path)
    list_docx_elements(output_path)
import olefile
import docx2txt
from docx import Document

file = r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\Chuck Smith Jr CEO Technology\Chuck SmithSuccessblueprint CS-2.doc"

# Open the .doc file
ole = olefile.OleFileIO(
    file
)

print(ole.listdir())

meta = ole.get_metadata()

# print('Author:', meta.author)
# print('Title:', meta.title)
print('Creation date:', meta.create_time)
print('Creation date:', meta.last_saved_time)

print(docx2txt.process(file))
# meta.dump()

# # Check if it contains metadata
# if ole.exists('SummaryInformation'):
#     meta = ole.get_metadata()
#     print("Title:", meta.title)
#     print("Author:", meta.author)
#     print("Last Saved By:", meta.last_saved_by)
#     print("Creation Date:", meta.create_time)
#     print("Last Modified Date:", meta.last_saved_time)
# else:
#     print("No metadata found.")


# if olefile.isOleFile(r"C:\Users\98adt\OneDrive\Documents\11.1 MEB CAREER ARTISAN - Copy\Chuck Smith Jr CEO Technology\Chuck SmithSuccessblueprint CS-2.doc"):
#     # open the file with OleFileIO
#     print("Hello File")
# else:
#     print('Not an OLE file')
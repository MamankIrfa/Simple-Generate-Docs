import os
from docx import Document
from docx.shared import Inches

def generate_image_list_docx(directory, output_file="name-output-file.docx"):
    doc = Document()
    # add some header
    doc.add_paragraph("Nama: -")
    doc.add_paragraph("NPM: -")
    doc.add_paragraph("Kelas: -")
    doc.add_paragraph("Mata Kuliah: -")
    
    for root, _, files in os.walk(directory):

        dir_name = os.path.basename(root)
        image_files = [f for f in files if f.lower().endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.svg'))]
        if image_files:
            doc.add_heading(f'{dir_name}', level=1)  
            image_files.sort()

            for image in image_files:
                image_path = os.path.join(root, image)                
                image_name = os.path.splitext(image)[0]

                doc.add_paragraph(image_name, style='ListBullet')

                try:
                    doc.add_picture(image_path, width=Inches(6))
                except Exception as e:
                    print(f"Could not add image {image_path}: {e}")
                
                doc.add_paragraph()
    
    doc.save(output_file)
    print(f"success.")

# add some dir folder image to generate
generate_image_list_docx(r"D:\dir1\dir2\name_your_folder")

# running the script, type this in the command line
# python generateDocs.py (or whatever your file name is)

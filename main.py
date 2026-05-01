from docxtpl import DocxTemplate
from docx2pdf import convert
import os
import subprocess

data_list = [
    {"Employee_Name": "Alice Smith", "Start_Date": "12/7/2025", "Branch_Id": "A101"},
    {"Employee_Name": "John Doe", "Start_Date": "12/7/2025", "Branch_Id": "A101"},
]

def generate_pdfs(template_path, data):
    for folder in ["Output", "Temp"]:
        if not os.path.exists(folder):
            os.makedirs(folder)

    template_abs = os.path.abspath(template_path)
    
    for entry in data:
        filename_base = list(entry.values())[0]
        print(f"Processing: {filename_base}...")
        
        temp_docx = None

        try:
            doc = DocxTemplate(template_abs)
            doc.render(entry)
            
            temp_docx = os.path.abspath(os.path.join("Temp", f"{filename_base}.docx"))
            final_pdf = os.path.abspath(os.path.join("Output", f"{filename_base}.pdf"))
            
            doc.save(temp_docx)
            convert(temp_docx, final_pdf, keep_active=True)
            
            print(f"Success: {filename_base}.pdf")
            
        except Exception as e:
            print(f"Failed {filename_base}: {e}")
            
        finally:
            if temp_docx and os.path.exists(temp_docx):
                os.remove(temp_docx)
                
    subprocess.Popen(f'explorer "{os.path.abspath("Output")}"')

if __name__ == "__main__":
    generate_pdfs("test.docx", data_list)
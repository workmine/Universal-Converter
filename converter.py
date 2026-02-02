import os
import fitz  # PyMuPDF
from PIL import Image
import pandas as pd
from pypdf import PdfReader, PdfWriter
from docx2pdf import convert
from pdf2docx import Converter
from docx import Document
from docx.shared import Inches
import pythoncom
import comtypes.client  # For PowerPoint -> PDF
from pptx import Presentation  # For PowerPoint -> Word

# --- HELPER: ADJUST FILE SIZE ---
def adjust_file_size(file_path, size_mode):
    """
    Modifies the file based on size_mode: 'compress', 'add_1mb', 'add_5mb', or 'none'.
    """
    if size_mode == 'none':
        return

    # 1. COMPRESS (Images Only)
    if size_mode == 'compress':
        try:
            ext = os.path.splitext(file_path)[1].lower()
            if ext in ['.jpg', '.jpeg', '.png', '.webp']:
                with Image.open(file_path) as img:
                    if ext in ['.jpg', '.jpeg']:
                        img.save(file_path, quality=30, optimize=True)
                    elif ext == '.png':
                        img.save(file_path, compress_level=9)
        except Exception as e:
            print(f"Compression failed: {e}")

    # 2. INCREASE SIZE (Add Padding)
    elif size_mode.startswith('add_'):
        try:
            mb = int(size_mode.split('_')[1].replace('mb', ''))
            bytes_to_add = mb * 1024 * 1024
            with open(file_path, "ab") as f:
                f.write(b'\0' * bytes_to_add)
        except Exception as e:
            print(f"Padding failed: {e}")

# --- 1. ADD PASSWORD TO PDF ---
def add_password_to_pdf(file_path, output_folder, password):
    try:
        filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]
        new_filename = f"{filename_no_ext}_protected.pdf"
        
        # Use Absolute Paths
        new_file_path = os.path.join(output_folder, new_filename)
        abs_new_path = os.path.abspath(new_file_path)

        reader = PdfReader(file_path)
        writer = PdfWriter()

        # Copy pages
        for page in reader.pages:
            writer.add_page(page)

        # Encrypt
        writer.encrypt(password)

        # Write file
        with open(abs_new_path, "wb") as f:
            writer.write(f)

        if os.path.exists(abs_new_path):
            return new_filename
        return None

    except Exception as e:
        print(f"Error adding password: {e}")
        return None

# --- 2. POWERPOINT CONVERTER ---
def convert_pptx(file_path, output_folder, target_format, size_mode='none'):
    try:
        filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]
        
        # A. PPTX -> PDF (Using Windows COM)
        if target_format.lower() == 'pdf':
            pythoncom.CoInitialize()
            new_filename = f"{filename_no_ext}.pdf"
            new_file_path = os.path.join(output_folder, new_filename)
            
            # COM requires absolute paths
            abs_input = os.path.abspath(file_path)
            abs_output = os.path.abspath(new_file_path)

            powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
            powerpoint.Visible = 1
            
            deck = powerpoint.Presentations.Open(abs_input)
            deck.SaveAs(abs_output, 32) # 32 = ppSaveAsPDF
            deck.Close()
            powerpoint.Quit()
            
            adjust_file_size(abs_output, size_mode)
            return new_filename

        # B. PPTX -> Word (Extract Text)
        elif target_format.lower() == 'docx':
            new_filename = f"{filename_no_ext}.docx"
            new_file_path = os.path.join(output_folder, new_filename)
            
            prs = Presentation(file_path)
            doc = Document()
            doc.add_heading(filename_no_ext, 0)

            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text = shape.text
                        if text.strip():
                            doc.add_paragraph(text)
            
            doc.save(new_file_path)
            adjust_file_size(new_file_path, size_mode)
            return new_filename

    except Exception as e:
        print(f"Error converting PPTX: {e}")
        return None

# --- 3. WORD CONVERTER ---
def convert_word(file_path, output_folder, target_format, size_mode='none'):
    try:
        pythoncom.CoInitialize()
        filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]
        
        # Prepare PDF path (Word usually needs to convert to PDF first)
        pdf_filename = f"{filename_no_ext}.pdf"
        pdf_path = os.path.join(output_folder, pdf_filename)
        
        # Force Absolute Paths
        abs_input = os.path.abspath(file_path)
        abs_output_pdf = os.path.abspath(pdf_path)

        # Convert Word to PDF
        convert(abs_input, abs_output_pdf)
        
        # If user wanted PDF, we are done
        if target_format.lower() == 'pdf':
            adjust_file_size(abs_output_pdf, size_mode)
            return pdf_filename

        # If user wanted Image, convert that PDF to Image
        if target_format.lower() in ['png', 'jpg', 'jpeg']:
            return convert_pdf(abs_output_pdf, output_folder, target_format, size_mode)

    except Exception as e:
        print(f"Error converting Word: {e}")
        return None

# --- 4. IMAGE CONVERTER ---
def convert_image(file_path, output_folder, target_format, size_mode='none'):
    try:
        # Image -> Word
        if target_format.lower() == 'docx':
            doc = Document()
            doc.add_picture(file_path, width=Inches(6.0))
            
            filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]
            new_filename = f"{filename_no_ext}.docx"
            new_file_path = os.path.join(output_folder, new_filename)
            
            doc.save(new_file_path)
            adjust_file_size(new_file_path, size_mode)
            return new_filename

        # Image -> Image/PDF
        with Image.open(file_path) as img:
            filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]
            new_filename = f"{filename_no_ext}.{target_format.lower()}"
            new_file_path = os.path.join(output_folder, new_filename)
            
            if target_format.lower() == 'pdf':
                img = img.convert('RGB')
            
            img.save(new_file_path, target_format.upper())
            adjust_file_size(new_file_path, size_mode)
            return new_filename
    except Exception as e:
        print(f"Error converting image: {e}")
        return None

# --- 5. CSV CONVERTER ---
def convert_csv(file_path, output_folder, target_format, size_mode='none'):
    try:
        df = pd.read_csv(file_path)
        filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]
        new_filename = f"{filename_no_ext}.{target_format.lower()}"
        new_file_path = os.path.join(output_folder, new_filename)
        
        if target_format == 'json':
            df.to_json(new_file_path, orient='records', indent=4)
        elif target_format == 'xlsx':
            df.to_excel(new_file_path, index=False)
            
        adjust_file_size(new_file_path, size_mode)
        return new_filename
    except Exception as e:
        print(f"Error converting CSV: {e}")
        return None

# --- 6. PDF CONVERTER ---
def convert_pdf(file_path, output_folder, target_format, size_mode='none'):
    try:
        filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]
        new_filename = f"{filename_no_ext}.{target_format.lower()}"
        new_file_path = os.path.join(output_folder, new_filename)

        if target_format.lower() == 'docx':
            cv = Converter(file_path)
            cv.convert(new_file_path, start=0, end=None)
            cv.close()
        elif target_format.lower() in ['png', 'jpg', 'jpeg']:
            doc = fitz.open(file_path)
            page = doc.load_page(0) 
            pix = page.get_pixmap()
            pix.save(new_file_path)
        elif target_format.lower() == 'txt':
            reader = PdfReader(file_path)
            text = "\n\n".join([page.extract_text() for page in reader.pages])
            with open(new_file_path, 'w', encoding='utf-8') as f:
                f.write(text)
        
        adjust_file_size(new_file_path, size_mode)
        return new_filename
    except Exception as e:
        print(f"Error converting PDF: {e}")
        return None
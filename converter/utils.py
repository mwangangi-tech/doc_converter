import os
from pdf2docx import Converter
from docx import Document as DocxDocument
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import parse_xml
from PIL import Image, ImageEnhance, ImageFilter, ImageOps
import io
from pdf2image import convert_from_path
import tempfile
import subprocess
import sys
import pytesseract
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4, landscape
from reportlab.lib.utils import ImageReader
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image as ReportLabImage, PageBreak
from reportlab.lib.units import inch
import img2pdf
import numpy as np
import cv2
from datetime import datetime

# Only import Windows-specific modules on Windows
if sys.platform == "win32":
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        pass  # These modules are only available on Windows

def preprocess_image(image_path, quality='standard'):
    """
    Preprocess image to improve quality for OCR and display
    """
    try:
        img = Image.open(image_path)
        
        # Convert to RGB if necessary
        if img.mode != 'RGB':
            img = img.convert('RGB')
        
        # Enhance contrast
        enhancer = ImageEnhance.Contrast(img)
        if quality == 'premium':
            img = enhancer.enhance(2.0)
        elif quality == 'enhanced':
            img = enhancer.enhance(1.5)
        else:  # standard
            img = enhancer.enhance(1.2)
        
        # Enhance sharpness
        enhancer = ImageEnhance.Sharpness(img)
        if quality == 'premium':
            img = enhancer.enhance(2.0)
        elif quality == 'enhanced':
            img = enhancer.enhance(1.5)
        else:  # standard
            img = enhancer.enhance(1.2)
        
        # Remove noise
        if quality == 'premium':
            img = img.filter(ImageFilter.MedianFilter(3))
        
        # Auto-orient based on EXIF data
        img = ImageOps.exif_transpose(img)
        
        return img
    except Exception as e:
        print(f"Image preprocessing failed: {e}")
        return Image.open(image_path)

def detect_edges_and_deskew(image_path):
    """
    Detect edges and deskew image for better document alignment
    """
    try:
        # Read image using OpenCV
        img = cv2.imread(image_path)
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        
        # Apply Gaussian blur
        blur = cv2.GaussianBlur(gray, (5, 5), 0)
        
        # Detect edges
        edges = cv2.Canny(blur, 50, 150, apertureSize=3)
        
        # Detect lines
        lines = cv2.HoughLinesP(edges, 1, np.pi/180, 100, minLineLength=100, maxLineGap=10)
        
        if lines is not None:
            # Calculate angles of lines
            angles = []
            for line in lines:
                x1, y1, x2, y2 = line[0]
                angle = np.degrees(np.arctan2(y2 - y1, x2 - x1))
                angles.append(angle)
            
            # Find median angle for deskewing
            median_angle = np.median(angles)
            
            # Rotate image to deskew
            (h, w) = img.shape[:2]
            center = (w // 2, h // 2)
            M = cv2.getRotationMatrix2D(center, median_angle, 1.0)
            rotated = cv2.warpAffine(img, M, (w, h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_REPLICATE)
            
            # Save the deskewed image
            cv2.imwrite(image_path, rotated)
            return True
        return False
    except Exception as e:
        print(f"Edge detection and deskewing failed: {e}")
        return False

def convert_to_pdf(source_path, target_path, preserve_stamps=True, ocr_enabled=False, is_image=False, quality='standard'):
    """
    Convert document or image to professional PDF
    """
    try:
        if is_image:
            # Preprocess image
            img = preprocess_image(source_path, quality)
            temp_img_path = tempfile.NamedTemporaryFile(suffix='.jpg', delete=False).name
            img.save(temp_img_path, 'JPEG', quality=95)
            
            if ocr_enabled:
                # Create searchable PDF with professional layout
                create_professional_pdf(temp_img_path, target_path, ocr_enabled, quality)
            else:
                # Create high-quality image PDF
                create_image_pdf(temp_img_path, target_path, quality)
                
            # Clean up
            os.unlink(temp_img_path)
        else:
            # Handle document to PDF conversion
            ext = os.path.splitext(source_path)[1].lower()
            
            if ext == '.docx':
                if has_libreoffice():
                    convert_with_libreoffice(source_path, target_path, 'pdf')
                else:
                    convert_docx_to_pdf_python(source_path, target_path, preserve_stamps)
            elif ext == '.pdf':
                import shutil
                shutil.copy2(source_path, target_path)
            else:
                if has_libreoffice():
                    convert_with_libreoffice(source_path, target_path, 'pdf')
                else:
                    # Basic fallback
                    c = canvas.Canvas(target_path, pagesize=letter)
                    c.drawString(100, 750, f"Converted from {ext} - basic conversion")
                    c.save()
                    
        return True
    except Exception as e:
        print(f"Error converting to PDF: {e}")
        return False

def convert_to_docx(source_path, target_path, preserve_stamps=True, ocr_enabled=False, is_image=False, quality='standard'):
    """
    Convert document or image to professional DOCX
    """
    try:
        if is_image:
            # Preprocess image
            img = preprocess_image(source_path, quality)
            temp_img_path = tempfile.NamedTemporaryFile(suffix='.jpg', delete=False).name
            img.save(temp_img_path, 'JPEG', quality=95)
            
            # Create professional DOCX
            create_professional_docx(temp_img_path, target_path, ocr_enabled, quality)
            
            # Clean up
            os.unlink(temp_img_path)
        else:
            # Handle document to DOCX conversion
            ext = os.path.splitext(source_path)[1].lower()
            
            if ext == '.pdf':
                cv = Converter(source_path)
                cv.convert(target_path)
                cv.close()
                
                if preserve_stamps:
                    add_images_to_docx(source_path, target_path)
            elif ext == '.docx':
                import shutil
                shutil.copy2(source_path, target_path)
            else:
                if has_libreoffice():
                    convert_with_libreoffice(source_path, target_path, 'docx')
                else:
                    doc = DocxDocument()
                    doc.add_paragraph(f"Converted from {ext} - basic conversion")
                    doc.save(target_path)
                    
        return True
    except Exception as e:
        print(f"Error converting to DOCX: {e}")
        return False

def create_professional_pdf(image_path, target_path, ocr_enabled=False, quality='standard'):
    """
    Create a professional PDF with proper layout and formatting
    """
    try:
        # Create PDF document
        doc = SimpleDocTemplate(target_path, pagesize=A4,
                               rightMargin=72, leftMargin=72,
                               topMargin=72, bottomMargin=72)
        
        # Story to hold elements
        story = []
        
        # Define styles
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle(
            'CustomTitle',
            parent=styles['Heading1'],
            fontSize=16,
            spaceAfter=30,
            alignment=1  # Center
        )
        
        # Add title
        title = Paragraph("Converted Document", title_style)
        story.append(title)
        
        # Add image
        img = ReportLabImage(image_path, width=6*inch, height=8*inch)
        img.hAlign = 'CENTER'
        story.append(img)
        story.append(Spacer(1, 0.2*inch))
        
        # Add OCR text if enabled
        if ocr_enabled:
            try:
                text = extract_text_from_image(image_path)
                if text.strip():
                    # Add subtitle
                    subtitle_style = ParagraphStyle(
                        'CustomSubtitle',
                        parent=styles['Heading2'],
                        fontSize=12,
                        spaceAfter=12,
                        alignment=0  # Left
                    )
                    subtitle = Paragraph("Extracted Text:", subtitle_style)
                    story.append(subtitle)
                    
                    # Add text
                    text_style = ParagraphStyle(
                        'CustomText',
                        parent=styles['BodyText'],
                        fontSize=10,
                        spaceAfter=6,
                        alignment=0  # Left
                    )
                    
                    # Split text into paragraphs
                    paragraphs = text.split('\n\n')
                    for para in paragraphs:
                        if para.strip():
                            story.append(Paragraph(para.strip(), text_style))
                            story.append(Spacer(1, 0.1*inch))
            except Exception as e:
                print(f"OCR text addition failed: {e}")
        
        # Add footer with timestamp
        footer_style = ParagraphStyle(
            'Footer',
            parent=styles['BodyText'],
            fontSize=8,
            textColor=RGBColor(128, 128, 128),
            alignment=1  # Center
        )
        footer_text = f"Converted on {datetime.now().strftime('%Y-%m-%d %H:%M')} using Document Converter"
        story.append(Spacer(1, 0.5*inch))
        story.append(Paragraph(footer_text, footer_style))
        
        # Build PDF
        doc.build(story)
        return True
    except Exception as e:
        print(f"Error creating professional PDF: {e}")
        # Fallback to simple image to PDF conversion
        with open(target_path, "wb") as f:
            f.write(img2pdf.convert(image_path))
        return False

def create_image_pdf(image_path, target_path, quality='standard'):
    """
    Create a high-quality image PDF
    """
    try:
        # Open and process image
        img = Image.open(image_path)
        
        # Convert to RGB if necessary
        if img.mode != 'RGB':
            img = img.convert('RGB')
        
        # Create PDF with proper dimensions
        if quality == 'premium':
            img.save(target_path, "PDF", resolution=300, quality=95)
        elif quality == 'enhanced':
            img.save(target_path, "PDF", resolution=200, quality=90)
        else:
            img.save(target_path, "PDF", resolution=150, quality=85)
            
        return True
    except Exception as e:
        print(f"Error creating image PDF: {e}")
        # Fallback to img2pdf
        with open(target_path, "wb") as f:
            f.write(img2pdf.convert(image_path))
        return False

def create_professional_docx(image_path, target_path, ocr_enabled=False, quality='standard'):
    """
    Create a professional DOCX with proper layout and formatting
    """
    try:
        # Create document
        doc = DocxDocument()
        
        # Add title
        title = doc.add_heading('Converted Document', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add some space
        doc.add_paragraph()
        
        # Add image
        paragraph = doc.add_paragraph()
        run = paragraph.add_run()
        
        # Calculate image size to fit page
        img = Image.open(image_path)
        width, height = img.size
        
        # Resize if too large
        max_width = 6  # inches
        if width > height:  # Landscape
            width_inches = min(max_width, width / 100)
            height_inches = height / width * width_inches
        else:  # Portrait
            height_inches = min(max_width * 1.414, height / 100)  # A4 ratio
            width_inches = width / height * height_inches
        
        run.add_picture(image_path, width=Inches(width_inches))
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add some space
        doc.add_paragraph()
        
        # Add OCR text if enabled
        if ocr_enabled:
            try:
                text = extract_text_from_image(image_path)
                if text.strip():
                    # Add subtitle
                    subtitle = doc.add_heading('Extracted Text', level=1)
                    
                    # Add text
                    for paragraph_text in text.split('\n\n'):
                        if paragraph_text.strip():
                            p = doc.add_paragraph(paragraph_text.strip())
                            p.style = 'BodyText'
                    
                    # Add note
                    note = doc.add_paragraph('Note: This text was extracted using OCR and may contain errors.')
                    note.italic = True
            except Exception as e:
                print(f"OCR text addition failed: {e}")
        
        # Add footer with conversion info
        section = doc.sections[0]
        footer = section.footer
        footer_para = footer.paragraphs[0]
        footer_para.text = f"Converted on {datetime.now().strftime('%Y-%m-%d %H:%M')} using Document Converter"
        footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Save document
        doc.save(target_path)
        return True
    except Exception as e:
        print(f"Error creating professional DOCX: {e}")
        # Fallback to simple image insertion
        doc = DocxDocument()
        doc.add_paragraph("Converted Document")
        doc.add_picture(image_path, width=Inches(6))
        doc.save(target_path)
        return False

def extract_text_from_image(source_path):
    """
    Extract text from image using OCR with improved accuracy
    """
    try:
        # Preprocess image for better OCR results
        img = preprocess_image(source_path, 'premium')  # Always use premium for OCR
        
        # Use pytesseract to extract text with improved configuration
        custom_config = r'--oem 3 --psm 6 -c preserve_interword_spaces=1'
        text = pytesseract.image_to_string(img, config=custom_config)
        
        return text
    except Exception as e:
        print(f"OCR extraction failed: {e}")
        return ""

def convert_docx_to_pdf_python(source_path, target_path, preserve_stamps=True):
    """
    Python-based DOCX to PDF conversion
    """
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.utils import ImageReader
    
    doc = DocxDocument(source_path)
    c = canvas.Canvas(target_path, pagesize=letter)
    width, height = letter
    
    # Simple text extraction
    y_position = height - 50
    for paragraph in doc.paragraphs:
        if y_position < 50:
            c.showPage()
            y_position = height - 50
        c.drawString(50, y_position, paragraph.text)
        y_position -= 20
    
    # Handle images if preserve_stamps is True
    if preserve_stamps:
        for rel in doc.part.rels.values():
            if "image" in rel.target_ref:
                try:
                    img_data = rel.target_part.blob
                    img = Image.open(io.BytesIO(img_data))
                    img_reader = ImageReader(img)
                    
                    # Place image in PDF
                    c.drawImage(img_reader, 50, y_position-100, width=100, height=100)
                    y_position -= 120
                except Exception as e:
                    print(f"Error adding image to PDF: {e}")
    
    c.save()

def add_images_to_docx(pdf_path, docx_path):
    """
    Extract images from PDF and add to DOCX
    """
    try:
        # Convert PDF to images
        images = convert_from_path(pdf_path)
        
        # Open the document
        doc = DocxDocument(docx_path)
        
        # Add each image to the document
        for img in images:
            # Save image to temporary file
            with tempfile.NamedTemporaryFile(delete=False, suffix='.png') as tmp:
                img.save(tmp.name, 'PNG')
                # Add image to document
                doc.add_picture(tmp.name, width=Inches(6))
                os.unlink(tmp.name)
        
        doc.save(docx_path)
    except Exception as e:
        print(f"Error adding images to DOCX: {e}")

def has_libreoffice():
    """
    Check if LibreOffice is available on the system
    """
    try:
        subprocess.run(['libreoffice', '--version'], 
                      capture_output=True, check=True)
        return True
    except (subprocess.CalledProcessError, FileNotFoundError):
        return False

def convert_with_libreoffice(source_path, target_path, format_type):
    """
    Use LibreOffice for conversion
    """
    try:
        if format_type == 'pdf':
            cmd = ['libreoffice', '--headless', '--convert-to', 'pdf', 
                  '--outdir', os.path.dirname(target_path), source_path]
        else:  # docx
            cmd = ['libreoffice', '--headless', '--convert-to', 'docx',
                  '--outdir', os.path.dirname(target_path), source_path]
        
        subprocess.run(cmd, check=True, capture_output=True)
        
        # LibreOffice creates file with same name but different extension
        source_name = os.path.splitext(os.path.basename(source_path))[0]
        expected_path = os.path.join(os.path.dirname(target_path), 
                                   f"{source_name}.{format_type}")
        
        if os.path.exists(expected_path) and expected_path != target_path:
            os.rename(expected_path, target_path)
            
        return True
    except subprocess.CalledProcessError as e:
        print(f"LibreOffice conversion failed: {e}")
        return False
import os
import io
import zipfile
import tempfile
import shutil
import math
from datetime import datetime
from flask import Flask, render_template, request, send_file, jsonify, redirect, url_for, flash, session
from werkzeug.utils import secure_filename
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from PIL import Image
import PyPDF2
from docx import Document

app = Flask(__name__)
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'dev-secret-key-change-in-production')
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size
app.config['UPLOAD_FOLDER'] = tempfile.gettempdir()
app.config['ALLOWED_EXTENSIONS'] = {
    'txt', 'pdf', 'png', 'jpg', 'jpeg', 'gif', 'docx', 'webp'
}

# Initialize conversion functions
def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']

def get_file_extension(filename):
    return os.path.splitext(filename)[1].lower().replace('.', '')

# ==================== CORE CONVERSION FUNCTIONS ====================

# 1. DOCX → PDF (Using ReportLab)
def docx_to_pdf(docx_path, pdf_path):
    """Convert DOCX to PDF"""
    try:
        doc = Document(docx_path)
        doc_template = SimpleDocTemplate(pdf_path, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []
        
        # Custom style for better formatting
        custom_style = ParagraphStyle(
            'Custom',
            parent=styles['Normal'],
            fontSize=12,
            leading=14,
            alignment=TA_LEFT,
            spaceAfter=6
        )
        
        for para in doc.paragraphs:
            if para.text.strip():
                text = para.text.replace('\n', '<br/>')
                p = Paragraph(text, custom_style)
                story.append(p)
                story.append(Spacer(1, 0.1*inch))
        
        if story:
            doc_template.build(story)
        else:
            # If no text found, create empty PDF with message
            c = canvas.Canvas(pdf_path, pagesize=letter)
            c.drawString(100, 700, "Document converted successfully")
            c.drawString(100, 680, "(No text content found in original document)")
            c.save()
        
        return pdf_path
    except Exception as e:
        raise Exception(f"DOCX to PDF conversion failed: {str(e)}")

# 2. DOCX → TXT (Using python-docx)
def docx_to_txt(docx_path, txt_path):
    """Convert DOCX to plain text"""
    try:
        doc = Document(docx_path)
        with open(txt_path, 'w', encoding='utf-8') as f:
            for para in doc.paragraphs:
                if para.text.strip():
                    f.write(para.text + '\n\n')
        return txt_path
    except Exception as e:
        raise Exception(f"DOCX to TXT conversion failed: {str(e)}")

# 3. TXT → PDF (Using ReportLab)
def txt_to_pdf(txt_path, pdf_path):
    """Convert text file to PDF"""
    try:
        # Read text file
        with open(txt_path, 'r', encoding='utf-8') as f:
            text_content = f.read()
        
        # Create PDF
        doc = SimpleDocTemplate(pdf_path, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []
        
        # Custom style
        custom_style = ParagraphStyle(
            'Custom',
            parent=styles['Normal'],
            fontSize=12,
            leading=14,
            alignment=TA_LEFT,
            spaceAfter=6
        )
        
        # Split text into paragraphs
        paragraphs = text_content.split('\n')
        for para_text in paragraphs:
            if para_text.strip():
                # Replace multiple spaces and tabs
                clean_text = ' '.join(para_text.split())
                p = Paragraph(clean_text, custom_style)
                story.append(p)
                story.append(Spacer(1, 0.1*inch))
        
        if story:
            doc.build(story)
        else:
            # Empty text file
            c = canvas.Canvas(pdf_path, pagesize=letter)
            c.drawString(100, 700, "Empty text file converted to PDF")
            c.save()
        
        return pdf_path
    except Exception as e:
        raise Exception(f"TXT to PDF conversion failed: {str(e)}")

# 4. TXT → DOCX (Using python-docx)
def txt_to_docx(txt_path, docx_path):
    """Convert text file to DOCX"""
    try:
        doc = Document()
        
        with open(txt_path, 'r', encoding='utf-8') as f:
            lines = f.readlines()
        
        for line in lines:
            if line.strip():  # Skip empty lines
                doc.add_paragraph(line.strip())
        
        doc.save(docx_path)
        return docx_path
    except Exception as e:
        raise Exception(f"TXT to DOCX conversion failed: {str(e)}")

# 5. PDF → DOCX (text only - Using PyPDF2)
def pdf_to_docx(pdf_path, docx_path):
    """Extract text from PDF and save as DOCX"""
    try:
        doc = Document()
        
        with open(pdf_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            
            for page_num in range(len(pdf_reader.pages)):
                page = pdf_reader.pages[page_num]
                text = page.extract_text()
                
                if text.strip():
                    # Add page separator
                    if page_num > 0:
                        doc.add_paragraph("\n" + "="*50 + "\n")
                    
                    # Add extracted text
                    paragraphs = text.split('\n')
                    for para in paragraphs:
                        if para.strip():
                            doc.add_paragraph(para.strip())
        
        # If no text extracted, add a message
        if len(doc.paragraphs) == 0:
            doc.add_paragraph("No text could be extracted from the PDF.")
        
        doc.save(docx_path)
        return docx_path
    except Exception as e:
        raise Exception(f"PDF to DOCX conversion failed: {str(e)}")

# 6. PDF → TXT (Using PyPDF2)
def pdf_to_txt(pdf_path, txt_path):
    """Extract text from PDF"""
    try:
        with open(pdf_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            all_text = []
            
            for page_num in range(len(pdf_reader.pages)):
                page = pdf_reader.pages[page_num]
                text = page.extract_text()
                
                if text.strip():
                    all_text.append(f"--- Page {page_num + 1} ---")
                    all_text.append(text.strip())
                    all_text.append("")  # Empty line between pages
            
        with open(txt_path, 'w', encoding='utf-8') as f:
            f.write('\n'.join(all_text))
        
        return txt_path
    except Exception as e:
        raise Exception(f"PDF to TXT conversion failed: {str(e)}")

# 7. PDF → Images (Using PyPDF2 + Pillow)
def pdf_to_images(pdf_path, output_folder, fmt='png'):
    """Convert PDF pages to images"""
    try:
        # Create output directory
        os.makedirs(output_folder, exist_ok=True)
        
        with open(pdf_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            image_paths = []
            
            for page_num in range(len(pdf_reader.pages)):
                # For PyPDF2, we need to create a simple image representation
                # Since we can't render PDF directly, we'll create a text-based image
                page = pdf_reader.pages[page_num]
                text = page.extract_text()
                
                if not text.strip():
                    text = f"Page {page_num + 1}\n(No text content)"
                
                # Create image with text
                img = Image.new('RGB', (800, 1000), color='white')
                
                # We'll use PIL's ImageDraw to draw text
                from PIL import ImageDraw, ImageFont
                draw = ImageDraw.Draw(img)
                
                # Try to use default font
                try:
                    font = ImageFont.load_default()
                except:
                    font = None
                
                # Split text into lines
                lines = text.split('\n')
                y_position = 50
                
                for line in lines[:40]:  # Limit to 40 lines
                    if y_position < 950:
                        draw.text((50, y_position), line[:100], fill='black', font=font)
                        y_position += 25
                
                # Add page info
                draw.text((50, 970), f"Page {page_num + 1}", fill='gray', font=font)
                
                # Save image
                output_path = os.path.join(output_folder, f'page_{page_num+1:03d}.{fmt}')
                if fmt.lower() == 'jpg':
                    img.save(output_path, 'JPEG', quality=90)
                else:
                    img.save(output_path, 'PNG')
                
                image_paths.append(output_path)
        
        return image_paths
    except Exception as e:
        raise Exception(f"PDF to Images conversion failed: {str(e)}")

# 8. Images → PDF (Using Pillow)
def images_to_pdf(image_paths, pdf_path):
    """Convert images to PDF"""
    try:
        # Convert first image
        first_image = Image.open(image_paths[0])
        
        # Convert RGBA to RGB if needed
        if first_image.mode == 'RGBA':
            rgb_image = Image.new('RGB', first_image.size, (255, 255, 255))
            rgb_image.paste(first_image, mask=first_image.split()[3])
            first_image = rgb_image
        
        # Save first image as PDF
        first_image.save(pdf_path, "PDF", resolution=100.0, save_all=True)
        
        # If multiple images, reopen and append
        if len(image_paths) > 1:
            from PIL import PdfWriter
            
            # Create a PDF writer
            writer = PdfWriter()
            
            # Open the PDF we just created
            writer.append(pdf_path)
            
            # Append remaining images
            for img_path in image_paths[1:]:
                img = Image.open(img_path)
                if img.mode == 'RGBA':
                    rgb_img = Image.new('RGB', img.size, (255, 255, 255))
                    rgb_img.paste(img, mask=img.split()[3])
                    img = rgb_img
                
                # Save image to temporary PDF
                temp_pdf = io.BytesIO()
                img.save(temp_pdf, "PDF", resolution=100.0)
                temp_pdf.seek(0)
                
                # Append to writer
                writer.append(temp_pdf)
            
            # Save final PDF
            writer.write(pdf_path)
            writer.close()
        
        return pdf_path
    except Exception as e:
        raise Exception(f"Images to PDF conversion failed: {str(e)}")

# 9. JPG ↔ PNG Conversion (Using Pillow)
def convert_image_format(input_path, output_path, output_format):
    """Convert between image formats"""
    try:
        img = Image.open(input_path)
        
        if output_format.lower() in ('jpg', 'jpeg'):
            # Convert RGBA to RGB for JPEG
            if img.mode in ('RGBA', 'LA'):
                rgb_img = Image.new('RGB', img.size, (255, 255, 255))
                if img.mode == 'RGBA':
                    rgb_img.paste(img, mask=img.split()[3])
                else:
                    rgb_img.paste(img, mask=img.split()[-1])
                img = rgb_img
            
            img.save(output_path, 'JPEG', quality=90, optimize=True)
        
        elif output_format.lower() == 'png':
            img.save(output_path, 'PNG', optimize=True)
        
        else:
            # Default to original format
            img.save(output_path)
        
        return output_path
    except Exception as e:
        raise Exception(f"Image format conversion failed: {str(e)}")

# 10. JPG/PNG → WEBP (Using Pillow)
def to_webp(input_path, output_path):
    """Convert image to WEBP format"""
    try:
        img = Image.open(input_path)
        img.save(output_path, 'WEBP', quality=85)
        return output_path
    except Exception as e:
        raise Exception(f"To WEBP conversion failed: {str(e)}")

# 11. WEBP → JPG/PNG (Using Pillow)
def webp_to_image(input_path, output_path, output_format):
    """Convert WEBP to other image formats"""
    try:
        img = Image.open(input_path)
        
        if output_format.lower() in ('jpg', 'jpeg'):
            # Convert to RGB if needed
            if img.mode in ('RGBA', 'LA'):
                rgb_img = Image.new('RGB', img.size, (255, 255, 255))
                if img.mode == 'RGBA':
                    rgb_img.paste(img, mask=img.split()[3])
                else:
                    rgb_img.paste(img, mask=img.split()[-1])
                img = rgb_img
            
            img.save(output_path, 'JPEG', quality=90)
        
        elif output_format.lower() == 'png':
            img.save(output_path, 'PNG')
        
        else:
            raise ValueError(f"Unsupported output format: {output_format}")
        
        return output_path
    except Exception as e:
        raise Exception(f"WEBP conversion failed: {str(e)}")

# 12. Multiple Images → ZIP
def images_to_zip(image_files, temp_dir, zip_path):
    """Package multiple images into a ZIP file"""
    try:
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for i, image_file in enumerate(image_files):
                filename = secure_filename(image_file.filename)
                temp_path = os.path.join(temp_dir, filename)
                image_file.save(temp_path)
                zipf.write(temp_path, f"image_{i+1:03d}{os.path.splitext(filename)[1]}")
        
        return zip_path
    except Exception as e:
        raise Exception(f"Images to ZIP conversion failed: {str(e)}")

# 13. Multiple PDFs → ZIP
def pdfs_to_zip(pdf_files, temp_dir, zip_path):
    """Package multiple PDFs into a ZIP file"""
    try:
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for i, pdf_file in enumerate(pdf_files):
                filename = secure_filename(pdf_file.filename)
                temp_path = os.path.join(temp_dir, filename)
                pdf_file.save(temp_path)
                zipf.write(temp_path, f"document_{i+1:03d}{os.path.splitext(filename)[1]}")
        
        return zip_path
    except Exception as e:
        raise Exception(f"PDFs to ZIP conversion failed: {str(e)}")

# 14. Merge multiple PDFs (Using PyPDF2)
def merge_pdfs(pdf_files, temp_dir, output_path):
    """Merge multiple PDFs into one"""
    try:
        merger = PyPDF2.PdfMerger()
        
        for pdf_file in pdf_files:
            temp_path = os.path.join(temp_dir, secure_filename(pdf_file.filename))
            pdf_file.save(temp_path)
            merger.append(temp_path)
        
        merger.write(output_path)
        merger.close()
        
        return output_path
    except Exception as e:
        raise Exception(f"PDF merge failed: {str(e)}")

# 15. Split PDF by pages (Using PyPDF2)
def split_pdf(pdf_path, output_folder):
    """Split PDF into individual pages"""
    try:
        with open(pdf_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            output_paths = []
            
            for i in range(len(pdf_reader.pages)):
                writer = PyPDF2.PdfWriter()
                writer.add_page(pdf_reader.pages[i])
                
                output_path = os.path.join(output_folder, f'page_{i+1:03d}.pdf')
                with open(output_path, 'wb') as out_file:
                    writer.write(out_file)
                
                output_paths.append(output_path)
        
        return output_paths
    except Exception as e:
        raise Exception(f"PDF split failed: {str(e)}")

# ==================== FLASK ROUTES ====================

@app.route('/')
def index():
    """Home page with conversion options"""
    return render_template('index.html')

@app.route('/convert', methods=['GET', 'POST'])
def convert():
    """Handle file conversions"""
    if request.method == 'POST':
        conversion_type = request.form.get('conversion_type')
        
        if 'file' not in request.files:
            flash('No file selected')
            return redirect(request.url)
        
        files = request.files.getlist('file')
        
        if not files or files[0].filename == '':
            flash('No file selected')
            return redirect(request.url)
        
        # Validate files
        for file in files:
            if not allowed_file(file.filename):
                flash(f'File type not allowed: {file.filename}')
                return redirect(request.url)
        
        # Create temporary directory for this conversion
        temp_dir = tempfile.mkdtemp(dir=app.config['UPLOAD_FOLDER'])
        
        try:
            output_path = None
            output_filename = None
            
            # DOCX Conversions
            if conversion_type == 'docx_to_pdf':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_filename = f"{os.path.splitext(file.filename)[0]}.pdf"
                output_path = os.path.join(temp_dir, output_filename)
                docx_to_pdf(temp_input, output_path)
            
            elif conversion_type == 'docx_to_txt':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_filename = f"{os.path.splitext(file.filename)[0]}.txt"
                output_path = os.path.join(temp_dir, output_filename)
                docx_to_txt(temp_input, output_path)
            
            # TXT Conversions
            elif conversion_type == 'txt_to_pdf':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_filename = f"{os.path.splitext(file.filename)[0]}.pdf"
                output_path = os.path.join(temp_dir, output_filename)
                txt_to_pdf(temp_input, output_path)
            
            elif conversion_type == 'txt_to_docx':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_filename = f"{os.path.splitext(file.filename)[0]}.docx"
                output_path = os.path.join(temp_dir, output_filename)
                txt_to_docx(temp_input, output_path)
            
            # PDF Conversions
            elif conversion_type == 'pdf_to_docx':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_filename = f"{os.path.splitext(file.filename)[0]}.docx"
                output_path = os.path.join(temp_dir, output_filename)
                pdf_to_docx(temp_input, output_path)
            
            elif conversion_type == 'pdf_to_txt':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_filename = f"{os.path.splitext(file.filename)[0]}.txt"
                output_path = os.path.join(temp_dir, output_filename)
                pdf_to_txt(temp_input, output_path)
            
            elif conversion_type == 'pdf_to_images':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                image_format = request.form.get('image_format', 'png')
                output_path = os.path.join(temp_dir, 'converted_images.zip')
                image_paths = pdf_to_images(temp_input, temp_dir, image_format)
                
                # Create zip of images
                with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
                    for img_path in image_paths:
                        zipf.write(img_path, os.path.basename(img_path))
                output_filename = 'converted_images.zip'
            
            # Image Conversions
            elif conversion_type == 'images_to_pdf':
                if len(files) > 0:
                    image_paths = []
                    for file in files:
                        temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                        file.save(temp_input)
                        image_paths.append(temp_input)
                    
                    if image_paths:
                        output_filename = 'converted.pdf'
                        output_path = os.path.join(temp_dir, output_filename)
                        images_to_pdf(image_paths, output_path)
            
            elif conversion_type == 'jpg_to_png':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_filename = f"{os.path.splitext(file.filename)[0]}.png"
                output_path = os.path.join(temp_dir, output_filename)
                convert_image_format(temp_input, output_path, 'png')
            
            elif conversion_type == 'png_to_jpg':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_filename = f"{os.path.splitext(file.filename)[0]}.jpg"
                output_path = os.path.join(temp_dir, output_filename)
                convert_image_format(temp_input, output_path, 'jpg')
            
            elif conversion_type == 'to_webp':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_filename = f"{os.path.splitext(file.filename)[0]}.webp"
                output_path = os.path.join(temp_dir, output_filename)
                to_webp(temp_input, output_path)
            
            elif conversion_type == 'webp_to_image':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_format = request.form.get('output_format', 'jpg')
                output_filename = f"{os.path.splitext(file.filename)[0]}.{output_format}"
                output_path = os.path.join(temp_dir, output_filename)
                webp_to_image(temp_input, output_path, output_format)
            
            # Multiple Files Operations
            elif conversion_type == 'images_to_zip':
                if len(files) > 0:
                    output_filename = 'images.zip'
                    output_path = os.path.join(temp_dir, output_filename)
                    images_to_zip(files, temp_dir, output_path)
            
            elif conversion_type == 'pdfs_to_zip':
                if len(files) > 0:
                    output_filename = 'pdfs.zip'
                    output_path = os.path.join(temp_dir, output_filename)
                    pdfs_to_zip(files, temp_dir, output_path)
            
            elif conversion_type == 'merge_pdfs':
                if len(files) > 1:
                    output_filename = 'merged.pdf'
                    output_path = os.path.join(temp_dir, output_filename)
                    merge_pdfs(files, temp_dir, output_path)
            
            elif conversion_type == 'split_pdf':
                file = files[0]
                temp_input = os.path.join(temp_dir, secure_filename(file.filename))
                file.save(temp_input)
                output_filename = 'split_pages.zip'
                output_path = os.path.join(temp_dir, output_filename)
                split_paths = split_pdf(temp_input, temp_dir)
                
                with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
                    for split_path in split_paths:
                        zipf.write(split_path, os.path.basename(split_path))
            
            else:
                flash('Invalid conversion type')
                return redirect(request.url)
            
            if output_path and os.path.exists(output_path):
                # Get file size in MB
                file_size = os.path.getsize(output_path)
                file_size_mb = round(file_size / (1024 * 1024), 2)
                
                # Determine formats
                original_ext = get_file_extension(files[0].filename).upper()
                target_ext = get_file_extension(output_filename).upper()
                
                # Store in session for download
                session['converted_file'] = output_path
                session['converted_filename'] = output_filename
                session['temp_dir'] = temp_dir  # Store temp dir for cleanup
                
                # Redirect to result page
                return redirect(url_for('result_page',
                                      filename=output_filename,
                                      original_format=original_ext,
                                      target_format=target_ext,
                                      file_size=file_size_mb))
            else:
                flash('Conversion failed - no output file generated')
                return redirect(request.url)
                
        except Exception as e:
            flash(f'Error during conversion: {str(e)}')
            return redirect(request.url)
    
    # GET request - show conversion form
    conversion_type = request.args.get('type', '')
    return render_template('convert.html', conversion_type=conversion_type)

@app.route('/result')
def result_page():
    """Display conversion result page"""
    filename = request.args.get('filename', 'converted_file')
    original_format = request.args.get('original_format', '')
    target_format = request.args.get('target_format', '')
    file_size = request.args.get('file_size', '0')
    
    # Get file extension
    file_extension = os.path.splitext(filename)[1].lower() if filename else ''
    
    # Create download URL
    download_url = url_for('download_file', filename=filename) if filename else '#'
    
    return render_template('result.html',
                         filename=filename,
                         original_format=original_format,
                         target_format=target_format,
                         file_size=file_size,
                         file_extension=file_extension,
                         download_url=download_url,
                         timestamp=datetime.now().strftime('%H:%M:%S'))

@app.route('/download/<filename>')
def download_file(filename):
    """Download converted file"""
    if ('converted_file' in session and 
        session.get('converted_filename') == filename and
        os.path.exists(session['converted_file'])):
        
        file_path = session['converted_file']
        temp_dir = session.get('temp_dir', '')
        
        # Determine MIME type based on extension
        ext = os.path.splitext(filename)[1].lower()
        mime_types = {
            '.pdf': 'application/pdf',
            '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            '.txt': 'text/plain',
            '.png': 'image/png',
            '.jpg': 'image/jpeg',
            '.jpeg': 'image/jpeg',
            '.webp': 'image/webp',
            '.zip': 'application/zip'
        }
        mime_type = mime_types.get(ext, 'application/octet-stream')
        
        # Send file
        response = send_file(
            file_path,
            as_attachment=True,
            download_name=filename,
            mimetype=mime_type
        )
        
        # Clean up temporary files
        try:
            if temp_dir and os.path.exists(temp_dir):
                shutil.rmtree(temp_dir, ignore_errors=True)
        except:
            pass
        
        # Clear session
        session.pop('converted_file', None)
        session.pop('converted_filename', None)
        session.pop('temp_dir', None)
        
        return response
    
    flash('File not found or download link expired')
    return redirect(url_for('index'))

@app.route('/health')
def health():
    """Health check endpoint for monitoring"""
    return jsonify({
        'status': 'healthy',
        'timestamp': datetime.now().isoformat(),
        'service': 'Document Converter',
        'version': '1.0.0'
    }), 200

@app.errorhandler(413)
def too_large(e):
    return render_template('error.html', 
                          error_message='File too large (maximum 16MB)',
                          error_code=413), 413

@app.errorhandler(404)
def not_found(e):
    return render_template('error.html', 
                          error_message='Page not found',
                          error_code=404), 404

@app.errorhandler(500)
def server_error(e):
    return render_template('error.html', 
                          error_message='Internal server error',
                          error_code=500), 500

@app.errorhandler(Exception)
def handle_exception(e):
    return render_template('error.html', 
                          error_message=str(e),
                          error_code=500), 500

if __name__ == '__main__':
    # Create upload folder if it doesn't exist
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
    
    # Print startup info
    print("=" * 50)
    print("📄 Universal Document Converter")
    print("=" * 50)
    print(f"📁 Upload folder: {app.config['UPLOAD_FOLDER']}")
    print(f"🚀 Starting server on http://localhost:5000")
    print(f"📋 Supported formats: {', '.join(sorted(app.config['ALLOWED_EXTENSIONS']))}")
    print("=" * 50)
    
    app.run(debug=True, host='0.0.0.0', port=int(os.environ.get('PORT', 5000)))
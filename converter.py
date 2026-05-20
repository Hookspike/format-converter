#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Core conversion logic for Word, PPT, and JPG formats.
Supports all 6 conversion paths:
  Word <-> PPT, Word <-> JPG, PPT <-> JPG
"""

import os
import io
import re
from typing import List, Optional

from docx import Document as WordDocument
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

from pptx import Presentation
from pptx.util import Inches as PptxInches
from pptx.util import Pt as PptxPt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor as PptxRGBColor

from PIL import Image, ImageDraw, ImageFont


# ---------------------------------------------------------------------------
# 1. Word <-> PPT
# ---------------------------------------------------------------------------

def word_to_ppt(input_path: str, output_path: str) -> None:
    """Convert a .docx file to a .pptx presentation.

    Groups content by headings to maintain similar page count.
    Each heading starts a new slide; body paragraphs are added as bullets.
    """
    doc = WordDocument(input_path)
    prs = Presentation()
    blank_layout = prs.slide_layouts[6]  # blank layout

    # Collect non-empty paragraphs
    paragraphs = [p for p in doc.paragraphs if p.text.strip()]
    if not paragraphs:
        prs.save(output_path)
        return

    current_slide = None
    current_text_frame = None
    top_position = PptxInches(1.5)

    for para in paragraphs:
        text = para.text.strip()

        # Determine if paragraph is a heading by font size
        is_heading = False
        if para.runs:
            try:
                size = para.runs[0].font.size
                if size and size.pt > 16:
                    is_heading = True
            except Exception:
                pass

        if is_heading:
            # Start a new slide for headings
            current_slide = prs.slides.add_slide(blank_layout)
            current_text_frame = None
            top_position = PptxInches(2.2)

            # Add title
            left = PptxInches(0.5)
            top = PptxInches(0.5)
            width = PptxInches(9)
            height = PptxInches(1.2)
            txBox = current_slide.shapes.add_textbox(left, top, width, height)
            tf = txBox.text_frame
            tf.word_wrap = True
            tf.text = text
            for paragraph in tf.paragraphs:
                paragraph.font.size = PptxPt(28)
                paragraph.font.bold = True
                paragraph.alignment = PP_ALIGN.CENTER
        else:
            # Add body text to current slide
            if current_slide is None:
                # If no heading yet, create first slide
                current_slide = prs.slides.add_slide(blank_layout)
                top_position = PptxInches(1.5)

            left = PptxInches(0.5)
            width = PptxInches(9)
            height = PptxInches(0.4)
            txBox = current_slide.shapes.add_textbox(left, top_position, width, height)
            tf = txBox.text_frame
            tf.word_wrap = True
            tf.text = text
            for paragraph in tf.paragraphs:
                paragraph.font.size = PptxPt(16)
                paragraph.alignment = PP_ALIGN.LEFT
                paragraph.space_before = PptxPt(4)
                paragraph.space_after = PptxPt(4)

            top_position += PptxInches(0.5)

            # If slide is getting too full, start a new slide
            if top_position > PptxInches(6.5):
                current_slide = prs.slides.add_slide(blank_layout)
                top_position = PptxInches(1.5)

    prs.save(output_path)


def ppt_to_word(input_path: str, output_path: str) -> None:
    """Convert a .pptx file to a .docx document.

    Each slide becomes a section; title -> Heading 1, body -> Normal.
    """
    prs = Presentation(input_path)
    doc = WordDocument()

    for slide in prs.slides:
        # Extract title
        title_text = ""
        if slide.shapes.title:
            title_text = slide.shapes.title.text.strip()

        # Extract body text
        body_texts: List[str] = []
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text.strip():
                if shape != slide.shapes.title:
                    body_texts.append(shape.text.strip())

        # Write to Word
        if title_text:
            p = doc.add_heading(title_text, level=1)
        for bt in body_texts:
            doc.add_paragraph(bt)
        doc.add_paragraph()  # blank line between slides

    doc.save(output_path)


# ---------------------------------------------------------------------------
# 2. Word <-> JPG
# ---------------------------------------------------------------------------

def pdf_to_jpg(input_path: str, output_dir: str) -> List[str]:
    """Convert a .pdf file to JPG images (one per page).

    Returns list of generated JPG file paths.
    """
    try:
        import fitz  # PyMuPDF
    except ImportError:
        raise ImportError("PyMuPDF not installed. Run: pip install pymupdf")

    os.makedirs(output_dir, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(input_path))[0]
    generated: List[str] = []

    doc = fitz.open(input_path)
    for page_num in range(len(doc)):
        page = doc[page_num]
        # Render page to image
        zoom = 2  # Higher zoom for better quality
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat)
        
        out_path = os.path.join(output_dir, f"{base_name}_page{page_num + 1}.jpg")
        pix.save(out_path, "JPEG")
        generated.append(out_path)

    doc.close()
    return generated


def word_to_jpg(input_path: str, output_dir: str) -> List[str]:
    """Convert a .docx file to JPG images preserving page layout.

    Uses Word -> PDF -> JPG conversion to preserve page layout and page numbers.

    Returns list of generated JPG file paths.
    """
    import time
    import subprocess
    import platform
    import shutil

    os.makedirs(output_dir, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(input_path))[0]

    # Step 1: Convert Word to PDF (preserves layout and page numbers)
    # Use system temp directory for intermediate PDF
    import tempfile
    temp_dir = tempfile.gettempdir()
    pdf_path = os.path.join(temp_dir, f"{base_name}_temp_{os.getpid()}.pdf")
    
    try:
        # Use docx2pdf directly for Word to PDF conversion
        from docx2pdf import convert as docx2pdf_convert
        try:
            docx2pdf_convert(input_path, pdf_path)
        except Exception as e:
            # Check if PDF was created despite the error
            if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
                pass  # PDF created successfully, ignore the error
            else:
                raise RuntimeError(f"Word to PDF conversion failed: {e}")
        
        # Force kill Word processes to ensure file is released
        if platform.system() == "Windows":
            try:
                subprocess.run(["taskkill", "/F", "/IM", "WINWORD.EXE"],
                              capture_output=True, timeout=5)
            except:
                pass
        
        # Wait for Word to fully release the PDF file with retry loop
        max_retries = 30
        for i in range(max_retries):
            try:
                # Try to open the PDF to check if it's accessible
                with open(pdf_path, 'rb') as f:
                    pass
                break
            except Exception:
                if i < max_retries - 1:
                    time.sleep(0.5)
                else:
                    raise RuntimeError("PDF file still locked after Word conversion")
        
        # Step 2: Convert PDF to JPG
        generated = pdf_to_jpg(pdf_path, output_dir)
        
        # Rename files to match original document name
        renamed = []
        for old_path in generated:
            old_name = os.path.basename(old_path)
            page_num = old_name.split("_page")[-1].replace(".jpg", "")
            new_name = f"{base_name}_page{page_num}.jpg"
            new_path = os.path.join(output_dir, new_name)
            if old_path != new_path:
                os.rename(old_path, new_path)
            renamed.append(new_path)
        
        return renamed
    finally:
        # Clean up intermediate PDF
        if os.path.exists(pdf_path):
            try:
                os.remove(pdf_path)
            except:
                pass


def jpg_to_word(input_paths: List[str], output_path: str) -> None:
    """Convert JPG images to a Word document using OCR (requires pytesseract).

    If tesseract is unavailable, falls back to inserting images directly.
    """
    doc = WordDocument()
    tesseract_available = False
    try:
        import pytesseract
        tesseract_available = True
    except ImportError:
        pass

    for img_path in input_paths:
        doc.add_heading(os.path.basename(img_path), level=2)
        if tesseract_available:
            try:
                text = pytesseract.image_to_string(img_path, lang="chi_sim+eng")
                if text.strip():
                    doc.add_paragraph(text.strip())
                else:
                    doc.add_paragraph("(No text recognized)")
            except Exception as e:
                doc.add_paragraph(f"OCR failed: {e}")
        else:
            doc.add_paragraph("(Image inserted; OCR not available)")
            doc.add_picture(img_path, width=Inches(5))
        doc.add_paragraph()

    doc.save(output_path)


# ---------------------------------------------------------------------------
# 3. PPT <-> JPG
# ---------------------------------------------------------------------------

def ppt_to_jpg(input_path: str, output_dir: str) -> List[str]:
    """Convert a .pptx file to JPG images (one per slide).

    Returns list of generated JPG file paths.
    """
    os.makedirs(output_dir, exist_ok=True)
    prs = Presentation(input_path)
    base_name = os.path.splitext(os.path.basename(input_path))[0]
    generated: List[str] = []

    for idx, slide in enumerate(prs.slides, start=1):
        img = Image.new("RGB", (1600, 1200), color=(255, 255, 255))
        draw = ImageDraw.Draw(img)
        try:
            # Try Chinese fonts first for better CJK support
            font_title = ImageFont.truetype("msyh.ttc", 40)  # Microsoft YaHei
            font_body = ImageFont.truetype("msyh.ttc", 28)
        except Exception:
            try:
                font_title = ImageFont.truetype("simhei.ttf", 40)  # SimHei
                font_body = ImageFont.truetype("simhei.ttf", 28)
            except Exception:
                try:
                    font_title = ImageFont.truetype("simsun.ttc", 40)  # SimSun
                    font_body = ImageFont.truetype("simsun.ttc", 28)
                except Exception:
                    try:
                        font_title = ImageFont.truetype("arial.ttf", 40)
                        font_body = ImageFont.truetype("arial.ttf", 28)
                    except Exception:
                        font_title = ImageFont.load_default()
                        font_body = ImageFont.load_default()

        y = 40
        x = 60

        # Title
        title_text = ""
        if slide.shapes.title:
            title_text = slide.shapes.title.text.strip()
        if title_text:
            draw.text((x, y), title_text, fill=(0, 0, 128), font=font_title)
            bbox = draw.textbbox((0, 0), title_text, font=font_title)
            y += (bbox[3] - bbox[1]) + 30

        # Body
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text.strip():
                if shape == slide.shapes.title:
                    continue
                text = shape.text.strip()
                words = text.split()
                line = ""
                for word in words:
                    test = line + " " + word if line else word
                    bbox = draw.textbbox((0, 0), test, font=font_body)
                    if bbox[2] - bbox[0] > 1480:
                        draw.text((x, y), line, fill=(0, 0, 0), font=font_body)
                        y += (bbox[3] - bbox[1]) + 10
                        line = word
                    else:
                        line = test
                if line:
                    draw.text((x, y), line, fill=(0, 0, 0), font=font_body)
                    bbox = draw.textbbox((0, 0), line, font=font_body)
                    y += (bbox[3] - bbox[1]) + 20

                if y > 1120:
                    break

        out_path = os.path.join(output_dir, f"{base_name}_slide{idx}.jpg")
        img.save(out_path, "JPEG", quality=90)
        generated.append(out_path)

    return generated


def jpg_to_ppt(input_paths: List[str], output_path: str) -> None:
    """Convert JPG images to a .pptx presentation (one image per slide)."""
    prs = Presentation()
    blank_layout = prs.slide_layouts[6]

    for img_path in input_paths:
        slide = prs.slides.add_slide(blank_layout)
        # Fit image to slide (10 x 7.5 inches)
        slide.shapes.add_picture(img_path,
                                  PptxInches(0), PptxInches(0),
                                  width=PptxInches(10))

    prs.save(output_path)


# ---------------------------------------------------------------------------
# 4. Word <-> PDF
# ---------------------------------------------------------------------------

def word_to_pdf(input_path: str, output_path: str) -> None:
    """Convert a .docx file to .pdf using docx2pdf.

    Requires Microsoft Word (Windows) or LibreOffice (macOS/Linux) installed.
    """
    import platform
    system = platform.system()

    try:
        if system == "Windows":
            # Use win32com directly for better control and error handling
            try:
                import win32com.client
                # Kill any existing Word processes to avoid conflicts
                try:
                    import subprocess
                    subprocess.run(["taskkill", "/F", "/IM", "WINWORD.EXE"],
                                  capture_output=True, timeout=5)
                except:
                    pass

                word = win32com.client.Dispatch("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0

                doc = word.Documents.Open(os.path.abspath(input_path))
                doc.SaveAs(os.path.abspath(output_path), FileFormat=17)  # 17 = wdFormatPDF
                doc.Close()
                
                # Ignore Quit errors if PDF was successfully created
                try:
                    word.Quit()
                except:
                    pass
            except ImportError:
                raise ImportError("pywin32 not installed. Run: pip install pywin32")
            except Exception as e:
                # Check if PDF was created despite the error
                if os.path.exists(output_path):
                    return  # Success, ignore the error
                raise RuntimeError(f"Word to PDF conversion failed (Windows): {e}")
        else:
            # For macOS/Linux, use docx2pdf (which uses LibreOffice)
            from docx2pdf import convert as docx2pdf_convert
            docx2pdf_convert(input_path, output_path)
    except ImportError:
        raise ImportError("docx2pdf not installed. Run: pip install docx2pdf")
    except Exception as e:
        raise RuntimeError(f"Word to PDF conversion failed: {e}")


def pdf_to_word(input_path: str, output_path: str) -> None:
    """Convert a .pdf file to .docx using pdf2docx with hyperlink preservation.
    
    Extracts hyperlinks from PDF and attempts to add them to the Word document.
    Note: Special symbols may not display perfectly due to PDF encoding limitations.
    """
    try:
        from pdf2docx import Converter
        cv = Converter(input_path)
        cv.convert(output_path, multi_processing=True)
        cv.close()
    except ImportError:
        raise ImportError("pdf2docx not installed. Run: pip install pdf2docx")
    except Exception as e:
        raise RuntimeError(f"PDF to Word conversion failed: {e}")
    
    # Try to extract and preserve hyperlinks
    try:
        _add_hyperlinks_to_word(input_path, output_path)
    except Exception:
        # If hyperlink extraction fails, continue without it
        pass


def _add_hyperlinks_to_word(pdf_path: str, docx_path: str) -> None:
    """Extract hyperlinks from PDF and add them to the Word document.
    
    This is a best-effort approach that may not work perfectly for all PDFs.
    """
    try:
        import fitz  # PyMuPDF
    except ImportError:
        return  # PyMuPDF not available, skip hyperlink extraction
    
    try:
        doc = WordDocument(docx_path)
        pdf_doc = fitz.open(pdf_path)
        
        # Collect all hyperlinks from PDF
        hyperlinks = []
        for page in pdf_doc:
            links = page.get_links()
            for link in links:
                if link[3] == "URI":  # URI type link
                    # Get the text at the link position
                    rect = link[0]
                    text = page.get_text("text", clip=rect).strip()
                    url = link[2]
                    if text and url:
                        hyperlinks.append((text, url))
        
        pdf_doc.close()
        
        # Add hyperlinks to Word document
        # Search for the link text and add hyperlink
        for para in doc.paragraphs:
            for link_text, url in hyperlinks:
                if link_text in para.text:
                    # Find and replace text with hyperlink
                    for run in para.runs:
                        if link_text in run.text:
                            # Split the run to isolate the link text
                            parts = run.text.split(link_text)
                            if len(parts) > 1:
                                run.text = parts[0]
                                # Add hyperlink
                                for i, part in enumerate(parts[1:], 1):
                                    if i == 1:
                                        # This is the link part
                                        new_run = para.add_run(link_text)
                                        new_run.hyperlink = url
                                    if part:
                                        para.add_run(part)
        
        doc.save(docx_path)
    except Exception as e:
        # Silently fail if hyperlink extraction doesn't work
        pass


# ---------------------------------------------------------------------------
# 5. PDF <-> Excel
# ---------------------------------------------------------------------------

def pdf_to_excel(input_path: str, output_path: str) -> None:
    """Convert a .pdf file to .xlsx using pdfplumber.

    Extracts tables from PDF and saves them to an Excel file.
    """
    try:
        import pdfplumber
        from openpyxl import Workbook
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Extracted Tables"
        
        row_offset = 1
        table_count = 0
        
        with pdfplumber.open(input_path) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                if tables:
                    table_count += 1
                    for table in tables:
                        for r_idx, row in enumerate(table):
                            for c_idx, value in enumerate(row):
                                cell = ws.cell(row=row_offset + r_idx, column=c_idx + 1)
                                cell.value = str(value) if value is not None else ""
                        row_offset += len(table) + 2  # Add spacing between tables
        
        if table_count == 0:
            raise ValueError("No tables found in PDF")
        
        wb.save(output_path)
    except ImportError:
        raise ImportError("pdfplumber or openpyxl not installed. Run: pip install pdfplumber openpyxl")
    except Exception as e:
        raise RuntimeError(f"PDF to Excel conversion failed: {e}")


def excel_to_pdf(input_path: str, output_path: str) -> None:
    """Convert a .xlsx file to .pdf.

    Note: This requires system-level tools. For Windows, uses win32com to automate Excel.
    For other platforms, LibreOffice is required.
    """
    try:
        import platform
        system = platform.system()
        
        if system == "Windows":
            # Use win32com to automate Excel on Windows
            try:
                import win32com.client
                excel = win32com.client.Dispatch("Excel.Application")
                excel.Visible = False
                excel.DisplayAlerts = False
                workbook = excel.Workbooks.Open(os.path.abspath(input_path))

                # Set page scaling: fit to 1 page wide, auto height
                for worksheet in workbook.Worksheets:
                    worksheet.PageSetup.Zoom = False
                    worksheet.PageSetup.FitToPagesWide = 1
                    worksheet.PageSetup.FitToPagesTall = False
                    # Set standard margins
                    worksheet.PageSetup.LeftMargin = excel.InchesToPoints(0.7)
                    worksheet.PageSetup.RightMargin = excel.InchesToPoints(0.7)
                    worksheet.PageSetup.TopMargin = excel.InchesToPoints(0.75)
                    worksheet.PageSetup.BottomMargin = excel.InchesToPoints(0.75)

                workbook.ExportAsFixedFormat(0, os.path.abspath(output_path))  # 0 = xlTypePDF
                workbook.Close(False)
                excel.Quit()
            except ImportError:
                raise ImportError("pywin32 not installed. Run: pip install pywin32")
            except Exception as e:
                raise RuntimeError(f"Excel to PDF conversion failed (Windows): {e}")
        else:
            # For macOS/Linux, use LibreOffice
            import subprocess
            try:
                subprocess.run([
                    "libreoffice", "--headless", "--convert-to", "pdf",
                    "--outdir", os.path.dirname(os.path.abspath(output_path)),
                    os.path.abspath(input_path)
                ], check=True)
            except FileNotFoundError:
                raise RuntimeError("LibreOffice not found. Please install LibreOffice for Excel to PDF conversion.")
            except Exception as e:
                raise RuntimeError(f"Excel to PDF conversion failed (LibreOffice): {e}")
    except Exception as e:
        raise RuntimeError(f"Excel to PDF conversion failed: {e}")


# ---------------------------------------------------------------------------
# 6. Helper functions
# ---------------------------------------------------------------------------

def get_unique_filename(output_path: str) -> str:
    """Generate a unique filename by adding sequence number if file exists.

    If output_path doesn't exist, return it as is.
    If it exists, add _1, _2, etc. to make it unique.

    Examples:
        file.pdf -> file.pdf (if doesn't exist)
        file.pdf -> file_1.pdf (if file.pdf exists)
        file.pdf -> file_2.pdf (if file.pdf and file_1.pdf exist)
        folder -> folder (if doesn't exist)
        folder -> folder_1 (if folder exists)
    """
    if not os.path.exists(output_path):
        return output_path

    base, ext = os.path.splitext(output_path)
    counter = 1
    while True:
        new_path = f"{base}_{counter}{ext}"
        if not os.path.exists(new_path):
            return new_path
        counter += 1


# ---------------------------------------------------------------------------
# 7. Unified dispatcher
# ---------------------------------------------------------------------------

SUPPORTED_CONVERSIONS = {
    (".docx", ".pptx"): word_to_ppt,
    (".pptx", ".docx"): ppt_to_word,
    (".docx", ".jpg"): word_to_jpg,
    (".jpg", ".docx"): jpg_to_word,
    (".pptx", ".jpg"): ppt_to_jpg,
    (".jpg", ".pptx"): jpg_to_ppt,
    (".docx", ".pdf"): word_to_pdf,
    (".pdf", ".docx"): pdf_to_word,
    (".pdf", ".xlsx"): pdf_to_excel,
    (".xlsx", ".pdf"): excel_to_pdf,
    (".pdf", ".jpg"): pdf_to_jpg,
}


def convert(input_path: str, output_path: str) -> str:
    """Run a conversion based on file extensions.

    Returns a status message.
    """
    ext_in = os.path.splitext(input_path)[1].lower()
    ext_out = os.path.splitext(output_path)[1].lower()

    # Handle folder output for image generation
    # If output has no extension and input is docx/pptx, assume jpg conversion to folder
    if not ext_out and ext_in in (".docx", ".pptx"):
        output_dir = get_unique_filename(output_path)
        os.makedirs(output_dir, exist_ok=True)
        ext_out = ".jpg"
    elif os.path.isdir(output_path) and ext_in in (".docx", ".pptx"):
        output_dir = output_path
        ext_out = ".jpg"
    elif ext_out == ".jpg" and os.path.isdir(output_path):
        output_dir = output_path
    elif ext_out == ".jpg":
        output_dir = get_unique_filename(os.path.splitext(output_path)[0] + "_images")
        os.makedirs(output_dir, exist_ok=True)
    else:
        output_dir = ""

    key = (ext_in, ext_out)
    if key not in SUPPORTED_CONVERSIONS:
        return f"Unsupported conversion: {ext_in} -> {ext_out}"

    func = SUPPORTED_CONVERSIONS[key]

    try:
        if ext_out == ".jpg":
            result = func(input_path, output_dir)
            if isinstance(result, list):
                return f"Success: generated {len(result)} image(s) in {output_dir}"
            return "Success"
        else:
            # Generate unique filename to avoid overwriting
            actual_output_path = get_unique_filename(output_path)
            
            # For jpg->docx or jpg->pptx, input_path might be a list
            if ext_in == ".jpg":
                # If single file, wrap in list
                if os.path.isfile(input_path):
                    func([input_path], actual_output_path)
                else:
                    # Assume directory
                    files = sorted([
                        os.path.join(input_path, f)
                        for f in os.listdir(input_path)
                        if f.lower().endswith(".jpg") or f.lower().endswith(".jpeg")
                    ])
                    func(files, actual_output_path)
            else:
                func(input_path, actual_output_path)
            return f"Success: {actual_output_path}"
    except Exception as e:
        return f"Error: {str(e)}"


if __name__ == "__main__":
    # Simple CLI test
    import sys
    if len(sys.argv) == 3:
        print(convert(sys.argv[1], sys.argv[2]))
    else:
        print("Usage: python converter.py <input> <output>")

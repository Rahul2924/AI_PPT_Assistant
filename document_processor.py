import io
import docx
from pptx import Presentation as PptxPresentation
from PIL import Image
import google.cloud.vision as vision

def extract_text_from_pdf(pdf_bytes, vision_client):
    # Existing OCR logic for PDF
    import fitz  # PyMuPDF
    full_text = ""
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    except Exception as e:
        raise Exception(f"Failed to open PDF: {str(e)}")

    for page_num in range(len(doc)):
        page = doc.load_page(page_num)
        zoom = 3
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        img_bytes = pix.tobytes("png")

        image = vision.Image(content=img_bytes)
        response = vision_client.document_text_detection(image=image)

        if response.full_text_annotation:
            full_text += f"\n--- Page {page_num + 1} ---\n"
            full_text += response.full_text_annotation.text + "\n\n"
    doc.close()
    return full_text.strip()

def extract_text_from_docx(docx_bytes):
    doc = docx.Document(io.BytesIO(docx_bytes))
    full_text = []
    for para in doc.paragraphs:
        full_text.append(para.text)
    return "\n".join(full_text).strip()

def extract_text_from_pptx(pptx_bytes):
    prs = PptxPresentation(io.BytesIO(pptx_bytes))
    full_text = []
    for i, slide in enumerate(prs.slides):
        full_text.append(f"\n--- Slide {i + 1} ---\n")
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                full_text.append(shape.text)
    return "\n".join(full_text).strip()

def extract_text_from_txt(txt_bytes):
    return txt_bytes.decode('utf-8', errors='ignore').strip()

def extract_text_from_image(image_bytes, vision_client):
    image = vision.Image(content=image_bytes)
    response = vision_client.document_text_detection(image=image)
    if response.full_text_annotation:
        return response.full_text_annotation.text.strip()
    return ""

def process_document(file_bytes, file_type, vision_client):
    if file_type == "pdf":
        return extract_text_from_pdf(file_bytes, vision_client)
    elif file_type == "docx":
        return extract_text_from_docx(file_bytes)
    elif file_type == "pptx":
        return extract_text_from_pptx(file_bytes)
    elif file_type == "txt":
        return extract_text_from_txt(file_bytes)
    elif file_type in ["png", "jpeg", "jpg", "gif", "bmp", "tiff", "webp"]:
        return extract_text_from_image(file_bytes, vision_client)
    else:
        raise ValueError(f"Unsupported file type: {file_type}")
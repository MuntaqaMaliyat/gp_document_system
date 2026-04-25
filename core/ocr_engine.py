from pathlib import Path
import re
import pytesseract
import pdfplumber
from PIL import Image, ImageOps

from gp_document_system.config import TESSERACT_PATH, OCR_LANGUAGES, OCR_CONFIG

pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH


def _preprocess_pil(img: Image.Image) -> Image.Image:
    """
    Light preprocessing for better OCR.
    Works well for Bengali digits and small text.
    """
    img = img.convert("L")  # grayscale
    img = ImageOps.autocontrast(img)
    # binarize (tuned for documents)
    img = img.point(lambda x: 0 if x < 170 else 255, "1")
    return img


def _text_is_corrupted(page_text: str) -> bool:
    """
    Heuristic: if PDF text contains (cid:xx) or is mostly junk, OCR instead.
    """
    if not page_text or not page_text.strip():
        return True
    if "(cid:" in page_text:
        return True
    cleaned = re.sub(r"\s+", "", page_text)
    if len(cleaned) < 40:
        return True
    good = sum(ch.isalnum() for ch in cleaned)
    return (good / max(len(cleaned), 1)) < 0.45


def ocr_image(image_path: Path) -> str:
    img = Image.open(image_path)
    img = _preprocess_pil(img)
    return pytesseract.image_to_string(img, lang=OCR_LANGUAGES, config=OCR_CONFIG).strip()


def _ocr_pdf_tracking_box_first_page(pdf_path: Path) -> str:
    """
    OCR top-right box on FIRST page where 'ট্র্যাকিং নম্বর' usually appears
    (based on your screenshot).
    """
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        img = page.to_image(resolution=450).original  # higher DPI for small digits
        w, h = img.size

        # Crop region: right side top area
        # Tuned to capture: "বিটিআরসি আবেদন" + "ট্র্যাকিং নম্বরঃ ১৪৯"
        left = int(w * 0.58)
        top = int(h * 0.06)
        right = int(w * 0.98)
        bottom = int(h * 0.33)

        crop = img.crop((left, top, right, bottom))
        crop = _preprocess_pil(crop)

        return pytesseract.image_to_string(crop, lang=OCR_LANGUAGES, config=OCR_CONFIG).strip()


def ocr_pdf(pdf_path: Path) -> str:
    """
    Extract text from PDF:
    - Use digital text when clean
    - OCR fallback when text is corrupted / scanned
    - Always OCR tracking header box (first page) to capture Bengali tracking number
    """
    full_text = []

    # OCR tracking area first (important for outgoing)
    tracking_box_text = _ocr_pdf_tracking_box_first_page(pdf_path)
    if tracking_box_text:
        full_text.append(tracking_box_text)

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()

            if page_text and not _text_is_corrupted(page_text):
                full_text.append(page_text)
            else:
                page_img = page.to_image(resolution=350).original
                page_img = _preprocess_pil(page_img)
                ocr_text = pytesseract.image_to_string(page_img, lang=OCR_LANGUAGES, config=OCR_CONFIG)
                full_text.append(ocr_text)

    return "\n".join(full_text).strip()


def extract_text(file_path: Path) -> str:
    suffix = file_path.suffix.lower()
    if suffix in [".png", ".jpg", ".jpeg", ".tiff"]:
        return ocr_image(file_path)
    if suffix == ".pdf":
        return ocr_pdf(file_path)
    raise ValueError(f"Unsupported file type: {suffix}")

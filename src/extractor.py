import base64
import io
from pathlib import Path

import pdfplumber
import pypdfium2 as pdfium
from PIL import Image, ImageOps

from src.models import PageInput

MIN_TEXT_CHARS = 50
MAX_IMAGE_EDGE = 1280
SUPPORTED_IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".webp"}


def extract_pages(file_path: Path, dpi: int = 180) -> list[PageInput]:
    if not file_path.is_file():
        raise FileNotFoundError(f"Statement file not found: {file_path}")

    suffix = file_path.suffix.lower()

    if suffix in SUPPORTED_IMAGE_SUFFIXES:
        with Image.open(file_path) as img:
            encoded = _encode_pil_png(ImageOps.exif_transpose(img))
        return [
            PageInput(
                source_file=file_path.name,
                page_number=1,
                mode="image",
                content=encoded,
                mime_type="image/png",
            )
        ]

    if suffix != ".pdf":
        raise ValueError(f"Unsupported file type '{suffix}' for {file_path.name}")

    pages: list[PageInput] = []
    with pdfplumber.open(file_path) as pdf:
        pdf_doc: pdfium.PdfDocument | None = None
        try:
            for idx, page in enumerate(pdf.pages):
                text = page.extract_text(layout=True) or ""
                if len(text.strip()) >= MIN_TEXT_CHARS:
                    pages.append(
                        PageInput(
                            source_file=file_path.name,
                            page_number=idx + 1,
                            mode="text",
                            content=text,
                        )
                    )
                else:
                    if pdf_doc is None:
                        pdf_doc = pdfium.PdfDocument(str(file_path))
                    b64_png = _render_pdf_page_png(pdf_doc, idx, dpi)
                    pages.append(
                        PageInput(
                            source_file=file_path.name,
                            page_number=idx + 1,
                            mode="image",
                            content=b64_png,
                            mime_type="image/png",
                        )
                    )
        finally:
            if pdf_doc is not None:
                pdf_doc.close()

    return pages


def _render_pdf_page_png(pdf_doc: pdfium.PdfDocument, page_index: int, dpi: int) -> str:
    page = pdf_doc[page_index]
    try:
        pil_image = page.render(scale=dpi / 72).to_pil()
        return _encode_pil_png(pil_image)
    finally:
        page.close()


def _encode_pil_png(img: Image.Image, max_edge: int = MAX_IMAGE_EDGE) -> str:
    rgb = img.convert("RGB")
    rgb.thumbnail((max_edge, max_edge), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    rgb.save(buf, format="PNG", optimize=True)
    return base64.b64encode(buf.getvalue()).decode("ascii")

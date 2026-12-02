
import fitz
from pathlib import Path


def extract_pdf(file_path: str) -> dict:
    """
    Extract text from a PDF page by page.

    Returns:
        dict: Document metadata and extracted page content.
    """

    path = Path(file_path)

    if not path.exists():
        raise FileNotFoundError(f"PDF not found: {file_path}")

    if path.suffix.lower() != ".pdf":
        raise ValueError("File must be a PDF.")

    try:
        with fitz.open(path) as document:

            pages = []

            for page_number, page in enumerate(document, start=1):
                text = page.get_text("text")

                pages.append({
                    "page_number": page_number,
                    "text": text.strip()
                })

            return {
                "filename": path.name,
                "total_pages": len(document),
                "pages": pages
            }

    except fitz.FileDataError as error:
        raise ValueError("Invalid or corrupted PDF file.") from error

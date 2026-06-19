import fitz  # PyMuPDF
import re

def extract_text_from_pdf(pdf_path):
    """Extracts plain text from a PDF."""
    text = ""
    with fitz.open(pdf_path) as doc:
        for page in doc:
            text += page.get_text()
    return text

def extract_mcs_and_links(pdf_path):
    doc = fitz.open(pdf_path)
    mc_links = []

    for page in doc:
        links = page.get_links()
        text = page.get_text()

        for lnk in links:
            uri = lnk.get("uri", "")
            if not uri:
                continue

            # Get surrounding text where the link appears
            rect = fitz.Rect(lnk["from"])
            words = page.get_text("words")  # list of (x0, y0, x1, y1, word, block_no, line_no, word_no)
            line_text = " ".join(w[4] for w in words if fitz.Rect(w[:4]).intersects(rect))

            # Match M&C number in nearby text
            match = re.search(r"M&C\s*(\d{2}-\d{4})", line_text, re.IGNORECASE)
            if match:
                mc_number = f"M&C {match.group(1)}"
                mc_links.append({"mc": mc_number, "url": uri})

    return mc_links
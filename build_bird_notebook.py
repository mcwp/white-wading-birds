from __future__ import annotations
import json
import os
from datetime import date
from io import BytesIO

from PIL import Image
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# -----------------------------
# Configuration
# -----------------------------
TEMPLATE_DOCX = "Confusing_White_Wading_Birds_Editable_TEMPLATE.docx"
MANIFEST_JSON = "birds_images_manifest.json"
OUT_DOCX = "Confusing_White_Wading_Birds_v{version}.docx"
CACHE_DIR = "image_cache"

# Image sizing (tweak to taste)
IMG_WIDTH_LARGE_IN = 5.8
IMG_WIDTH_THUMB_IN = 1.4

# -----------------------------
# Helpers
# -----------------------------
def prepare_image_for_docx(file_path: str) -> str:
    """
    Normalizes image for docx compatibility, ensuring valid DPI metadata.
    Returns path to the processed image file.
    """
    os.makedirs(CACHE_DIR, exist_ok=True)

    img = Image.open(file_path)

    # Convert to RGB if needed
    if img.mode in ("RGBA", "P", "LA"):
        background = Image.new("RGB", img.size, (255, 255, 255))
        if img.mode == "P":
            img = img.convert("RGBA")
        if "A" in img.mode:
            background.paste(img, mask=img.split()[-1])
            img = background
        else:
            img = img.convert("RGB")
    elif img.mode != "RGB":
        img = img.convert("RGB")

    # Save to cache with explicit DPI to avoid division by zero
    base = os.path.basename(file_path)
    new_name = os.path.splitext(base)[0] + "_processed.jpg"
    new_path = os.path.join(CACHE_DIR, new_name)
    img.save(new_path, format="JPEG", quality=92, dpi=(96, 96))
    return new_path

def add_hyperlink(paragraph, text: str, url: str):
    """
    Adds a hyperlink to a paragraph.
    """
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    # Blue color for hyperlink
    color = OxmlElement('w:color')
    color.set(qn('w:val'), '0000FF')
    rPr.append(color)

    # Underline
    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)

    # Font size
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '16')  # 8pt = 16 half-points
    rPr.append(sz)

    new_run.append(rPr)

    text_elem = OxmlElement('w:t')
    text_elem.text = text
    new_run.append(text_elem)

    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

def add_caption(paragraph, caption: str, credit: str, url: str = None):
    """
    Adds caption, credit, and optional reference URL to paragraph.
    """
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run(caption)
    run.italic = True
    run.font.size = Pt(10)

    if credit:
        paragraph.add_run("\n")
        r2 = paragraph.add_run(credit)
        r2.font.size = Pt(8)

    if url:
        paragraph.add_run("  ")
        add_hyperlink(paragraph, "[Source]", url)

def set_footer_all_sections(doc: Document, footer_text: str):
    for section in doc.sections:
        footer = section.footer
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.text = footer_text
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

def add_page_number_field(paragraph):
    """
    Inserts a Word field for PAGE number.
    LibreOffice typically preserves it.
    """
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    run = paragraph.add_run()
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')

    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = " PAGE "

    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')

    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')

    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

def insert_paragraph_after(paragraph, text=""):
    """Insert a new paragraph after the given paragraph."""
    new_p = OxmlElement('w:p')
    paragraph._p.addnext(new_p)
    # Find and return the new paragraph object
    for para in paragraph._element.getparent().iterchildren():
        if para == new_p:
            from docx.text.paragraph import Paragraph
            return Paragraph(new_p, paragraph._parent)
    # Fallback: create a proper Paragraph object
    from docx.text.paragraph import Paragraph
    return Paragraph(new_p, paragraph._parent)

def replace_token_with_image(doc: Document, token: str, image_path: str, width_in: float, caption: str, credit: str, url: str = None):
    """
    Finds a paragraph whose full text equals token, clears it, inserts image + caption below.
    """
    for p in doc.paragraphs:
        if p.text.strip() == token:
            # Clear paragraph
            p.text = ""
            r = p.add_run()
            r.add_picture(image_path, width=Inches(width_in))

            # Caption paragraph (new paragraph immediately after)
            cap_p = insert_paragraph_after(p, "")
            add_caption(cap_p, caption, credit, url)
            return True
    return False

def build_thumbnail_key(doc: Document, primary_images: list[tuple[str, str]]):
    """
    Replaces {{THUMBNAIL_KEY_HERE}} with a thumbnail table.
    primary_images: list of (species_name, image_path)
    """
    token = "{{THUMBNAIL_KEY_HERE}}"
    print(f"DEBUG: Looking for token '{token}' in {len(doc.paragraphs)} paragraphs")
    for p in doc.paragraphs:
        if "THUMBNAIL" in p.text:
            print(f"DEBUG: Found paragraph with THUMBNAIL: '{p.text.strip()}'")
        if p.text.strip() == token:
            p.text = ""

            # Create table at end of document
            tbl = doc.add_table(rows=len(primary_images), cols=2)

            # Populate the table
            for i, (sp, img_path) in enumerate(primary_images):
                cell_img = tbl.cell(i, 0).paragraphs[0]
                cell_img.add_run().add_picture(img_path, width=Inches(IMG_WIDTH_THUMB_IN))
                cell_txt = tbl.cell(i, 1).paragraphs[0]
                cell_txt.add_run(sp)
                cell_txt.alignment = WD_ALIGN_PARAGRAPH.LEFT

            # Move table from end of document to after the token paragraph
            p._p.addnext(tbl._tbl)

            return True
    return False

# -----------------------------
# Main
# -----------------------------
def main():
    with open(MANIFEST_JSON, "r", encoding="utf-8") as f:
        manifest = json.load(f)

    version = manifest.get("version", "1.0")
    doc = Document(TEMPLATE_DOCX)

    # Footer: version + date
    footer_date = manifest.get("date") or date.today().isoformat()
    footer_text = f"Confusing White Wading Birds of North America — v{version} — {footer_date}"
    set_footer_all_sections(doc, footer_text)

    # Optional: add page numbers to footer (right-aligned, same footer line)
    for section in doc.sections:
        fp = section.footer.paragraphs[0]
        fp.add_run("    ")
        add_page_number_field(fp)

    # Process images from local files
    primary_for_thumbs = []

    for sp in manifest["species"]:
        name = sp["name"]
        slots = sp["slots"]

        for slot_name, slot in slots.items():
            file_path = slot.get("file")
            url = slot.get("url", "")
            caption = slot.get("caption", "")
            credit = slot.get("credit", "")
            token = f"{{{{IMG:{name}:{slot_name}}}}}"

            if not file_path or not os.path.exists(file_path):
                print(f"ERROR: Image file not found: {file_path}")
                continue

            # Convert image if needed (e.g., webp -> jpeg)
            img_path = prepare_image_for_docx(file_path)

            ok = replace_token_with_image(
                doc,
                token=token,
                image_path=img_path,
                width_in=IMG_WIDTH_LARGE_IN,
                caption=caption,
                credit=credit,
                url=url
            )
            if not ok:
                print(f"WARNING: Token not found in doc: {token}")

            if slot_name == "WHITE_PRIMARY":
                primary_for_thumbs.append((name, img_path))

    # Thumbnail key
    print(f"DEBUG: {len(primary_for_thumbs)} primary images for thumbnails")
    thumbs_ok = build_thumbnail_key(doc, primary_for_thumbs)
    if not thumbs_ok:
        print("WARNING: {{THUMBNAIL_KEY_HERE}} token not found; thumbnail key not inserted.")
    else:
        print("DEBUG: Thumbnail table inserted successfully")

    out_name = OUT_DOCX.format(version=version)
    doc.save(out_name)
    print(f"Saved: {out_name}")

if __name__ == "__main__":
    main()

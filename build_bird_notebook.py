from __future__ import annotations
import json
import os
import re
import hashlib
from datetime import date
from io import BytesIO

import requests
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

USER_AGENT = "BirdNotebookBuilder/1.0 (personal use)"

# -----------------------------
# Helpers
# -----------------------------
def safe_filename(url: str) -> str:
    h = hashlib.sha256(url.encode("utf-8")).hexdigest()[:16]
    ext = os.path.splitext(url.split("?")[0])[1].lower()
    if ext not in [".jpg", ".jpeg", ".png", ".webp"]:
        ext = ".jpg"
    return f"{h}{ext}"

def download_image(url: str, cache_dir: str) -> str:
    os.makedirs(cache_dir, exist_ok=True)
    fname = safe_filename(url)
    path = os.path.join(cache_dir, fname)
    if os.path.exists(path):
        return path

    # Follow redirects for Wikimedia URLs
    r = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=30, allow_redirects=True)
    r.raise_for_status()

    # Convert to JPEG/PNG friendly for DOCX if needed
    img = Image.open(BytesIO(r.content))
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")

    img.save(path, format="JPEG", quality=92)
    return path

def add_caption(paragraph, caption: str, credit: str):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run(caption)
    run.italic = True
    run.font.size = Pt(10)

    if credit:
        paragraph.add_run("\n")
        r2 = paragraph.add_run(credit)
        r2.font.size = Pt(8)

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
    from docx.oxml.ns import qn
    new_p = OxmlElement('w:p')
    paragraph._p.addnext(new_p)
    new_para = paragraph._element.getparent().xpath('//w:p')
    # Find and return the new paragraph object
    for para in paragraph._element.getparent().iterchildren():
        if para == new_p:
            from docx.text.paragraph import Paragraph
            return Paragraph(new_p, paragraph._parent)
    # Fallback: create a proper Paragraph object
    from docx.text.paragraph import Paragraph
    return Paragraph(new_p, paragraph._parent)

def replace_token_with_image(doc: Document, token: str, image_path: str, width_in: float, caption: str, credit: str):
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
            add_caption(cap_p, caption, credit)
            return True
    return False

def build_thumbnail_key(doc: Document, primary_images: list[tuple[str, str]]):
    """
    Replaces {{THUMBNAIL_KEY_HERE}} with a thumbnail table.
    primary_images: list of (species_name, image_path)
    """
    token = "{{THUMBNAIL_KEY_HERE}}"
    for p in doc.paragraphs:
        if p.text.strip() == token:
            p.text = ""
            # Create a table: 2 columns (thumb + name), N rows
            table = p._p.addnext(OxmlElement('w:tbl'))  # placeholder; we'll add via doc.add_table instead
            # python-docx can't add_table "at" an exact location cleanly;
            # easiest reliable method: add after token paragraph.
            after = insert_paragraph_after(p, "")
            tbl = doc.add_table(rows=len(primary_images), cols=2)
            for i, (sp, img_path) in enumerate(primary_images):
                cell_img = tbl.cell(i, 0).paragraphs[0]
                cell_img.add_run().add_picture(img_path, width=Inches(IMG_WIDTH_THUMB_IN))
                cell_txt = tbl.cell(i, 1).paragraphs[0]
                cell_txt.add_run(sp)

            # Move table near the token area by placing a note and leaving it directly after.
            after.add_run("")  # keeps spacing stable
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
    # If you prefer page numbers separate from footer text, adjust here.
    for section in doc.sections:
        fp = section.footer.paragraphs[0]
        fp.add_run("    ")
        add_page_number_field(fp)

    # Download and insert images
    primary_for_thumbs = []

    for sp in manifest["species"]:
        name = sp["name"]
        slots = sp["slots"]

        for slot_name, slot in slots.items():
            url = slot["url"]
            caption = slot.get("caption", "")
            credit = slot.get("credit", "")
            token = f"{{{{IMG:{name}:{slot_name}}}}}"

            img_path = download_image(url, CACHE_DIR)

            ok = replace_token_with_image(
                doc,
                token=token,
                image_path=img_path,
                width_in=IMG_WIDTH_LARGE_IN if slot_name == "WHITE_PRIMARY" else IMG_WIDTH_LARGE_IN,
                caption=caption,
                credit=credit
            )
            if not ok:
                print(f"WARNING: Token not found in doc: {token}")

            if slot_name == "WHITE_PRIMARY":
                primary_for_thumbs.append((name, img_path))

    # Thumbnail key
    thumbs_ok = build_thumbnail_key(doc, primary_for_thumbs)
    if not thumbs_ok:
        print("WARNING: {{THUMBNAIL_KEY_HERE}} token not found; thumbnail key not inserted.")

    out_name = OUT_DOCX.format(version=version)
    doc.save(out_name)
    print(f"Saved: {out_name}")

if __name__ == "__main__":
    main()

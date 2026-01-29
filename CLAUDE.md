# White Wading Birds Project

A document generator for identifying confusing white wading birds of North America.

## Project Structure

- `build_bird_notebook.py` - Script that inserts images into the Word template
- `birds_images_manifest.json` - Image paths, URLs, captions, and credits for 6 species
- `images/` - Local image files (18 total, 3 per species)
- `Confusing_White_Wading_Birds_Editable_TEMPLATE.docx` - Word template with placeholder tokens
- Output: `Confusing_White_Wading_Birds_v1.1.docx` (not committed to git)

## To Run

```bash
python3 build_bird_notebook.py
```

## Next Session TODO

1. **Run the script first** - Verify it still works before making changes
2. **Discuss layout changes** - Minor adjustments to document layout
3. **Discuss image sizes** - Tweak image dimensions as needed
4. **Thumbnail linking** - Possibly make thumbnails link to their corresponding sections in the document

## Dependencies

```bash
pip3 install requests Pillow "python-docx<1.0"
```

Note: Uses python-docx < 1.0 for Python 3.7 compatibility.

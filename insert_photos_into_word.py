from __future__ import annotations

"""Insert a folder of photos into the item rows of a quotation Word document.

Run with: py -m pip install python-docx
          py insert_photos_into_word.py
"""

from copy import deepcopy
from pathlib import Path
import re
import tkinter as tk
from tkinter import messagebox

from docx import Document
from docx.shared import Inches
from docx.oxml.ns import qn

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff"}
MAX_IMAGE_WIDTH_IN = 2.5
MAX_IMAGE_HEIGHT_IN = 1.35


def choose_inputs() -> tuple[Path, Path, Path] | None:
    desktop = Path.home() / "OneDrive" / "Desktop"
    if not desktop.exists():
        desktop = Path.home() / "Desktop"
    return (
        desktop / "RB- Nachinola.docx",
        desktop / "img",
        desktop / "RB.docx",
    )


def norm(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip().casefold()


def find_items_table(document: Document):
    for table in document.tables:
        if not table.rows:
            continue
        header = [norm(cell.text) for cell in table.rows[0].cells]
        if any("description of item" in value for value in header):
            desc_index = next(i for i, value in enumerate(header) if "description of item" in value)
            return table, desc_index
    raise ValueError("Could not find a table with a 'Description Of Item' heading.")


def description_rows(table, description_column: int):
    rows = []
    for row in list(table.rows)[1:]:
        if description_column >= len(row.cells):
            continue
        cells_text = " ".join(norm(cell.text) for cell in row.cells)
        if "total" in cells_text:
            break
        # Skip rows that have no serial number and no description; keep numbered blank items.
        first_text = norm(row.cells[0].text) if row.cells else ""
        if re.match(r"^\d+\.?$", first_text) or norm(row.cells[description_column].text):
            rows.append(row)
    return rows


def make_extra_item_row(table, description_column: int, serial_number: int):
    """Clone the last item row, inserting it immediately before a TOTAL row when present."""
    rows = description_rows(table, description_column)
    if not rows:
        raise ValueError("The item table has no item row to copy for additional photos.")
    cloned_xml = deepcopy(rows[-1]._tr)
    table._tbl.append(cloned_xml)
    from docx.table import _Row
    new_row = _Row(cloned_xml, table)
    # Move the cloned row before the TOTAL row, if there is one.
    for row in list(table.rows):
        if any("total" in norm(cell.text) for cell in row.cells):
            row._tr.addprevious(cloned_xml)
            break
    # Give the added row a clean serial-number cell and description cell.
    first = new_row.cells[0]
    for paragraph in list(first.paragraphs):
        paragraph._element.getparent().remove(paragraph._element)
    first.add_paragraph(f"{serial_number}.")
    desc = new_row.cells[description_column]
    clear_cell_photos(desc)
    return new_row


def clear_cell_photos(cell) -> None:
    # Remove inline/floating pictures but preserve all existing item text and formatting.
    for node in list(cell._tc.iter()):
        if node.tag in {qn("w:drawing"), qn("w:pict")}:
            parent = node.getparent()
            if parent is not None:
                parent.remove(node)


def sorted_photos(folder: Path) -> list[Path]:
    return sorted(
        (p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_EXTENSIONS),
        key=lambda p: p.name.casefold(),
    )


def add_photo(cell, photo: Path) -> None:
    paragraph = cell.add_paragraph()
    paragraph.paragraph_format.space_before = 0
    paragraph.paragraph_format.space_after = 0
    run = paragraph.add_run()
    run.add_picture(
        str(photo),
        width=Inches(MAX_IMAGE_WIDTH_IN),
        height=Inches(MAX_IMAGE_HEIGHT_IN),
    )
    # Keep the original image proportions while fitting within the available box.
    inline = run._r.xpath(".//wp:extent")
    if inline:
        # python-docx sets both width and height above; use image aspect ratio instead.
        inline_shape = run._r.xpath(".//wp:inline")
        if inline_shape:
            extent = inline_shape[0].find(qn("wp:extent"))
            if extent is not None:
                cx = int(extent.get("cx"))
                cy = int(extent.get("cy"))
                image = run._r.xpath(".//a:blip")
                if image:
                    # Recover the source dimensions through python-docx's image part.
                    rel_id = image[0].get(qn("r:embed"))
                    image_part = run.part.related_parts[rel_id]
                    ratio = image_part.image.width / image_part.image.height
                    max_w = int(Inches(MAX_IMAGE_WIDTH_IN))
                    max_h = int(Inches(MAX_IMAGE_HEIGHT_IN))
                    if max_w / max_h <= ratio:
                        final_cx, final_cy = max_w, int(max_w / ratio)
                    else:
                        final_cx, final_cy = int(max_h * ratio), max_h
                    extent.set("cx", str(final_cx))
                    extent.set("cy", str(final_cy))
                    for size in inline_shape[0].xpath(".//a:xfrm/a:ext"):
                        size.set("cx", str(final_cx))
                        size.set("cy", str(final_cy))


def fill_document(source_doc: Path, photo_folder: Path, output_doc: Path) -> int:
    if source_doc.resolve() == output_doc.resolve():
        raise ValueError("Choose a different output filename so the original Word file is preserved.")
    if not source_doc.is_file():
        raise FileNotFoundError(f"Word template not found: {source_doc}")
    if not photo_folder.is_dir():
        raise FileNotFoundError(f"Photo folder not found: {photo_folder}")
    photos = sorted_photos(photo_folder)
    if not photos:
        raise ValueError("No supported image files were found in the selected folder.")

    document = Document(str(source_doc))
    table, description_column = find_items_table(document)
    items = description_rows(table, description_column)
    while len(items) < len(photos):
        make_extra_item_row(table, description_column, len(items) + 1)
        items = description_rows(table, description_column)

    # Clear template/sample photos throughout the item's description cells.
    for row in items:
        clear_cell_photos(row.cells[description_column])

    for row, photo in zip(items, photos):
        add_photo(row.cells[description_column], photo)

    output_doc.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(output_doc))
    return len(photos)


def main() -> None:
    try:
        selections = choose_inputs()
        if selections is None:
            return
        source_doc, photo_folder, output_doc = selections
        count = fill_document(source_doc, photo_folder, output_doc)
        messagebox.showinfo(
            "Photos added",
            f"Added {count} photo(s) to:\n{output_doc}",
        )
    except Exception as exc:
        messagebox.showerror("Could not add photos", str(exc))


if __name__ == "__main__":
    main()


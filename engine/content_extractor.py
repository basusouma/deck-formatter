"""Extract the *content* of a formattable .pptx as JSON, styling stripped.

Per slide it reports the title, body bullets [{text, level}], tables, image
filenames, and speaker notes. Embedded images are written out to a media
directory passed as an argument so the builder can re-place them later.

Usage:
    python engine/content_extractor.py <deck.pptx> <media_dir>
"""

import json
import os
import sys

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def _title_shape(slide):
    """The slide's title placeholder, or None."""
    try:
        return slide.shapes.title
    except (KeyError, AttributeError):
        return None


def _body_paragraphs(text_frame):
    paras = []
    for p in text_frame.paragraphs:
        text = "".join(run.text for run in p.runs) or p.text
        if text.strip() == "":
            continue
        paras.append({"text": text, "level": p.level})
    return paras


def _table_rows(table):
    return [[cell.text for cell in row.cells] for row in table.rows]


def extract_slide(slide, slide_index, media_dir):
    title_shape = _title_shape(slide)
    title = title_shape.text if title_shape is not None else None

    body = []
    tables = []
    images = []

    for shape_index, shape in enumerate(slide.shapes):
        if title_shape is not None and shape == title_shape:
            continue

        if shape.has_table:
            tables.append(_table_rows(shape.table))
            continue

        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            image = shape.image
            ext = image.ext
            filename = f"slide{slide_index + 1}_img{shape_index}.{ext}"
            with open(os.path.join(media_dir, filename), "wb") as fh:
                fh.write(image.blob)
            images.append(filename)
            continue

        if shape.has_text_frame:
            body.extend(_body_paragraphs(shape.text_frame))

    notes = None
    if slide.has_notes_slide:
        notes_text = slide.notes_slide.notes_text_frame.text
        notes = notes_text if notes_text.strip() else None

    return {
        "index": slide_index,
        "title": title,
        "body": body,
        "tables": tables,
        "images": images,
        "notes": notes,
    }


def extract(path, media_dir):
    os.makedirs(media_dir, exist_ok=True)
    prs = Presentation(path)
    slides = [extract_slide(s, i, media_dir) for i, s in enumerate(prs.slides)]
    return {"media_dir": media_dir, "slides": slides}


def main():
    if len(sys.argv) != 3:
        sys.exit("usage: python engine/content_extractor.py <deck.pptx> <media_dir>")
    print(json.dumps(extract(sys.argv[1], sys.argv[2]), indent=2))


if __name__ == "__main__":
    main()

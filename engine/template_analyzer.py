"""Analyze a reference .pptx and emit its "look" as JSON.

Reports the slide size, the theme's major/minor fonts and color scheme
(read straight from ppt/theme/theme1.xml with lxml), and every slide layout
flattened across all masters with a stable global index plus each layout's
placeholders (idx, type, name).

Usage:
    python engine/template_analyzer.py <reference.pptx>
"""

import json
import sys
import zipfile

from lxml import etree
from pptx import Presentation

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"a": A}
EMU_PER_INCH = 914400


def _color_value(clr_parent):
    """Return a hex/string color from an a:dk1/a:accent1/... element."""
    child = clr_parent[0] if len(clr_parent) else None
    if child is None:
        return None
    tag = etree.QName(child).localname
    if tag == "srgbClr":
        return child.get("val")
    if tag == "sysClr":
        # sysClr carries the resolved value in lastClr (e.g. window -> FFFFFF)
        return child.get("lastClr") or child.get("val")
    return child.get("val")


def read_theme(path):
    """Pull font scheme + color scheme out of ppt/theme/theme1.xml via lxml."""
    with zipfile.ZipFile(path) as z:
        theme_xml = z.read("ppt/theme/theme1.xml")
    root = etree.fromstring(theme_xml)

    def font_of(which):  # which = "major" or "minor"
        latin = root.find(f".//a:fontScheme/a:{which}Font/a:latin", NS)
        return latin.get("typeface") if latin is not None else None

    colors = {}
    clr_scheme = root.find(".//a:clrScheme", NS)
    if clr_scheme is not None:
        for child in clr_scheme:
            name = etree.QName(child).localname  # dk1, lt1, accent1, hlink, ...
            colors[name] = _color_value(child)

    scheme_name_el = root
    return {
        "scheme_name": root.get("name"),
        "fonts": {"major_latin": font_of("major"), "minor_latin": font_of("minor")},
        "colors": colors,
    }


def read_layouts(prs):
    """Flatten every layout across every master into one indexed list."""
    layouts = []
    global_index = 0
    for m_idx, master in enumerate(prs.slide_masters):
        for layout in master.slide_layouts:
            placeholders = []
            for ph in layout.placeholders:
                pf = ph.placeholder_format
                placeholders.append(
                    {
                        "idx": pf.idx,
                        "type": str(pf.type) if pf.type is not None else None,
                        "name": ph.name,
                    }
                )
            layouts.append(
                {
                    "global_index": global_index,
                    "master_index": m_idx,
                    "name": layout.name,
                    "placeholders": placeholders,
                }
            )
            global_index += 1
    return layouts


def analyze(path):
    prs = Presentation(path)
    return {
        "slide_size": {
            "width_emu": prs.slide_width,
            "height_emu": prs.slide_height,
            "width_in": round(prs.slide_width / EMU_PER_INCH, 3),
            "height_in": round(prs.slide_height / EMU_PER_INCH, 3),
        },
        "theme": read_theme(path),
        "layouts": read_layouts(prs),
    }


def main():
    if len(sys.argv) != 2:
        sys.exit("usage: python engine/template_analyzer.py <reference.pptx>")
    print(json.dumps(analyze(sys.argv[1]), indent=2))


if __name__ == "__main__":
    main()

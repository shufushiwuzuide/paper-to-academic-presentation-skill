"""Read-only inventory of genuine PowerPoint layouts, placeholders and starting-deck objects."""
from pathlib import Path
import argparse, hashlib, zipfile, xml.etree.ElementTree as ET
from deck_lib import save_json
try:
    import pptx
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
except ImportError as exc:
    Presentation = None; pptx = None
    DEPENDENCY_ERROR = str(exc)


def inspect(path):
    path = Path(path)
    if path.suffix.lower() != ".pptx" or not path.is_file(): raise ValueError("inspect requires an actual editable .pptx file")
    if Presentation is None: raise RuntimeError("python-pptx required: " + DEPENDENCY_ERROR)
    prs = Presentation(str(path))
    layouts = []
    for index, layout in enumerate(prs.slide_layouts):
        placeholders = []
        for shape in layout.placeholders:
            kind = shape.placeholder_format.type
            size = None
            for element in shape._element.iter():
                if element.tag.endswith(("defRPr", "endParaRPr", "rPr")) and element.get("sz"):
                    size = int(element.get("sz")) / 100; break
            placeholders.append({"index": int(shape.placeholder_format.idx), "placeholder_type": str(kind), "name": shape.name,
                                 "rect_emu": [shape.left, shape.top, shape.width, shape.height], "explicit_font_size_pt": size})
        layouts.append({"index": index, "name": layout.name, "placeholders": placeholders,
                        "has_title": any(p.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE) for p in layout.placeholders),
                        "has_body": any(p.placeholder_format.type not in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER) for p in layout.placeholders)})
    slides = []
    for number, slide in enumerate(prs.slides, 1):
        shapes = [{"name": shape.name, "shape_type": str(shape.shape_type), "rect_emu": [shape.left, shape.top, shape.width, shape.height],
                   "text": shape.text if getattr(shape, "has_text_frame", False) else None,
                   "picture": shape.shape_type == 13} for shape in slide.shapes]
        slides.append({"number": number, "layout": slide.slide_layout.name, "shape_count": len(shapes), "shapes": shapes})
    fonts = []
    with zipfile.ZipFile(path) as package:
        for name in package.namelist():
            if name.startswith("ppt/theme/") and name.endswith(".xml"):
                root = ET.fromstring(package.read(name))
                for element in root.iter():
                    if element.tag.endswith(("latin", "ea", "cs")) and element.get("typeface"):
                        fonts.append({"theme": name, "kind": element.tag.rsplit("}", 1)[-1], "typeface": element.get("typeface")})
    return {"path": str(path), "sha256": hashlib.sha256(path.read_bytes()).hexdigest(), "python_pptx_version": pptx.__version__,
            "width_emu": int(prs.slide_width), "height_emu": int(prs.slide_height), "slide_count": len(prs.slides),
            "layout_count": len(layouts), "layouts": layouts, "starting_slides": slides, "theme_font_declarations": fonts,
            "note": "reading only; no master/layout or starting slide is rewritten. If slide_count>0 for a starting deck, use edit_deck.py rather than dropping slides."}


def main():
    ap = argparse.ArgumentParser(description="Inspect real template layouts and editable shapes before choosing template_layout or edit targets.")
    ap.add_argument("pptx"); ap.add_argument("--out", required=True)
    args = ap.parse_args()
    try: result = inspect(args.pptx)
    except Exception as exc:
        save_json(args.out, {"status": "error", "path": args.pptx, "error": str(exc)})
        print(type(exc).__name__ + ": " + str(exc)); return 2
    save_json(args.out, result)
    print("status ok slides", result["slide_count"], "layouts", result["layout_count"], "report", args.out)
    for layout in result["layouts"]: print(layout["index"], layout["name"], "title", layout["has_title"], "body", layout["has_body"])
    return 0


if __name__ == "__main__": raise SystemExit(main())

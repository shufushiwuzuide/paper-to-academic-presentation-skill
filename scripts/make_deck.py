"""Create a native editable PPTX from evidence-bound page models, preserving template masters."""
from pathlib import Path
import argparse, hashlib, json, math, zipfile, xml.etree.ElementTree as ET
from deck_lib import (ROOT, load_json, save_json, report, source_path, claim_text, complete_model,
                      add_notes, footer_text, normalize_pptx, set_stable_properties)
try:
    from pptx import Presentation
    from pptx.util import Pt, Inches
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.enum.text import MSO_AUTO_SIZE
    from PIL import Image
except ImportError as exc:
    Presentation = None; DEPENDENCY_ERROR = str(exc)


def in_(emu): return float(emu) / 914400
def pt(emu): return float(emu) / 12700
def rect(shape): return [int(shape.left), int(shape.top), int(shape.width), int(shape.height)]


def layout_title(layout):
    return next((p for p in layout.placeholders if p.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)), None)


def body_placeholder(slide):
    for shape in slide.placeholders:
        kind = shape.placeholder_format.type
        if kind in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE):
            return shape
    return None


def select_layout(prs, model_slide):
    preferred = model_slide.get("template_layout")
    layouts = list(prs.slide_layouts)
    if preferred is not None:
        if isinstance(preferred, int) and not isinstance(preferred, bool) and 0 <= preferred < len(layouts):
            selected = layouts[preferred]
            if layout_title(selected) is not None and body_placeholder(selected) is not None: return selected
            raise ValueError("selected layout lacks the required title or body placeholder: " + str(preferred))
        if isinstance(preferred, str):
            for layout in layouts:
                if layout.name == preferred:
                    if layout_title(layout) is not None and body_placeholder(layout) is not None: return layout
                    raise ValueError("named layout has insufficient placeholders: " + preferred)
            raise ValueError("template_layout not found; inspect actual layout names: " + preferred)
    nominated = []
    for layout in layouts:
        if layout_title(layout) is None or body_placeholder(layout) is None: continue
        score = 0
        if model_slide.get("role") == "title":
            score += 2 if any(p.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE for p in layout.placeholders) else 0
        if any(p.placeholder_format.type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT) for p in layout.placeholders): score += 1 if model_slide.get("role") == "title" else 2
        nominated.append((score, -layouts.index(layout), layout))
    if not nominated: raise ValueError("no template layout has both a title and an editable body/subtitle; inspect layouts or use source-preserving edits")
    return max(nominated, key=lambda item: (item[0], item[1]))[2]


def required_lines(text, width_emu, font_size):
    width_pt = max(20, pt(width_emu) - 14)
    cap = max(8, int(width_pt / font_size * 1.75))
    count = 0
    for line in str(text).splitlines() or [""]:
        units = sum(2 if ord(c) > 255 else 0.94 if c.isupper() else 1 for c in line)
        count += max(1, math.ceil(units / cap))
    return count


def template_font_size(slide, shape, minimum):
    # Reading paragraph.font through python-pptx may add an empty default-style
    # element. Only the new slide may be mutated, never a master/layout.
    candidates = [shape]
    try:
        candidates += [ph for ph in slide.slide_layout.placeholders if ph.placeholder_format.idx == shape.placeholder_format.idx]
    except AttributeError: pass
    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    for item in candidates:
        for element in item._element.iter():
            if element.tag in ("{" + ns + "}defRPr", "{" + ns + "}endParaRPr", "{" + ns + "}rPr"):
                size = element.get("sz")
                if size:
                    return max(minimum, int(size) / 100)
    ph_type = item.placeholder_format.type
    style_name = "titleStyle" if ph_type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE) else "bodyStyle"
    master = getattr(slide.slide_layout, "slide_master", None) or slide.slide_layout.part.slide_master
    for element in master._element.iter():
        if element.tag.endswith("}" + style_name):
            for style in element.iter():
                if style.tag.endswith("defRPr") and style.get("sz"):
                    return max(minimum, int(style.get("sz")) / 100)
    return minimum


def original_footer_rects(slide, ignored=()):
    view = []
    for shape in slide.shapes:
        if shape in ignored or not shape.is_placeholder: continue
        if shape.placeholder_format.type in (PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER):
            view.append(rect(shape))
    inherited_height = slide.part.package.presentation_part.presentation.slide_height
    for shape in slide.slide_layout.shapes:
        if shape.is_placeholder:
            if shape.placeholder_format.type not in (PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER): continue
        elif shape.top is None or int(shape.top) < int(inherited_height) * 0.86:
            continue
        bounds = rect(shape)
        if bounds not in view: view.append(bounds)
    return view


def footer_for(slide, model_slide, ignored=()):
    for shape in slide.shapes:
        if shape.name == "sb-source-footer":
            for element in shape._element.getparent(),:
                element.remove(shape._element)
            break
    view = original_footer_rects(slide, ignored)
    h = int(Inches(0.43)); top = min([r[1] - Inches(0.04) for r in view] + [slide.part.package.presentation_part.presentation.slide_height - Inches(0.52)])
    left = Inches(0.45); width = slide.part.package.presentation_part.presentation.slide_width - Inches(0.9)
    shape = slide.shapes.add_textbox(left, top, width, h); shape.name = "sb-source-footer"
    tf = shape.text_frame; tf.text = footer_text(model_slide); tf.word_wrap = True; tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Pt(1)
    for p in tf.paragraphs: p.font.size = Pt(11)
    return rect(shape)


def body_sizes(slide, body):
    base_size = template_font_size(slide, body, 18)
    return base_size, max(21, base_size + 2)


def estimate_body(model_slide, body, base_size, main_size):
    """Points the page takeaway plus its supporting claims need at the current width."""
    needed = required_lines(model_slide["claim"], body.width, main_size) * main_size * 1.18 + 12
    item_size = max(base_size, 19 if model_slide.get("layout") == "metrics" else 18)
    for item in model_slide.get("claims", []):
        text = claim_text(item) + " [" + item["eid"] + "]"
        needed += required_lines(text, body.width, item_size) * item_size * 1.18 + 8
    return needed, item_size


def set_placeholder_text(slide, model_slide, body, footer_bottom):
    tf = body.text_frame; tf.clear(); tf.word_wrap = True; tf.auto_size = MSO_AUTO_SIZE.NONE
    base_size, main_size = body_sizes(slide, body)
    p = tf.paragraphs[0]; p.text = model_slide["claim"]; p.font.size = Pt(main_size); p.font.bold = True; p.space_after = Pt(12)
    needed, item_size = estimate_body(model_slide, body, base_size, main_size)
    for item in model_slide.get("claims", []):
        p = tf.add_paragraph(); text = claim_text(item) + " [" + item["eid"] + "]"; p.text = text
        p.font.size = Pt(item_size)
        p.space_after = Pt(8); p.level = 0
    available = footer_bottom - body.top - Inches(0.05)
    if needed * 12700 > available:
        raise ValueError(f"slide {model_slide['id']}: estimated body text requires {needed:.0f}pt but only {pt(available):.0f}pt; split or shorten, do not autofit below 18pt")
    body.height = int(available)
    body.name = "sb-body-" + model_slide["id"]
    return {"frame": rect(body), "estimated_points": round(needed, 1), "template_body_font_pt": base_size, "primary_claim_font_pt": main_size, "minimum_font_pt": 18, "autofit": False}


def insert_asset(slide, asset, box):
    path = asset.get("resolved_path") or asset.get("path")
    with Image.open(path) as image: iw, ih = image.size
    x, y, w, h = box; caption_h = Inches(0.39); gap = Inches(0.04)
    # Centre the picture together with its own caption, so a caption never floats
    # away from the figure when the aspect ratio leaves slack in the column.
    scale = min(w / iw, (h - caption_h - gap) / ih)
    pw, ph = int(iw * scale), int(ih * scale)
    block_h = ph + gap + caption_h
    top = y + max(0, int((h - block_h) / 2))
    picture = slide.shapes.add_picture(path, x + int((w - pw) / 2), top, width=pw, height=ph)
    picture.name = "sb-asset-" + asset["id"]
    caption = slide.shapes.add_textbox(x, top + ph + gap, w, caption_h)
    caption.name = "sb-caption-" + asset["id"]
    label = "示意图（非实验数据）" if asset.get("kind") == "schematic" else asset.get("kind")
    cap_text = f"[{asset['id']}] {label} | {asset['evidence']['source']} | {asset['evidence']['locator']}"
    caption.text_frame.text = cap_text; caption.text_frame.word_wrap = True; caption.text_frame.margin_top = caption.text_frame.margin_bottom = Pt(0)
    for p in caption.text_frame.paragraphs: p.font.size = Pt(11)
    return {"asset_id": asset["id"], "picture_rect": rect(picture), "source_sha256": asset.get("sha256")}


def insert_table(slide, table, box, slide_id):
    x, y, w, h = box; rows = table["rows"]; cols = table["columns"]
    # Row heights step down from comfortable to compact before the page is refused,
    # because a table that merely needs tighter rows is not a reason to drop data.
    line_need = []
    for row in rows:
        lines = max(required_lines(cell, int(w / len(cols)), 14) for cell in row["cells"])
        line_need.append(int((lines * 14 * 1.22 + 8) * 12700))
    chosen = None
    for header_in, min_row_in in ((0.49, 0.46), (0.45, 0.40), (0.42, 0.34), (0.40, 0.30)):
        heights = [Inches(header_in)] + [max(Inches(min_row_in), need) for need in line_need]
        if sum(heights) <= h:
            chosen = heights; break
    if chosen is None:
        fit_rows = max(0, int((h - Inches(0.40)) // max(Inches(0.30), max(line_need or [0]))))
        raise ValueError(f"slide {slide_id}: {len(rows)} data rows need more height than the remaining page area; "
                         f"about {fit_rows} rows fit here — reduce rows, split the table, or move it to backup")
    row_heights = chosen
    shape = slide.shapes.add_table(len(rows) + 1, len(cols), x, y, w, int(sum(row_heights)))
    shape.name = "sb-table-" + slide_id
    for row_index in range(len(rows) + 1):
        shape.table.rows[row_index].height = int(row_heights[row_index])
        for column_index in range(len(cols)):
            cell = shape.table.cell(row_index, column_index); cell.margin_left = cell.margin_right = Pt(4)
            cell.text = cols[column_index] if row_index == 0 else rows[row_index - 1]["cells"][column_index]
            cell.text_frame.word_wrap = True; cell.text_frame.auto_size = MSO_AUTO_SIZE.NONE
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.size = Pt(14); paragraph.font.bold = row_index == 0
    return {"table": shape.name, "frame": rect(shape), "rows": len(rows), "editable": True}


def pin_geometry(shape, where):
    """Materialise the resolved placeholder rect onto the slide shape.

    A layout placeholder may inherit its position/size, so the slide shape carries
    no <a:xfrm>. Writing only one dimension then creates a fresh <a:ext cx="0"> and
    silently collapses the other one (PowerPoint renders a zero-width text column).
    Writing all four values first keeps the inherited extent intact.
    """
    left, top, width, height = shape.left, shape.top, shape.width, shape.height
    if None in (left, top, width, height) or int(width) <= 0 or int(height) <= 0:
        raise ValueError("cannot resolve placeholder geometry for " + where +
                         "; template layout/master must define a positive extent")
    shape.left, shape.top = int(left), int(top)
    shape.width, shape.height = int(width), int(height)


def render_slide(slide, model_slide):
    title = slide.shapes.title
    body = body_placeholder(slide)
    if title is None or body is None: raise ValueError("template must provide title and body/subtitle placeholders: " + model_slide["id"])
    pin_geometry(title, "title of " + model_slide["id"])
    pin_geometry(body, "body of " + model_slide["id"])
    title.text_frame.word_wrap = True; title.text_frame.auto_size = MSO_AUTO_SIZE.NONE
    title.text_frame.text = model_slide["title"]
    for p in title.text_frame.paragraphs: p.font.size = Pt(template_font_size(slide, title, 28))
    if required_lines(model_slide["title"], title.width, title.text_frame.paragraphs[0].font.size.pt) > min(2, max(1, int(pt(title.height) / (title.text_frame.paragraphs[0].font.size.pt * 1.18)))):
        raise ValueError("slide " + model_slide["id"] + ": title occupies more than two template lines; shorten the topic label")
    title.name = "sb-title-" + model_slide["id"]
    if model_slide.get("role") == "title":
        body.text_frame.word_wrap = True; body.text_frame.auto_size = MSO_AUTO_SIZE.NONE
        body.text_frame.text = model_slide["claim"] + "\n" + model_slide.get("paper_citation", "")
        cover_size = template_font_size(slide, body, 18)
        for p in body.text_frame.paragraphs: p.font.size = Pt(cover_size if p == body.text_frame.paragraphs[0] else 18)
        needed = (required_lines(model_slide["claim"], body.width, cover_size) * cover_size * 1.18
                  + sum(required_lines(p.text, body.width, 18) * 18 * 1.18 for p in body.text_frame.paragraphs[1:]) + 8)
        margins = pt(body.text_frame.margin_top) + pt(body.text_frame.margin_bottom)
        if needed + margins > pt(body.height):
            raise ValueError("cover claim/citation exceed assigned subtitle frame; shorten cover citation and keep full references in notes")
        body.name = "sb-body-" + model_slide["id"]
        checks = {"frame": rect(body), "estimated_points": round(needed + margins, 1), "template_body_font_pt": cover_size, "citation_font_pt": 18}
    footer = footer_for(slide, model_slide, ignored=(title, body))
    frame = rect(body)
    bottom = footer[1] - Inches(0.06)
    if frame[1] >= bottom: raise ValueError("slide " + model_slide["id"] + ": source footer collides with template body")
    assets = model_slide.get("assets", [])
    gap = Inches(0.22)
    image_share = None
    if assets and model_slide.get("role") != "title":
        # The visual gets as much width as the page text can spare: try the widest
        # image share first and step down until the takeaway plus claims fit the
        # remaining text column, instead of overflowing a fixed split.
        base_size, main_size = body_sizes(slide, body)
        margins = pt(body.text_frame.margin_top) + pt(body.text_frame.margin_bottom)
        available_pt = pt(bottom - body.top) - 4
        candidates = (0.64, 0.56, 0.48, 0.40) if len(assets) == 1 else (0.60, 0.52, 0.44, 0.36)
        chosen = None
        for share in candidates:
            trial_w = int(frame[2] * share)
            body.left = int(frame[0] + trial_w + gap)
            body.width = int(frame[2] - trial_w - gap)
            need_pt, _ = estimate_body(model_slide, body, base_size, main_size)
            if need_pt + margins <= available_pt:
                chosen = (share, trial_w, need_pt); break
        if chosen is None:
            raise ValueError("slide " + model_slide["id"] + ": text needs " + str(round(available_pt)) +
                             "pt even at the smallest image share; move a visual to backup or shorten the claim")
        image_share, image_w, need_pt = chosen
        image_area = [frame[0], frame[1], image_w, bottom - frame[1]]
        images = []
        if len(assets) == 1: boxes = [image_area]
        else: boxes = [[image_area[0] + j * int((image_w + gap) / 2), image_area[1], int((image_w - gap) / 2), image_area[3]] for j in range(2)]
        for asset, box in zip(assets, boxes): images.append(insert_asset(slide, asset, box))
    else: images = []
    if model_slide.get("role") != "title":
        checks = set_placeholder_text(slide, model_slide, body, bottom)
        if image_share is not None: checks["image_share"] = image_share
    if model_slide.get("table"):
        if assets: raise ValueError("slide " + model_slide["id"] + ": table+images is not supported in the minimal template; split by claim")
        body.width = frame[2]; body.left = frame[0]
        # Reuse the one-time font/claim calculation; re-reading a populated body as a template would inflate sizes.
        est = checks["estimated_points"] * 12700
        body.height = int(max(Inches(0.8), est + Inches(0.05)))
        table_box = [body.left, body.top + body.height + Inches(0.04), body.width, bottom - body.top - body.height - Inches(0.04)]
        checks["table"] = insert_table(slide, model_slide["table"], table_box, model_slide["id"])
    evidence_count = add_notes(slide, model_slide)
    return {"id": model_slide["id"], "template_layout": slide.slide_layout.name, "title_rect": rect(title), "body_rect": rect(body),
            "source_footer_rect": footer, "original_footer_rects": original_footer_rects(slide, (title, body)),
            "image_placements": images, "text_layout": checks, "evidence_records_in_notes": evidence_count,
            "notes_chars": len(slide.notes_slide.notes_text_frame.text), "template_master_preserved": True}


def protected_template_hashes(path):
    if not path: return {}
    with zipfile.ZipFile(path) as archive:
        return {name: hashlib.sha256(archive.read(name)).hexdigest() for name in archive.namelist()
                if name.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/notesMasters/", "ppt/theme/"))}


def template_integrity(template, output):
    before = protected_template_hashes(template); after = protected_template_hashes(output)
    missing = sorted(set(before) - set(after))
    changed = sorted(name for name in before if name in after and before[name] != after[name])
    extras = set(after) - set(before); permitted = set()
    notes_master_added = False
    if not any(name.startswith("ppt/notesMasters/") for name in before):
        with zipfile.ZipFile(output) as package:
            for name in extras:
                if name.startswith("ppt/notesMasters/"):
                    permitted.add(name)
                    if name.endswith(".xml") and "_rels" not in name: notes_master_added = True
                if name.startswith("ppt/notesMasters/_rels/"):
                    rels = ET.fromstring(package.read(name))
                    for rel in rels:
                        if str(rel.get("Type", "")).endswith("/theme") and rel.get("TargetMode") != "External":
                            import posixpath
                            permitted.add(posixpath.normpath(posixpath.join("ppt/notesMasters", rel.get("Target", ""))))
    unexpected = sorted(extras - permitted)
    return {"existing_master_layout_theme_notes_parts_identical": not missing and not changed, "unchanged": not missing and not changed and not unexpected,
            "missing_parts": missing, "changed_parts": changed, "unexpected_parts": unexpected,
            "notes_master_added": notes_master_added, "new_notes_infrastructure": sorted(extras), "compared_original_parts": len(before)}


def export_layout_preview(model, out):
    ns = "http://www.w3.org/2000/svg"; root = ET.Element("svg", {"xmlns": ns, "width": "1200", "height": str(max(760, 700 * len(model.get("slides", [])) + 70)), "viewBox": f"0 0 1200 {max(760,700*len(model.get('slides',[]))+70)}"})
    ET.SubElement(root, "text", {"x": "36", "y": "36", "font-size": "18", "font-family": "Arial,Microsoft YaHei"}).text = "Layout-only preview from page model — NOT an Office render. Synthetic example only."
    for i, slide in enumerate(model.get("slides", [])):
        y = 60 + i * 700
        ET.SubElement(root, "rect", {"x": "30", "y": str(y), "width": "1140", "height": "670", "fill": "white", "stroke": "#708090"})
        ET.SubElement(root, "text", {"x": "65", "y": str(y + 55), "font-size": "21", "font-family": "Arial"}).text = f"{i+1} | {slide.get('role','slide')} | {slide.get('id','')}"
        ET.SubElement(root, "text", {"x": "65", "y": str(y + 120), "font-size": "34", "font-family": "Arial,Microsoft YaHei"}).text = slide.get("title", "")[:85]
        ET.SubElement(root, "rect", {"x": "65", "y": str(y + 170), "width": "1010", "height": "85", "fill": "#edf3f8"})
        ET.SubElement(root, "text", {"x": "80", "y": str(y + 220), "font-size": "24", "font-family": "Arial,Microsoft YaHei"}).text = slide.get("claim", "")[:110]
        for j, item in enumerate(slide.get("claims", [])):
            ET.SubElement(root, "text", {"x": "95", "y": str(y + 325 + j * 70), "font-size": "21", "font-family": "Arial,Microsoft YaHei"}).text = "• " + claim_text(item)[:110] + " [" + item["eid"] + "]"
        for asset in slide.get("assets", []):
            ET.SubElement(root, "text", {"x": "95", "y": str(y + 565), "font-size": "18", "font-family": "Arial"}).text = "Source visual placeholder in layout preview: " + asset["id"]
        ET.SubElement(root, "text", {"x": "65", "y": str(y + 640), "font-size": "16", "font-family": "Arial,Microsoft YaHei", "fill": "#555"}).text = footer_text(slide)[:160]
    out = Path(out); out.parent.mkdir(parents=True, exist_ok=True)
    ET.ElementTree(root).write(out, encoding="utf-8", xml_declaration=True)
    return str(out)


def build(model, model_file, output, preview=None):
    if Presentation is None: raise RuntimeError("python-pptx 1.0.2 and Pillow are required: " + DEPENDENCY_ERROR)
    checked = report(model, model_file)
    if checked["status"] != "pass": raise ValueError("model preflight failed: " + json.dumps(checked["errors"], ensure_ascii=False))
    template = source_path(model.get("template_path"), model_file) if model.get("template_path") else None
    if model.get("assets"): pass
    if model.get("base_deck_path"):
        raise ValueError("this invocation is deck creation; use edit_deck.py for a source-preserving update of a starting deck")
    prs = Presentation(template) if template else Presentation()
    if len(prs.slides): raise ValueError("template contains existing slides; use edit_deck.py rather than silently dropping user slides")
    output = Path(output)
    if template and Path(template).resolve() == output.resolve(): raise ValueError("never overwrite the original template")
    model = complete_model(model)
    geometry = []
    for slide in model["slides"]:
        geometry.append(render_slide(prs.slides.add_slide(select_layout(prs, slide)), slide))
    set_stable_properties(prs); prs.core_properties.title = model["title"]; prs.core_properties.subject = "Source-bound academic presentation"
    output.parent.mkdir(parents=True, exist_ok=True)
    temp = output.with_suffix(output.suffix + ".staging")
    prs.save(temp); normalize_pptx(temp, output); temp.unlink()
    integrity = template_integrity(template, str(output)) if template else {}
    same = integrity.get("unchanged") if template else None
    if template and not same: raise RuntimeError("template master/layout/theme bytes changed or unexpected parts introduced: " + json.dumps(integrity))
    if preview: export_layout_preview(model, preview)
    result = {"status": "ok", "pptx": str(output), "slides": geometry, "template_path": template,
              "template_master_layout_theme_identical": same if template else None,
              "template_integrity": integrity,
              "slide_width_emu": int(prs.slide_width), "slide_height_emu": int(prs.slide_height),
              "pptx_sha256": hashlib.sha256(output.read_bytes()).hexdigest(), "layout_preview": str(preview) if preview else None,
              "scope": "native PPTX generated; layout-only preview is not an Office/PDF render"}
    return result


def main():
    ap = argparse.ArgumentParser(description="Generate editable template-based PPTX with notes and claim-level source locators.")
    ap.add_argument("model"); ap.add_argument("--out", required=True); ap.add_argument("--report", required=True); ap.add_argument("--layout-preview")
    args = ap.parse_args()
    try: result = build(load_json(args.model), args.model, args.out, args.layout_preview)
    except Exception as exc:
        save_json(args.report, {"status": "error", "type": type(exc).__name__, "error": str(exc), "pptx": None})
        print(type(exc).__name__ + ": " + str(exc)); return 2
    save_json(args.report, result); print("status", result["status"], "pptx", result["pptx"], "slides", len(result["slides"])); return 0


if __name__ == "__main__": raise SystemExit(main())

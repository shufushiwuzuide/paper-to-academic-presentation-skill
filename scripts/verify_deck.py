"""Independently read back the actual PPTX package and its page/notes relationships."""
from pathlib import Path
import argparse, hashlib, re, json
from deck_lib import load_json, save_json, claim_text, source_path, footer_text, complete_model
from make_deck import protected_template_hashes, template_integrity, rect, in_
try:
    from pptx import Presentation
except ImportError: Presentation = None

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def named(slide, name):
    return next((s for s in slide.shapes if s.name == name), None)


def find_error(checks, code, slide, message): checks.append({"status": "fail", "check": code, "slide": slide, "detail": message})


def resolve_slide(prs, wanted):
    """Use the original page number for a supplied starting deck, or generated identity."""
    number = wanted.get("source_slide_number")
    if number is not None:
        if not isinstance(number, int) or isinstance(number, bool) or not 1 <= number <= len(prs.slides):
            return None
        return prs.slides[number - 1]
    return next((s for s in prs.slides if named(s, "sb-title-" + wanted["id"]) is not None), None)


def target_shape(slide, original_name, generated_name):
    return named(slide, original_name) if original_name else named(slide, generated_name)


def verify(model, deck_path, template=None, allow_extra=False):
    model = complete_model(model)
    checks = []
    if Presentation is None:
        return {"status": "fail", "checks": [{"status": "fail", "check": "dependency", "detail": "python-pptx 1.0.2 required for package readback"}]}
    try: prs = Presentation(str(deck_path))
    except Exception as exc: return {"status": "fail", "checks": [{"status": "fail", "check": "open_pptx", "detail": str(exc)}]}
    checks.append({"status": "pass" if deck_path.suffix.lower() == ".pptx" else "fail", "check": "native_pptx"})
    if len(prs.slides) != len(model["slides"]) and not allow_extra: find_error(checks, "slide_count", None, f"model={len(model['slides'])}, actual={len(prs.slides)}")
    else: checks.append({"status": "pass", "check": "slide_count", "expected": len(model["slides"]), "actual": len(prs.slides)})
    slide_map = {}
    for i, wanted in enumerate(model["slides"]):
        actual = resolve_slide(prs, wanted)
        if actual is None:
            find_error(checks, "matching_native_slide", wanted["id"], "map source_slide_number and original shape names, or use a generated sb-title identity"); continue
        slide_map[wanted["id"]] = i
        title = target_shape(actual, wanted.get("title_shape_name"), "sb-title-" + wanted["id"])
        body = target_shape(actual, wanted.get("body_shape_name"), "sb-body-" + wanted["id"])
        managed_names = {shape.name for shape in (title, body) if shape is not None}
        for kind, shape in (("title", title), ("body", body)):
            if shape is None:
                find_error(checks, "mapped_shape_missing", wanted["id"], kind + " shape was not found on the mapped slide")
        texts = "\n".join(s.text for s in actual.shapes if getattr(s, "has_text_frame", False))
        if wanted["title"] not in texts or wanted["claim"] not in texts: find_error(checks, "title_or_claim_text", wanted["id"], "title or page takeaway is absent from actual text")
        else: checks.append({"status": "pass", "check": "title_and_primary_claim", "slide": wanted["id"]})
        notes_index = list(prs.slides).index(actual)
        notes = actual.notes_slide.notes_text_frame.text
        sources = [] if wanted.get("role") == "title" else [(wanted.get("evidence_id"), wanted.get("claim_evidence"))]
        if wanted.get("role") == "title" and wanted.get("paper_citation_evidence"):
            sources.append(("paper", wanted["paper_citation_evidence"]))
        sources += [(item.get("eid"), item.get("evidence")) for item in wanted.get("claims", [])]
        sources += [(asset.get("id"), asset.get("evidence")) for asset in wanted.get("assets", [])]
        sources += [(row.get("eid"), row.get("evidence")) for row in (wanted.get("table") or {}).get("rows", [])]
        missing = []
        for eid, evidence in sources:
            if not evidence: missing.extend([eid, "source absent"]); continue
            for value in (str(eid), evidence.get("source"), evidence.get("locator"), evidence.get("quote")):
                if not value or value not in notes: missing.append(value)
        if missing: find_error(checks, "notes_source_backtracking", wanted["id"], "notes lack verbatim evidence: " + str(missing[:5]))
        else: checks.append({"status": "pass", "check": "notes_quote_source_locator", "slide": wanted["id"], "evidence_items": len(sources)})
        speaker = notes.split("Evidence for this slide", 1)[0]
        page_items = [wanted["title"], wanted["claim"]] + [claim_text(item) for item in wanted.get("claims", [])]
        repeat = next((text for text in page_items if text and text in speaker), None)
        if repeat: find_error(checks, "notes_not_discrete", wanted["id"], "speaker section repeats page text: " + repeat[:100])
        else: checks.append({"status": "pass", "check": "notes_not_discrete", "slide": wanted["id"], "notes_characters": len(notes)})
        for item in wanted.get("claims", []):
            text = claim_text(item)
            if text not in texts: find_error(checks, "supporting_claim_or_numeric_value", wanted["id"], "rendered claim or exact source number missing: " + text)
            if item.get("kind") == "quantitative" and (str(item.get("display", item.get("value"))) not in texts or item["unit"] not in texts):
                find_error(checks, "quantitative_number_or_unit", wanted["id"], text)
        for asset in wanted.get("assets", []):
            shape_name = asset.get("shape_name")
            picture = target_shape(actual, shape_name, "sb-asset-" + asset["id"])
            if shape_name:
                managed_names.add(shape_name)
            if picture is None:
                find_error(checks, "image_object_missing", wanted["id"], asset["id"]); continue
            actual_bytes = picture.image.blob
            source = Path(asset["resolved_path"]).read_bytes()
            if hashlib.sha256(actual_bytes).hexdigest() != hashlib.sha256(source).hexdigest():
                find_error(checks, "picture_source_integrity", wanted["id"], asset["id"])
            p = [picture.left, picture.top, picture.width, picture.height]
            if any(v < 0 for v in p[:2]) or picture.left + picture.width > prs.slide_width or picture.top + picture.height > prs.slide_height:
                find_error(checks, "picture_off_page", wanted["id"], str(rect(picture)))
            if asset.get("source_width") and asset.get("source_height"):
                expected_ratio = asset["source_width"] / asset["source_height"]
            else:
                from PIL import Image
                with Image.open(asset["resolved_path"]) as image: expected_ratio = image.width / image.height
            if expected_ratio is not None and abs(picture.width / picture.height / expected_ratio - 1) > 0.001:
                find_error(checks, "distorted_asset", wanted["id"], "image aspect ratio changed in PPTX")
        footer = named(actual, "sb-source-footer")
        if footer is None or footer.text != footer_text(wanted): find_error(checks, "source_footer_mapping", wanted["id"], "footer must tie actual slide to source locators without replacing template footers")
        for shape in actual.shapes:
            if not shape.name.startswith("sb-") and shape.name not in managed_names: continue
            if shape.left is None or shape.top is None or shape.width is None or shape.height is None:
                find_error(checks, "unresolved_shape_geometry", wanted["id"], shape.name + " has no resolvable rect")
                continue
            if int(shape.width) <= 0 or int(shape.height) <= 0:
                find_error(checks, "collapsed_shape_extent", wanted["id"],
                           f"{shape.name}: w={int(shape.width)} h={int(shape.height)}; a zero-width box renders text one character per line")
            xfrm = shape._element.find(".//" + A + "xfrm")
            if xfrm is not None:
                if xfrm.find(".//" + A + "off") is None or xfrm.find(".//" + A + "ext") is None:
                    find_error(checks, "incomplete_shape_xfrm", wanted["id"],
                               shape.name + " carries ext without off, so an inherited extent was collapsed instead of materialised")
            if not getattr(shape, "has_text_frame", False): continue
            if shape.left < 0 or shape.top < 0 or shape.left + shape.width > prs.slide_width or shape.top + shape.height > prs.slide_height:
                find_error(checks, "textbox_off_page", wanted["id"], shape.name)
            # pptx.TextFrame.auto_size can be None for table cells not inspected here; own textboxes must disable autofit.
            if shape.name.startswith(("sb-title-", "sb-body-", "sb-source-footer")):
                for paragraph in shape.text_frame.paragraphs:
                    if paragraph.font.size is None: find_error(checks, "unresolved_editable_font", wanted["id"], shape.name + " has no explicit size")
                    else:
                        floor = 11 if shape.name == "sb-source-footer" else 18
                        if paragraph.font.size.pt < floor: find_error(checks, "font_below_floor", wanted["id"], f"{shape.name}: {paragraph.font.size.pt}pt")
                if shape.text_frame.auto_size != 0: find_error(checks, "hidden_autofit", wanted["id"], shape.name + " does not explicitly disable automatic font shrinking")
        if wanted.get("table"):
            table_name = wanted["table"].get("shape_name") or "sb-table-" + wanted["id"]
            tables = [s for s in actual.shapes if getattr(s, "has_table", False) and s.name == table_name]
            if not tables: find_error(checks, "editable_table_missing", wanted["id"], "expected a native PowerPoint table, not a bitmap")
            else:
                table = tables[0].table
                cells = [[table.cell(i, j).text for j in range(len(table.columns))] for i in range(len(table.rows))]
                if cells[0] != wanted["table"]["columns"]: find_error(checks, "table_header_units", wanted["id"], "actual table headers/units differ from model")
                for ri, row in enumerate(wanted["table"]["rows"], 1):
                    if cells[ri] != row["cells"]: find_error(checks, "table_source_values", wanted["id"], "row differs from source-bound model: " + str(row["cells"]))
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.text_frame.paragraphs:
                            if not paragraph.font.size or paragraph.font.size.pt < 12: find_error(checks, "table_font_floor", wanted["id"], "source table is too small or font unresolved")
        if assets := wanted.get("assets", []):
            for asset in assets:
                caption_name = asset.get("caption_shape_name") or (None if asset.get("shape_name") else "sb-caption-" + asset["id"])
                caption = named(actual, caption_name) if caption_name else None
                if caption_name and caption is None:
                    find_error(checks, "figure_caption_missing", wanted["id"], "embedded figure lost its source identity/locator")
                elif caption is not None:
                    evidence = asset.get("evidence") or {}
                    if evidence.get("source") not in caption.text or evidence.get("locator") not in caption.text:
                        find_error(checks, "figure_caption_source", wanted["id"], asset["id"])
                    if asset.get("kind") == "schematic" and "非实验数据" not in caption.text:
                        find_error(checks, "schematic_label", wanted["id"], "non-data visual must not masquerade as measured evidence")
                elif asset.get("shape_name") and footer is not None and asset["id"] not in footer.text:
                    find_error(checks, "external_figure_identity_missing", wanted["id"], "an existing figure needs its id in the source footer or a mapped source caption")
    if template:
        integrity = template_integrity(str(template), str(deck_path))
        if not integrity["unchanged"]: find_error(checks, "template_master_layout_theme", None, json.dumps(integrity))
        else: checks.append({"status": "pass", "check": "template_master_layout_theme", "integrity": integrity})
    failures = [c for c in checks if c["status"] == "fail"]
    return {"status": "fail" if failures else "pass", "pptx": str(deck_path), "template_path": str(template) if template else None,
            "checks": checks, "failures": len(failures), "checked_slide_ids": list(slide_map), "source_boundary": "PPTX structure/evidence placement only; not proof of paper interpretation or actual Office/PDF rendering"}


def main():
    ap = argparse.ArgumentParser(description="Read actual native PPTX content, notes, image bytes, text geometry and template/master integrity.")
    ap.add_argument("model"); ap.add_argument("pptx"); ap.add_argument("--out", required=True); ap.add_argument("--allow-extra-slides", action="store_true")
    args = ap.parse_args(); model = load_json(args.model)
    for slide in model.get("slides", []):
        for asset in slide.get("assets", []):
            if asset.get("path"): asset.setdefault("resolved_path", source_path(asset["path"], args.model))
    template = source_path(model.get("template_path"), args.model) if model.get("template_path") else None
    result = verify(model, Path(args.pptx), template, args.allow_extra_slides); save_json(args.out, result)
    print("status", result["status"], "failures", result.get("failures"), "checks", len(result.get("checks", [])))
    for item in result.get("checks", []):
        if item["status"] == "fail": print(item)
    return 1 if result["status"] == "fail" else 0


if __name__ == "__main__": raise SystemExit(main())

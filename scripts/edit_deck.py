"""Conservative, source-recorded PPTX edits. Never overwrites the starting deck."""
from pathlib import Path
import argparse, copy, hashlib, re
from deck_lib import load_json, save_json, evidence_error, normalize_pptx, set_stable_properties
from make_deck import rect, footer_for
try:
    from pptx import Presentation
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
except ImportError: Presentation = None


def signature(prs):
    return [[{"name": s.name, "type": str(s.shape_type), "rect": rect(s),
              "text": s.text if getattr(s, "has_text_frame", False) else None,
              "xml": s._element.xml}
             for s in slide.shapes] for slide in prs.slides]


def shape_by_name(slide, name):
    return next((s for s in slide.shapes if s.name == name), None)


def select_slide(prs, operation):
    number = operation.get("slide_number")
    if not isinstance(number, int) or isinstance(number, bool) or not 1 <= number <= len(prs.slides):
        raise ValueError("1-based slide_number is outside the starting deck")
    return prs.slides[number - 1]


def evidence_for(operation):
    evidence = operation.get("evidence")
    if evidence:
        error = evidence_error(evidence, "$.evidence")
        if error: raise ValueError(error["message"])
    return evidence


def check_text_numbers(text, evidence):
    for number in re.findall(r"(?<![\w])\d+(?:\.\d+)?%?", text):
        if number not in evidence["quote"]: raise ValueError("new numeric expression is not in the supplied source quote: " + number)


def edit(prs, operation):
    action = operation.get("op"); slide = select_slide(prs, operation)
    if action not in ("retitle", "set_text", "set_notes", "replace_image", "set_style", "add_evidence_footer"):
        raise ValueError("unsupported op (retitle/set_text/set_notes/replace_image/set_style/add_evidence_footer); do not pretend structural changes succeeded")
    if not isinstance(operation.get("reason"), str) or not operation["reason"].strip(): raise ValueError("each operation requires an explicit reason/change source")
    if action == "retitle":
        title = operation.get("text")
        if slide.shapes.title is None or not isinstance(title, str) or not title.strip(): raise ValueError("a nonempty title and a real template title placeholder required")
        evidence = evidence_for(operation)
        if evidence is None: raise ValueError("retitling also requires source quote/locator or an exact task-text locator")
        check_text_numbers(title, evidence)
        slide.shapes.title.text = title
        return {"shape": slide.shapes.title.name, "after_text": title}
    if action == "set_text":
        text = operation.get("text"); shape = shape_by_name(slide, operation.get("shape_name", ""))
        if shape is None or not getattr(shape, "has_text_frame", False) or not isinstance(text, str) or not text.strip(): raise ValueError("identifiable original text shape and nonempty text required; table cells are not accepted as plain text")
        evidence = evidence_for(operation)
        if evidence is None: raise ValueError("new scientific text must carry its exact evidence quote/locator/source")
        check_text_numbers(text, evidence)
        shape.text_frame.text = text
        return {"shape": shape.name, "after_text": text}
    if action == "set_notes":
        from deck_lib import add_notes
        notes = operation.get("notes"); entries = operation.get("sources")
        if not isinstance(notes, dict) or not isinstance(entries, list) or not entries: raise ValueError("notes object plus per-slide source entries required")
        if not any(isinstance(notes.get(k), str) and notes[k].strip() for k in ("transition", "emphasis", "backup", "limits")): raise ValueError("empty or page-repeating notes are not a substantive speaker guide")
        page_text = "\n".join(s.text for s in slide.shapes if getattr(s, "has_text_frame", False))
        for key in ("transition", "emphasis", "backup", "limits"):
            if notes.get(key) and notes[key].strip() in page_text: raise ValueError("speaker notes must not duplicate a page title/bullet: " + key)
        converted = []
        for entry in entries:
            if not isinstance(entry, dict): raise ValueError("sources must have id and evidence")
            err = evidence_error(entry.get("evidence"), "$.sources.evidence")
            if err or not entry.get("id"): raise ValueError("source id and quote/locator/source required")
            converted.append({"eid": entry["id"], "evidence": entry["evidence"]})
        stub = {"evidence_id": converted[0]["eid"], "claim_evidence": converted[0]["evidence"], "claims": converted, "notes": notes, "attribution": operation.get("attribution", "current study; verify before presenting")}
        count = add_notes(slide, stub)
        return {"notes_characters": len(slide.notes_slide.notes_text_frame.text), "evidence_items": count}
    if action == "replace_image":
        shape = shape_by_name(slide, operation.get("shape_name", "")); asset = operation.get("asset")
        if shape is None or shape.shape_type != 13 or not isinstance(asset, dict): raise ValueError("an existing named picture and actual new image asset are required")
        err = evidence_error(asset.get("evidence"), "$.asset.evidence")
        if err: raise ValueError(err["message"])
        path = Path(asset["path"])
        if not path.is_file() or path.suffix.lower() not in (".png", ".jpg", ".jpeg"): raise ValueError("actual PNG/JPEG image required; record its extraction source, page/crop and exact figure identity")
        outer = rect(shape)
        image_part, rId = slide.part.get_or_add_image_part(str(path)); shape._element.blipFill.blip.rEmbed = rId
        embedded = shape._element.blipFill.blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
        if embedded != rId or hashlib.sha256(shape.image.blob).hexdigest() != hashlib.sha256(path.read_bytes()).hexdigest():
            raise RuntimeError("new picture relationship did not change the actual embedded image bytes")
        iw, ih = image_part.image.size
        scale = min(outer[2] / iw, outer[3] / ih)
        shape.width = int(iw * scale); shape.height = int(ih * scale)
        shape.left = outer[0] + int((outer[2] - shape.width) / 2); shape.top = outer[1] + int((outer[3] - shape.height) / 2)
        shape.crop_left = shape.crop_right = shape.crop_top = shape.crop_bottom = 0
        return {"shape": shape.name, "image_sha256": hashlib.sha256(path.read_bytes()).hexdigest(), "preserved_outer_frame": outer, "new_picture_rect": rect(shape), "preserved_aspect_ratio": True}
    if action == "set_style":
        shape = shape_by_name(slide, operation.get("shape_name", "")); styles = operation.get("styles")
        if shape is None or not isinstance(styles, dict) or not styles: raise ValueError("named shape and explicit style fields required")
        permitted = {"font_size_pt", "font_name", "font_color", "fill_color"}
        if set(styles) - permitted: raise ValueError("only explicit font_size_pt/font_name/font_color/fill_color supported; template theme is not silently rewritten")
        if "fill_color" in styles:
            shape.fill.solid(); shape.fill.fore_color.rgb = RGBColor.from_string(styles["fill_color"])
        font_size = styles.get("font_size_pt")
        if font_size is not None and (isinstance(font_size, bool) or not isinstance(font_size, (int, float)) or font_size < 10.5): raise ValueError("absolute point size must be >=10.5 and honour task font floor")
        if getattr(shape, "has_text_frame", False):
            for paragraph in shape.text_frame.paragraphs:
                if font_size is not None: paragraph.font.size = Pt(font_size)
                if "font_name" in styles: paragraph.font.name = styles["font_name"]
                if "font_color" in styles: paragraph.font.color.rgb = RGBColor.from_string(styles["font_color"])
                for run in paragraph.runs:
                    if font_size is not None: run.font.size = Pt(font_size)
                    if "font_name" in styles: run.font.name = styles["font_name"]
                    if "font_color" in styles: run.font.color.rgb = RGBColor.from_string(styles["font_color"])
        elif any(key in styles for key in ("font_size_pt", "font_name", "font_color")): raise ValueError("text style specified for a non-text shape")
        return {"shape": shape.name, "styles": styles}
    if action == "add_evidence_footer":
        evidence = evidence_for(operation)
        if not evidence: raise ValueError("primary evidence is required for a new source footer")
        stub = {"evidence_id": operation.get("evidence_id", "source"), "claim_evidence": evidence, "assets": []}
        foot = footer_for(slide, stub)
        return {"shape": "sb-source-footer", "rect": rect(foot), "source_locator": evidence["locator"]}


def run_edit(base, operations, output, asset_base=None):
    if Presentation is None: raise RuntimeError("python-pptx 1.0.2 is required")
    if not isinstance(operations, list) or not operations: raise ValueError("operations must be a nonempty list; a no-op is not an edit")
    if Path(base).resolve() == Path(output).resolve(): raise ValueError("refuse to overwrite original deck")
    prs = Presentation(str(base)); before = signature(prs)
    results = []
    for i, operation in enumerate(operations):
        rollback = None
        try:
            operation = copy.deepcopy(operation)
            target_slide = select_slide(prs, operation)
            rollback = copy.deepcopy(target_slide._element)
            if operation.get("op") == "replace_image" and operation.get("asset", {}).get("path") and asset_base:
                p = Path(operation["asset"]["path"])
                if not p.is_absolute(): operation["asset"]["path"] = str(Path(asset_base) / p)
            detail = edit(prs, operation)
            detail["operation_slide_number"] = operation["slide_number"]
            results.append({"index": i, "op": operation.get("op"), "slide_number": operation["slide_number"], "status": "applied", "detail": detail})
        except Exception as exc:
            if rollback is not None:
                current = prs.slides[operation["slide_number"] - 1]._element
                current.getparent().replace(current, rollback)
            results.append({"index": i, "op": operation.get("op"), "slide_number": operation.get("slide_number"), "status": "refused", "detail": str(exc)})
    # Any changed original XML must be attributable to a successful target operation.
    after = signature(prs); changed_unexpectedly = []
    if len(before) != len(after): changed_unexpectedly.append("slide_count_changed")
    for index, old_page in enumerate(before):
        if index >= len(after): break
        new_page = after[index]
        stable_old = [s for s in old_page if s["name"] != "sb-source-footer"]
        stable_new = [s for s in new_page if s["name"] != "sb-source-footer"]
        if len(stable_old) != len(stable_new): changed_unexpectedly.append(f"slide {index+1}: original shape count changed")
        for before_shape, after_shape in zip(stable_old, stable_new):
            if before_shape["name"] != after_shape["name"]:
                changed_unexpectedly.append(f"slide {index+1}: original order/name mismatch")
                continue
            if before_shape["xml"] != after_shape["xml"]:
                allowed_target = any(r["status"] == "applied" and r.get("slide_number") == index + 1
                                     and r.get("detail", {}).get("shape") == before_shape["name"] for r in results)
                if not allowed_target: changed_unexpectedly.append(f"slide {index+1}: {before_shape['name']} changed without an applied target op")
    if changed_unexpectedly: raise RuntimeError("unexpected source changes: " + "; ".join(changed_unexpectedly[:15]))
    applied = [r for r in results if r["status"] == "applied"]
    failed = [r for r in results if r["status"] != "applied"]
    if not applied: raise ValueError("no operation was applied; original not overwritten")
    set_stable_properties(prs); output = Path(output); output.parent.mkdir(parents=True, exist_ok=True)
    staging = output.with_suffix(".staging"); prs.save(staging); normalize_pptx(staging, output); staging.unlink()
    return {"status": "partial" if failed else "ok", "base": str(base), "output": str(output), "applied": len(applied), "refused": len(failed),
            "operations": results, "preserved": {"ok": True, "changed_unexpectedly": [], "original_slides": len(before)},
            "pptx_sha256": hashlib.sha256(output.read_bytes()).hexdigest()}, 3 if failed else 0


def main():
    ap = argparse.ArgumentParser(description="Conservative editable PPTX updates with source evidence and non-target preservation signatures.")
    ap.add_argument("base"); ap.add_argument("operations", help="JSON file with a nonempty ops list"); ap.add_argument("--out", required=True); ap.add_argument("--report", required=True); ap.add_argument("--asset-base")
    args = ap.parse_args()
    try:
        doc = load_json(args.operations)
        if not isinstance(doc, dict) or not isinstance(doc.get("ops"), list): raise ValueError("top-level JSON must contain a nonempty ops array")
        result, code = run_edit(Path(args.base), doc["ops"], Path(args.out), args.asset_base)
    except Exception as exc:
        result, code = {"status": "error", "output": None, "error": str(exc), "preserved_original": True}, 3
    save_json(args.report, result); print("status", result["status"], "applied", result.get("applied"), "refused", result.get("refused"), result.get("error", "")); return code


if __name__ == "__main__": raise SystemExit(main())

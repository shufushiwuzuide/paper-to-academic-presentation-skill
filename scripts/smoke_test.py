"""Local synthetic integration tests; never an evaluation of the three official cases."""
from pathlib import Path
import argparse, copy, hashlib, json, shutil, subprocess, sys, tempfile, zipfile, os
from deck_lib import load_json, save_json, normalize_pptx
try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
except ImportError: Presentation = None
ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"


class Harness:
    def __init__(self, work): self.work = Path(work); self.steps = {}
    def run(self, name, args, expect=0):
        process = subprocess.run([sys.executable] + [str(a) for a in args], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=240)
        self.steps[name] = {"actual_returncode": process.returncode, "expected_returncode": expect, "stdout": process.stdout[-1600:], "stderr": process.stderr[-1600:]}
        self.last = process
        if process.returncode != expect: raise RuntimeError(f"{name}: actual {process.returncode}, expected {expect}; {process.stdout[-900:]} {process.stderr[-500:]}")
        return process


def write_json(path, data):
    Path(path).write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def make_template(path):
    # Test-only fixture: native shapes are authored on a temporary blank slide,
    # cloned into layouts, then that temporary slide is removed. No template is a screenshot.
    prs = Presentation(); temporary = prs.slides.add_slide(prs.slide_layouts[6])
    for index, layout_name in enumerate(("Title Slide", "Title and Content")):
        layout = next(layout for layout in prs.slide_layouts if layout.name == layout_name)
        for kind, y, width, text in (("header", 0.12, 3.5, "SYNTHETIC TEMPLATE · interface only"), ("footer", 6.92, 2.6, "SYNTHETIC UNIT · retained footer")):
            shape = temporary.shapes.add_textbox(Inches(0.65), Inches(y), Inches(width), Inches(0.32))
            shape.text = text; shape.text_frame.paragraphs[0].font.size = Pt(13 if kind == "header" else 10)
            element = copy.deepcopy(shape._element)
            element.nvSpPr.cNvPr.set("id", str(500 + index * 10 + (kind == "footer")))
            element.nvSpPr.cNvPr.set("name", "Synthetic inherited " + kind)
            layout.shapes._spTree.append(element)
    slide_id = prs.slides._sldIdLst[-1]
    prs.part.drop_rel(slide_id.rId); prs.slides._sldIdLst.remove(slide_id)
    prs.core_properties.created = __import__("datetime").datetime(2000, 1, 1)
    prs.save(str(path))


def main():
    ap = argparse.ArgumentParser(description="Real native-PPTX integration checks plus deliberately invalid cases.")
    ap.add_argument("--work", default=str(Path(tempfile.gettempdir()) / "source-bound-presentation-smoke"))
    args = ap.parse_args()
    if Presentation is None:
        print("python-pptx 1.0.2 and Pillow required (python -m pip install python-pptx==1.0.2)"); return 2
    work = Path(args.work); work.mkdir(parents=True, exist_ok=True)
    h = Harness(work); model_path = ROOT / "examples/synthetic-interface/deck-model.json"; model = load_json(model_path)
    original = work / "example.pptx"
    try:
        plain_model = work / "plain-model.json"; write_json(plain_model, model)
        h.run("preflight", [SCRIPTS / "check_deck.py", model_path, "--out", work / "preflight.json"])
        h.run("build", [SCRIPTS / "make_deck.py", model_path, "--out", original, "--report", work / "build.json", "--layout-preview", work / "layout-preview.svg"])
        h.run("independent_readback", [SCRIPTS / "verify_deck.py", model_path, original, "--out", work / "verify.json"])
        geometry = load_json(work / "build.json")["slides"]
        assert all(g["text_layout"]["template_body_font_pt"] == 32 for g in geometry), [(g["id"], g["text_layout"]) for g in geometry]
        actual_prs = Presentation(str(original))
        assert all(s.shapes.title.text_frame.paragraphs[0].font.size.pt == 44 for s in actual_prs.slides), [(s.name, s.shapes.title.text_frame.paragraphs[0].font.size) for s in actual_prs.slides]
        h.steps["actual_inherited_font_size"] = {"actual_returncode": 0, "expected_returncode": 0, "body_pt": 32, "title_pt": 44}
        h.run("repeat", [SCRIPTS / "make_deck.py", model_path, "--out", work / "repeat.pptx", "--report", work / "repeat.json"])
        if original.read_bytes() != (work / "repeat.pptx").read_bytes(): raise RuntimeError("same model did not produce byte-identical native PPTX")
        h.steps["byte_identical_rebuild"] = {"actual_returncode": 0, "expected_returncode": 0, "sha256": hashlib.sha256(original.read_bytes()).hexdigest()}
        template_path = work / "synthetic-template.pptx"; make_template(template_path)
        templated = copy.deepcopy(model); templated["template_path"] = str(template_path.resolve())
        template_model = work / "templated-model.json"; write_json(template_model, templated)
        template_deck = work / "template-example.pptx"
        h.run("template_build", [SCRIPTS / "make_deck.py", template_model, "--out", template_deck, "--report", work / "template-build.json"])
        h.run("template_readback", [SCRIPTS / "verify_deck.py", template_model, template_deck, "--out", work / "template-verify.json"])
        h.run("read_only_template_inventory", [SCRIPTS / "inspect_template.py", template_path, "--out", work / "template-inventory.json"])
        assert load_json(work / "template-inventory.json")["layout_count"] > 1
        checks = load_json(work / "template-verify.json")["checks"]
        assert any(c["check"] == "template_master_layout_theme" and c["status"] == "pass" for c in checks)
        assert all(g["original_footer_rects"] for g in load_json(work / "template-build.json")["slides"])
        source_digest = hashlib.sha256(original.read_bytes()).hexdigest()
        operations = {"ops": [
            {"op": "retitle", "slide_number": 2, "text": "Synthetic interface presentation", "reason": "title-only interface correction", "evidence": model["paper_citation_evidence"]},
            {"op": "set_style", "slide_number": 2, "shape_name": "sb-title-s02", "styles": {"font_color": "1F4E79", "font_size_pt": 30}, "reason": "explicit style-only preservation probe"},
            {"op": "set_notes", "slide_number": 2, "notes": {"transition": "Move from the limited fixture question to the recorded sequence without changing its scope.", "emphasis": "The assay scope governs both the numerical page and the closing interpretation."}, "reason": "independent speaker cue rather than page-text repetition", "sources": [{"id": "P2", "evidence": model["slides"][1]["claim_evidence"]}]}
        ]}
        ops_path = work / "edits.json"; write_json(ops_path, operations)
        edited = work / "edited.pptx"
        h.run("source_preserving_edit", [SCRIPTS / "edit_deck.py", original, ops_path, "--out", edited, "--report", work / "edit-report.json"])
        edit_report = load_json(work / "edit-report.json")
        assert edit_report["applied"] == 3 and edit_report["preserved"]["ok"]
        assert hashlib.sha256(original.read_bytes()).hexdigest() == source_digest
        edited_model = copy.deepcopy(model); edited_model["slides"][1]["title"] = operations["ops"][0]["text"]; edited_model["slides"][1]["notes"] = operations["ops"][2]["notes"]
        edited_model_path = work / "edited-model.json"; write_json(edited_model_path, edited_model)
        h.run("edited_readback", [SCRIPTS / "verify_deck.py", edited_model_path, edited, "--out", work / "edited-verify.json"])
        # A supplied deck has its own shape names, not our generated sb-* IDs.
        # Explicit page/shape mappings allow readback without renaming source objects.
        external_deck = work / "external-start.pptx"
        external_prs = Presentation(str(original))
        external_model = copy.deepcopy(model)
        for number, (source_slide, wanted) in enumerate(zip(external_prs.slides, external_model["slides"]), 1):
            for shape in source_slide.shapes:
                if shape.name.startswith("sb-title-"):
                    shape.name = f"Organizer Title {number}"
                elif shape.name.startswith("sb-body-"):
                    shape.name = f"Organizer Body {number}"
            wanted["source_slide_number"] = number
            wanted["title_shape_name"] = f"Organizer Title {number}"
            wanted["body_shape_name"] = f"Organizer Body {number}"
        external_prs.save(str(external_deck))
        external_model_path = work / "external-model.json"; write_json(external_model_path, external_model)
        h.run("external_original_names_readback", [SCRIPTS / "verify_deck.py", external_model_path, external_deck, "--out", work / "external-verify.json"])
        assert load_json(work / "external-verify.json")["failures"] == 0
        no_ops = work / "empty.json"; write_json(no_ops, {"ops": []})
        h.run("empty_op_rejected", [SCRIPTS / "edit_deck.py", original, no_ops, "--out", work / "empty_should_not_exist.pptx", "--report", work / "empty-report.json"], 3)
        assert not (work / "empty_should_not_exist.pptx").exists()
        bad_style_path = work / "bad-style.json"; write_json(bad_style_path, {"ops": [{"op": "set_style", "slide_number": 2, "shape_name": "sb-title-s02", "styles": {"font_size_pt": 24, "font_color": "NOT-A-HEX"}, "reason": "atomic rollback probe"}]})
        h.run("failed_operation_rolls_back", [SCRIPTS / "edit_deck.py", original, bad_style_path, "--out", work / "bad-style-output.pptx", "--report", work / "bad-style-report.json"], 3)
        assert not (work / "bad-style-output.pptx").exists()
        assert hashlib.sha256(original.read_bytes()).hexdigest() == source_digest
        bad_model = copy.deepcopy(model); bad_model["slides"][3]["claims"][0]["value"] = 2.9; bad_model["slides"][3]["claims"][0]["display"] = "2.9"
        bad_model_path = work / "bad-number.json"; write_json(bad_model_path, bad_model)
        h.run("wrong_number_rejected_before_build", [SCRIPTS / "check_deck.py", bad_model_path, "--out", work / "bad-number-report.json"], 1)
        mutated = work / "mutated.pptx"
        with zipfile.ZipFile(original) as source, zipfile.ZipFile(mutated, "w", zipfile.ZIP_DEFLATED) as out:
            for entry in source.infolist():
                content = source.read(entry.filename)
                if entry.filename == "ppt/slides/slide4.xml": content = content.replace(b"2.0", b"2.9")
                out.writestr(entry, content)
        h.run("tampering_detected_in_independent_readback", [SCRIPTS / "verify_deck.py", model_path, mutated, "--out", work / "mutated-verify.json"], 1)
        assert any(c["check"] in ("supporting_claim_or_numeric_value", "table_source_values") for c in load_json(work / "mutated-verify.json")["checks"] if c["status"] == "fail")
        # A body box collapsed to zero width renders one character per line; the readback must refuse it.
        import xml.etree.ElementTree as ET
        A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
        P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
        zeroed = work / "zero-width.pptx"
        with zipfile.ZipFile(original) as source, zipfile.ZipFile(zeroed, "w", zipfile.ZIP_DEFLATED) as out:
            for entry in source.infolist():
                content = source.read(entry.filename)
                if entry.filename == "ppt/slides/slide2.xml":
                    root = ET.fromstring(content)
                    for shape in root.iter(P_NS + "sp"):
                        cnv = shape.find(".//" + P_NS + "cNvPr")
                        if cnv is not None and cnv.get("name") == "sb-body-s02":
                            shape.find(".//" + A_NS + "ext").set("cx", "0")
                    content = ET.tostring(root, encoding="UTF-8", xml_declaration=True)
                out.writestr(entry, content)
        h.run("zero_width_body_rejected", [SCRIPTS / "verify_deck.py", model_path, zeroed, "--out", work / "zero-width-verify.json"], 1)
        assert any(c["check"] == "collapsed_shape_extent" for c in load_json(work / "zero-width-verify.json")["checks"] if c["status"] == "fail"), "readback must reject a zero-width body box"
        h.run("evidence_export", [SCRIPTS / "export_evidence.py", model_path, "--outdir", work / "evidence"])
        # Actual PDF extraction and picture editing, using only a marked synthetic schematic.
        import matplotlib.pyplot as plt
        source_pdf = work / "source-figure.pdf"
        figure = plt.figure(figsize=(8.0, 5.0)); figure.text(0.5, 0.55, "SYNTHETIC SCHEMATIC", ha="center", va="center", fontsize=24)
        figure.text(0.5, 0.36, "NOT MEASURED DATA · interface fixture", ha="center", fontsize=16); figure.savefig(source_pdf, format="pdf"); plt.close(figure)
        visual_model = copy.deepcopy(model)
        result_slide = visual_model["slides"][3]
        result_slide.pop("table", None); result_slide["layout"] = "evidence"
        purpose_quote = "This synthetic source page is only schematic; it does not contain an experimental measurement."
        (work / "figure-source.md").write_text("# Synthetic interface material\n" + purpose_quote + "\n", encoding="utf-8")
        result_slide["claim"] = "The page depicts a non-data schematic."
        result_slide["claim_evidence"] = {"quote": purpose_quote, "locator": "purpose statement", "source": "figure-source.md", "strength": "weak"}
        asset = {"id": "F4", "source_pdf": str(source_pdf.resolve()), "page": 1, "crop": [0.12, 0.12, 0.76, 0.76], "kind": "schematic", "evidence": {"quote": "SYNTHETIC SCHEMATIC", "locator": "p.1, central source-page label", "source": "source-figure.pdf"}}
        result_slide["assets"] = [asset]
        result_slide["claims"] = [{"eid": "F4claim", "kind": "qualitative", "text": "Readback only, not experimental evidence.", "asset_refs": ["F4"], "evidence": {"quote": purpose_quote, "locator": "purpose statement", "source": "figure-source.md"}}]
        source_visual_model = work / "visual-input-model.json"; write_json(source_visual_model, visual_model)
        asset_model = work / "visual-model.json"
        h.run("actual_pdf_asset_extraction", [SCRIPTS / "extract_asset.py", source_visual_model, "--work", work / "assets", "--out", asset_model, "--manifest", work / "asset-manifest.json", "--dpi", 140])
        h.run("visual_preflight", [SCRIPTS / "check_deck.py", asset_model, "--out", work / "visual-check.json"])
        visual_deck = work / "visual.pptx"
        h.run("visual_deck_build", [SCRIPTS / "make_deck.py", asset_model, "--out", visual_deck, "--report", work / "visual-build.json"])
        h.run("embedded_source_picture_readback", [SCRIPTS / "verify_deck.py", asset_model, visual_deck, "--out", work / "visual-verify.json"])
        from PIL import Image, ImageDraw
        replacement = work / "replacement.png"; replacement_image = Image.new("RGB", (640, 360), "white")
        ImageDraw.Draw(replacement_image).text((30, 60), "REPLACED SYNTHETIC SCHEMATIC\nNOT MEASURED DATA", fill="black"); replacement_image.save(replacement)
        image_ops = work / "image-edit.json"
        write_json(image_ops, {"ops": [{"op": "replace_image", "slide_number": 4, "shape_name": "sb-asset-F4", "asset": {"path": str(replacement.resolve()), "evidence": asset["evidence"]}, "reason": "synthetic same-source picture replacement and aspect preservation probe"}]})
        edited_picture = work / "edited-picture.pptx"
        h.run("picture_preserving_edit", [SCRIPTS / "edit_deck.py", visual_deck, image_ops, "--out", edited_picture, "--report", work / "picture-edit-report.json"])
        visual_updated = load_json(asset_model); v_asset = visual_updated["slides"][3]["assets"][0]
        v_asset["path"] = str(replacement.resolve()); v_asset["sha256"] = hashlib.sha256(replacement.read_bytes()).hexdigest(); v_asset["source_width"] = 640; v_asset["source_height"] = 360
        visual_updated_path = work / "visual-edited-model.json"; write_json(visual_updated_path, visual_updated)
        h.run("edited_picture_readback", [SCRIPTS / "verify_deck.py", visual_updated_path, edited_picture, "--out", work / "picture-edited-verify.json"])
        from render_office import discover_office
        if discover_office():
            h.run("actual_office_render", [SCRIPTS / "render_office.py", original, "--model", model_path, "--outdir", work / "office", "--report", work / "office-render.json"])
            office = "pass"
        else:
            before = len(h.steps)
            process = subprocess.run([sys.executable, str(SCRIPTS / "render_office.py"), str(original), "--model", str(model_path), "--outdir", str(work / "office"), "--report", str(work / "office-render.json")], capture_output=True, text=True, encoding="utf-8", errors="replace")
            h.steps["office_backend_absence_reported"] = {"actual_returncode": process.returncode, "expected_returncode": 2, "status": "unverified_not_passed"}
            assert process.returncode == 2
            assert not list((work / "office").glob("*.pdf"))
            office = "unavailable_not_tested"
        result = {"status": "core_checks_pass", "office_render": office, "steps": h.steps, "local_boundary": "synthetic interface fixture only; not a platform case, benchmark result or cross-agent comparison"}
        save_json(work / "smoke-summary.json", result)
        print(json.dumps({"status": result["status"], "office_render": office, "executed_steps": len(h.steps), "work": str(work)}, ensure_ascii=False))
        return 0
    except Exception as exc:
        save_json(work / "smoke-summary.json", {"status": "fail", "error": str(exc), "steps": h.steps})
        print(type(exc).__name__ + ": " + str(exc)); return 1


if __name__ == "__main__": raise SystemExit(main())

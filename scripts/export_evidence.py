from pathlib import Path
import argparse
from deck_lib import load_json, save_json, claim_text, footer_text, complete_model


def records(model):
    model = complete_model(model)
    pages = []
    for index, slide in enumerate(model.get("slides", []), 1):
        entries = []
        if slide.get("role") == "title" and slide.get("paper_citation_evidence"):
            entries.append({"eid": "paper", "kind": "paper_identity", "evidence": slide["paper_citation_evidence"]})
        if slide.get("role") != "title": entries.append({"eid": slide.get("evidence_id"), "kind": "primary_claim", "page_text": slide.get("claim"), "evidence": slide.get("claim_evidence")})
        for item in slide.get("claims", []): entries.append({"eid": item.get("eid"), "kind": item.get("kind", "qualitative"), "page_text": claim_text(item), "linked_assets": item.get("asset_refs", []), "evidence": item.get("evidence")})
        for asset in slide.get("assets", []): entries.append({"eid": asset["id"], "kind": asset.get("kind"), "extraction": {"sha256": asset.get("sha256"), "source_material_sha256": asset.get("source_material_sha256"), "requested_page": asset.get("page"), "crop_normalised": asset.get("crop_normalised")}, "evidence": asset.get("evidence")})
        for row in (slide.get("table") or {}).get("rows", []): entries.append({"eid": row.get("eid"), "kind": "editable_table_row", "cells": row.get("cells"), "evidence": row.get("evidence")})
        pages.append({"page": index, "slide_id": slide.get("id"), "role": slide.get("role"), "title": slide.get("title"), "primary_claim": slide.get("claim"), "evidence": entries, "footer": footer_text(slide), "speaker_notes": slide.get("notes"), "attribution": slide.get("attribution", "current study; verify before presenting")})
    return pages


def write_auxiliary(model, outdir):
    outdir = Path(outdir); outdir.mkdir(parents=True, exist_ok=True)
    pages = records(model)
    save_json(outdir / "evidence-map.json", {"scope": "page-level source map; not an official benchmark whiteboard", "presentation_title": model.get("title"), "audience": model.get("audience"), "pages": pages})
    lines = ["# Page-level evidence map", "", "Only actual supplied material was used. Text and figure labels must be checked against the citations below; no blank-paper response is inferred.", ""]
    for page in pages:
        lines += [f"## {page['page']}. {page['title']}", "", f"**{page['primary_claim']}**", "", f"Source footer: {page['footer']}", ""]
        for entry in page["evidence"]:
            if not entry.get("evidence"):
                if entry.get("kind") != "primary_claim": lines.append(f"- [{entry['eid']}] extraction record retained separately")
                continue
            src = entry["evidence"]
            lines += [f"- [{entry['eid']}] `{src['source']}` — {src['locator']}", f"  > {src['quote']}"]
            if entry.get("linked_assets"): lines.append("  - Linked visuals: " + ", ".join(entry["linked_assets"]))
        lines.append("")
    (outdir / "evidence-map.md").write_text("\n".join(lines), encoding="utf-8")
    notes = ["# Speaker notes", "", "These are cues, transitions and supporting sources, not duplicate slide paragraphs.", ""]
    for page in pages:
        notes += [f"## {page['page']}. {page['title']}", ""]
        for key in ("transition", "emphasis", "backup", "limits"):
            value = (page.get("speaker_notes") or {}).get(key)
            if value: notes += [f"- {key}: {value}"]
        notes += ["- Full verbatim sources: see evidence-map.md and this slide's PPTX notes.", ""]
    (outdir / "speaker-notes.md").write_text("\n".join(notes), encoding="utf-8")
    return {"pages": len(pages), "paths": [str(outdir / name) for name in ("evidence-map.json", "evidence-map.md", "speaker-notes.md")]}


def main():
    ap = argparse.ArgumentParser(description="Export page-level claim/figure/table evidence index and nonrepetitive speaker cues.")
    ap.add_argument("model"); ap.add_argument("--outdir", required=True)
    args = ap.parse_args(); model = load_json(args.model)
    result = write_auxiliary(model, args.outdir)
    print("status ok pages", result["pages"]); return 0


if __name__ == "__main__": raise SystemExit(main())

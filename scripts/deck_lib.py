from pathlib import Path
import math, re, json, datetime, zipfile
ROOT = Path(__file__).resolve().parents[1]
PPTX_NAMESPACE = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NAMESPACE = "http://schemas.openxmlformats.org/drawingml/2006/main"
EVIDENCE_STRENGTH = ("strong", "moderate", "weak", "undeclared")
# Citation tokens such as [F1] or [T2] carry digits; they are references, not data.
CITATION_TOKEN = re.compile(r"\[[A-Za-z]{1,4}\d+\]")


def load_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))


def complete_model(model):
    import copy
    complete = copy.deepcopy(model)
    for slide in complete.get("slides", []):
        if slide.get("role") == "title":
            slide.setdefault("paper_citation", complete.get("paper_citation", ""))
            if complete.get("paper_citation_evidence"):
                slide.setdefault("paper_citation_evidence", complete["paper_citation_evidence"])
                slide.setdefault("evidence_id", "paper")
                slide.setdefault("claim_evidence", complete["paper_citation_evidence"])
    return complete


def save_json(path, data):
    path = Path(path); path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"path": str(path), "status": "ok"}


def source_path(name, model_file):
    if not name: return None
    p = Path(name)
    return str(p if p.is_absolute() else Path(model_file).parent / p)


def diagnostic(code, path, message):
    return {"code": code, "path": path, "message": message}


def evidence_error(evidence, path):
    if not isinstance(evidence, dict): return diagnostic("evidence_shape_missing", path, "use {quote, locator, source}")
    for key in ("quote", "locator", "source"):
        value = evidence.get(key)
        if not isinstance(value, str) or len(value.strip()) < (8 if key == "quote" else 1):
            return diagnostic("evidence_" + key + "_missing", path + "." + key, "source excerpt and locator must be populated from actual material")
    return None


def claim_text(claim):
    kind = claim.get("kind", "qualitative")
    if kind == "qualitative": return str(claim.get("text", "")).strip()
    display = str(claim.get("display", claim.get("value", "")))
    unit = str(claim.get("unit", "")).strip()
    return str(claim.get("label", "")).strip() + ": " + display + (" " + unit if unit else "")


def validate(model, model_file=None):
    errors, warnings, seen_eids = [], [], {}
    if not isinstance(model, dict): return [diagnostic("model_not_object", "$", "model must be an object")], warnings
    if not isinstance(model.get("title"), str) or not model.get("title", "").strip():
        errors.append(diagnostic("title_missing", "$.title", "presentation title is required"))
    for field in ("audience", "paper_citation"):
        if not isinstance(model.get(field), str) or not model.get(field, "").strip():
            errors.append(diagnostic(field + "_missing", "$." + field, "state actual audience and paper/material identity"))
    if model_file and model.get("template_path"):
        path = source_path(model["template_path"], model_file)
        if not Path(path).is_file() or path.lower().endswith(".pptx") is False:
            errors.append(diagnostic("template_missing", "$.template_path", "an actual .pptx template is required, not an image imitation: " + path))
    if model.get("base_deck_path"):
        path = source_path(model["base_deck_path"], str(model_file or "deck-model.json"))
        if not Path(path).is_file() or not str(path).lower().endswith(".pptx"):
            errors.append(diagnostic("base_deck_missing", "$.base_deck_path", "original editable PPTX must exist"))
    slides = model.get("slides")
    if not isinstance(slides, list) or not slides:
        errors.append(diagnostic("slides_missing", "$.slides", "provide page-level claim and source model")); return errors, warnings
    constraints = model.get("constraints") or {}
    limit = constraints.get("max_slides")
    if limit is not None and (not isinstance(limit, int) or isinstance(limit, bool) or limit < 1):
        errors.append(diagnostic("invalid_page_limit", "$.constraints.max_slides", "positive integer only"))
    elif limit is not None and len(slides) > limit:
        errors.append(diagnostic("page_limit_exceeded", "$.slides", f"{len(slides)} pages > task limit {limit}; reselect evidence instead of hiding overflow"))
    time_limit = model.get("time_limit_seconds")
    if not isinstance(time_limit, int) or isinstance(time_limit, bool) or time_limit <= 0:
        errors.append(diagnostic("time_limit_missing", "$.time_limit_seconds", "fixed talk duration is required (positive integer seconds)"))
    else:
        total_time = 0
        for s in slides:
            ts = s.get("time_seconds") if isinstance(s, dict) else None
            if isinstance(ts, int) and not isinstance(ts, bool) and ts >= 0:
                total_time += ts
        if total_time > time_limit * 1.2:
            errors.append(diagnostic("time_budget_exceeded", "$.slides", f"slide times sum to {total_time}s > 120% of limit {time_limit}s"))
        elif total_time < time_limit * 0.6:
            warnings.append(diagnostic("time_budget_underused", "$.slides", f"slide times sum to {total_time}s < 60% of limit {time_limit}s"))
    narrative = model.get("narrative")
    if not isinstance(narrative, dict) or not narrative.get("arc"):
        warnings.append(diagnostic("narrative_missing", "$.narrative", "state the spoken arc and emphasis so page order serves the paper's main line, not the section order"))
    roles = set()
    claim_ids = set(); asset_ids = set()
    found_limit = False
    for i, slide in enumerate(slides):
        where = f"$.slides[{i}]"
        if not isinstance(slide, dict): errors.append(diagnostic("slide_not_object", where, "object needed")); continue
        sid = slide.get("id")
        if not isinstance(sid, str) or not sid.strip(): errors.append(diagnostic("slide_id_missing", where, "stable slide id required"))
        role = slide.get("role", "other"); roles.add(role)
        used_asset_ids = set()
        found_limit = found_limit or role == "limitations" or bool(notes_field(slide).get("limits"))
        title = str(slide.get("title", "")).strip(); claim = str(slide.get("claim", "")).strip()
        if not title or not claim: errors.append(diagnostic("page_claim_missing", where, "each page needs a distinct title and one primary claim"))
        if title and claim and re.sub(r"\s+", "", title) == re.sub(r"\s+", "", claim):
            errors.append(diagnostic("claim_repeats_title", where, "claim must be a scientific statement rather than repeat its section title"))
        if title and len(title) > 110 or claim and len(claim) > 180:
            errors.append(diagnostic("message_too_dense", where, "shorten title/claim or split at a supported evidence boundary"))
        if role != "title":
            primary_eid = slide.get("evidence_id")
            if not isinstance(primary_eid, str) or not primary_eid.strip(): errors.append(diagnostic("primary_evidence_id_missing", where + ".evidence_id", "page claim needs its own source id"))
            elif primary_eid in seen_eids: errors.append(diagnostic("duplicate_eid", where + ".evidence_id", primary_eid))
            else: seen_eids[primary_eid] = where + ".evidence_id"
            error = evidence_error(slide.get("claim_evidence"), where + ".claim_evidence")
            if error: errors.append(error)
            elif claim and slide.get("claim_evidence", {}).get("quote"):
                quote = slide["claim_evidence"]["quote"]
                for number in re.findall(r"(?<![\w])\d+(?:\.\d+)?%?", claim):
                    if number not in quote: errors.append(diagnostic("primary_number_not_in_source", where + ".claim", "numeric expression '" + number + "' is not present in the primary source quote; retain numerical evidence separately"))
            strength = (slide.get("claim_evidence") or {}).get("strength")
            if strength not in EVIDENCE_STRENGTH:
                errors.append(diagnostic("evidence_strength_missing", where + ".claim_evidence.strength",
                                         "declare strong/moderate/weak/undeclared for the page's primary claim"))
            elif strength == "undeclared":
                warnings.append(diagnostic("evidence_strength_undeclared", where + ".claim_evidence.strength",
                                           "primary claim has no declared evidence strength"))
            ts = slide.get("time_seconds")
            if not isinstance(ts, int) or isinstance(ts, bool) or ts < 0:
                errors.append(diagnostic("slide_time_missing", where + ".time_seconds", "non-negative integer seconds for this page"))
            if not isinstance(slide.get("why_this_page"), str) or not slide.get("why_this_page", "").strip():
                errors.append(diagnostic("why_page_missing", where + ".why_this_page", "state why this page serves the main line at this point"))
        claims = slide.get("claims", [])
        if not isinstance(claims, list) or len(claims) > 4:
            errors.append(diagnostic("claim_count", where + ".claims", "zero to four source-bound supporting points; no paragraph dump")); claims = []
        for j, item in enumerate(claims):
            path = f"{where}.claims[{j}]"
            if not isinstance(item, dict): errors.append(diagnostic("claim_not_object", path, "claim object required")); continue
            eid = item.get("eid")
            if not isinstance(eid, str) or not eid.strip():
                errors.append(diagnostic("evidence_id_missing", path + ".eid", "stable evidence id required for on-slide cross-reference"))
            elif eid in claim_ids: errors.append(diagnostic("duplicate_claim_eid", path + ".eid", eid))
            else: claim_ids.add(eid)
            if eid in seen_eids: errors.append(diagnostic("duplicate_eid", path + ".eid", eid))
            else: seen_eids[eid] = path
            refs = item.get("asset_refs", [])
            if not isinstance(refs, list) or any(not isinstance(r, str) or not r for r in refs):
                errors.append(diagnostic("asset_refs_invalid", path + ".asset_refs", "list of actual images supporting this claim"))
            else: used_asset_ids.update(refs)
            kind = item.get("kind", "qualitative")
            if kind not in ("qualitative", "quantitative"): errors.append(diagnostic("unsupported_claim_type", path, "qualitative or structured quantitative")); continue
            if kind == "qualitative":
                text = item.get("text")
                if not isinstance(text, str) or not text.strip() or len(text) > 170:
                    errors.append(diagnostic("bullet_length", path + ".text", "concise nonempty spoken bullet, max 170 characters"))
                if isinstance(text, str) and re.search(r"\d", CITATION_TOKEN.sub("", text)):
                    errors.append(diagnostic("unstructured_number", path + ".text", "place numerical values in a quantitative claim so they can be checked against the source"))
            else:
                if not isinstance(item.get("label"), str) or not item.get("label", "").strip(): errors.append(diagnostic("numeric_label_missing", path, "study object/readout required"))
                value = item.get("value")
                if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
                    errors.append(diagnostic("numeric_value_invalid", path + ".value", "missing/null/nonfinite cannot be displayed as actual data"))
                if not isinstance(item.get("unit"), str): errors.append(diagnostic("unit_missing", path + ".unit", "explicit unit required; use '' only for a genuinely dimensionless result"))
                display = item.get("display", str(value))
                if not isinstance(display, str) or not display.strip():
                    errors.append(diagnostic("numeric_display_invalid", path + ".display", "preserve source precision in a numeric display string"))
                else:
                    try:
                        if isinstance(value, (int, float)) and not math.isclose(float(display), float(value), rel_tol=0, abs_tol=0):
                            errors.append(diagnostic("numeric_display_mismatch", path + ".display", "display must not change source value"))
                    except ValueError:
                        errors.append(diagnostic("numeric_display_not_number", path + ".display", "numeric value and display disagree"))
            error = evidence_error(item.get("evidence"), path + ".evidence")
            if error: errors.append(error)
            elif kind == "quantitative" and isinstance(display, str) and display not in item["evidence"]["quote"]:
                errors.append(diagnostic("numeric_not_verbatim", path + ".display", "numeric display is not in this item's source quote; agent must inspect source and retain exact precision"))
            notes_text = notes_field(slide).get("backup", "")
            rendered = claim_text(item)
            if rendered and rendered in notes_text: warnings.append(diagnostic("notes_backup_repeats_page", path, "backup must add context rather than copy the bullet"))
        assets = slide.get("assets", [])
        if not isinstance(assets, list): assets = []; errors.append(diagnostic("assets_not_list", where, "list required"))
        if len(assets) > 2 or (slide.get("layout") == "evidence" and not assets):
            errors.append(diagnostic("asset_layout_invalid", where + ".assets", "evidence page needs 1–2 actual images"))
        for j, asset in enumerate(assets):
            path = where + f".assets[{j}]"; aid = asset.get("id") if isinstance(asset, dict) else None
            if not isinstance(asset, dict): errors.append(diagnostic("asset_not_object", path, "object needed")); continue
            if not isinstance(aid, str) or not aid or aid in asset_ids: errors.append(diagnostic("bad_asset_id", path, "unique asset id required"))
            else: asset_ids.add(aid)
            if aid in seen_eids: errors.append(diagnostic("duplicate_eid", path + ".id", aid))
            elif aid: seen_eids[aid] = path
            kind = asset.get("kind", "source_figure")
            if kind not in ("source_figure", "source_table", "schematic", "equation", "supplement_figure"): errors.append(diagnostic("unsupported_asset_kind", path, "clarify whether visual is empirical data or non-data schematic"))
            if kind == "schematic": warnings.append(diagnostic("schematic_not_data", path, "generator explicitly labels non-data schematic; do not use it as empirical result"))
            if aid not in used_asset_ids: errors.append(diagnostic("asset_not_cited", path + ".id", "image/figure id must be cited by at least one claim on its slide"))
            error = evidence_error(asset.get("evidence"), path + ".evidence")
            if error: errors.append(error)
            if model_file and asset.get("path"):
                p = source_path(asset["path"], model_file)
                if not Path(p).is_file() or Path(p).suffix.lower() not in (".png", ".jpg", ".jpeg"):
                    errors.append(diagnostic("asset_file_unusable", path + ".path", "provide actual PNG/JPEG extracted with page and crop locators: " + p))
                    warnings.append(diagnostic("extracted_source_only", path, "do not paste a screenshot without recording its source page and figure identity"))
                else:
                    import hashlib
                    asset["sha256"] = hashlib.sha256(Path(p).read_bytes()).hexdigest()
                    asset["resolved_path"] = p
            else: errors.append(diagnostic("asset_path_missing", path + ".path", "actual image file required"))
        for dangling in used_asset_ids - asset_ids:
            errors.append(diagnostic("dangling_asset_reference", where + ".claims", "asset id does not exist on this slide: " + dangling))
        if assets and not claims: errors.append(diagnostic("visual_without_claim", where, "every evidence image must support a written claim"))
        table = slide.get("table")
        if table is not None:
            table_path = where + ".table"
            if not isinstance(table, dict):
                errors.append(diagnostic("table_invalid", table_path, "editable table must have columns and source-bound rows")); table = None
            else:
                columns = table.get("columns"); rows = table.get("rows")
                if not isinstance(columns, list) or not 1 <= len(columns) <= 4 or any(not isinstance(c, str) or not c for c in columns):
                    errors.append(diagnostic("table_columns", table_path + ".columns", "1–4 source-faithful columns; units retained in header")); columns = []
                if not isinstance(rows, list) or not 1 <= len(rows) <= 6:
                    errors.append(diagnostic("table_rows", table_path + ".rows", "1–6 rows; retain full table as backup, not illegible dense content")); rows = []
                for ri, row in enumerate(rows):
                    path = table_path + f".rows[{ri}]"
                    if not isinstance(row, dict) or not isinstance(row.get("cells"), list) or len(row.get("cells", [])) != len(columns) or any(not isinstance(c, str) for c in row.get("cells", [])):
                        errors.append(diagnostic("table_cells", path, "one text value per declared column")); continue
                    rid = row.get("eid")
                    if not isinstance(rid, str) or not rid or rid in seen_eids: errors.append(diagnostic("bad_table_eid", path + ".eid", "unique source id required for row"))
                    else: seen_eids[rid] = path
                    error = evidence_error(row.get("evidence"), path + ".evidence")
                    if error: errors.append(error)
                    else:
                        for cell in row["cells"]:
                            if re.search(r"\d", cell) and cell not in row["evidence"]["quote"]:
                                errors.append(diagnostic("table_number_not_verbatim", path, "numeric cell is not in the row's source quote; check label, value and units"))
                    if any(len(c) > 140 for c in row["cells"]): warnings.append(diagnostic("dense_table_cell", path, "cell length will require visual check rather than automatic tiny fonts"))
        notes = slide.get("notes")
        if role != "title":
            if isinstance(notes, str):
                if notes.strip():
                    warnings.append(diagnostic("notes_unstructured", where + ".notes",
                                               "plain string accepted as speaker text; use the notes object with transition/emphasis/backup for full structure"))
                notes = notes_field(slide)
            elif not isinstance(notes, dict):
                errors.append(diagnostic("notes_missing", where + ".notes", "provide transition/emphasis/backup plus source citations")); notes = {}
            if not notes or not any(isinstance(notes.get(k), str) and notes.get(k).strip() for k in ("transition", "emphasis", "backup", "limits")):
                errors.append(diagnostic("speaker_notes_empty", where + ".notes", "title alone does not constitute usable notes"))
            strings = [str(v).strip() for v in notes.values() if isinstance(v, str)]
            page_texts = [title, claim] + [claim_text(c) for c in claims if isinstance(c, dict)]
            for text in strings:
                if text and text in page_texts: errors.append(diagnostic("notes_repeat_slide", where + ".notes", "speaker notes must add transition or context, not reproduce page text"))
    for required in ("title", "problem", "method", "results", "conclusion"):
        if required not in roles: errors.append(diagnostic("core_role_missing", "$.slides", "missing " + required))
    if not found_limit: errors.append(diagnostic("limitations_missing", "$.slides", "dedicated limitations page or sourced notes.limits required"))
    return errors, warnings


def report(model, model_file=None):
    errors, warnings = validate(model, model_file)
    return {"status": "fail" if errors else "pass", "model": str(model_file or "<in-memory>"), "errors": errors, "warnings": warnings,
            "source_scope": "schema/layout/source-presence only; Agent must inspect actual paper text and original figures"}


def current_paper_payload(model):
    return [[s.get("title", ""), s.get("claim", ""), [c.get("evidence", {}) for c in s.get("claims", [])]] for s in model.get("slides", [])]


def notes_field(slide):
    """Notes may be the structured object or plain prose; never assume one shape."""
    notes = slide.get("notes")
    if isinstance(notes, dict):
        return notes
    if isinstance(notes, str):
        text = notes.strip()
        return {"transition": text} if text else {}
    return {}


def add_notes(slide, model_slide):
    notes = notes_field(model_slide)
    lines = []
    for key in ("transition", "emphasis", "backup", "limits"):
        if notes.get(key): lines.append(f"{key}: {notes[key]}")
    ts = model_slide.get("time_seconds")
    if isinstance(ts, int) and not isinstance(ts, bool):
        lines.append(f"Timing: ~{ts}s | {model_slide.get('why_this_page', '')}")
    strength = (model_slide.get("claim_evidence") or {}).get("strength")
    if strength:
        lines.append(f"Evidence strength: {strength}")
    lines.append("Evidence for this slide (not merely a bibliography):")
    records = [(model_slide.get("evidence_id"), model_slide.get("claim_evidence"))]
    records += [(c.get("eid"), c.get("evidence")) for c in model_slide.get("claims", []) if isinstance(c, dict)]
    records += [(a.get("id"), a.get("evidence")) for a in model_slide.get("assets", []) if isinstance(a, dict)]
    table = model_slide.get("table") or {}
    records += [(r.get("eid"), r.get("evidence")) for r in table.get("rows", []) if isinstance(r, dict)]
    used = []
    for eid, evidence in records:
        if not eid or not evidence: continue
        if eid not in used:
            used.append(eid); lines.append(f"[{eid}] {evidence.get('source')} | {evidence.get('locator')}\n{evidence.get('quote')}")
    citation = model_slide.get("paper_citation_evidence")
    if citation: lines.append("Paper identity: " + str(citation.get("source")) + " | " + str(citation.get("locator")) + "\n" + str(citation.get("quote")))
    lines.append("Source attribution: " + str(model_slide.get("attribution", "current study; verify before presenting")))
    slide.notes_slide.notes_text_frame.text = "\n".join(lines)
    return len(used)


def footer_text(model_slide):
    assets = model_slide.get("assets", [])
    ids = [a.get("id") for a in assets]
    evidence = model_slide.get("claim_evidence") or model_slide.get("paper_citation_evidence") or {}
    if evidence:
        text = f"Evidence [{model_slide.get('evidence_id', 'source')}]: {evidence.get('source')} | {evidence.get('locator')}"
    else: text = "Material citation and source details in notes"
    if evidence and evidence.get("strength"):
        text += f" | strength: {evidence.get('strength')}"
    if ids: text += " | visuals: " + ", ".join(ids)
    return (("示意图 · 非实验数据 | " if any(a.get("kind") == "schematic" for a in assets) else "") + text + " | full excerpts in notes")[:240]


def normalize_pptx(source, destination):
    timestamp = (2000, 1, 1, 0, 0, 0)
    with zipfile.ZipFile(source, "r") as zin, zipfile.ZipFile(str(destination) + ".tmp", "w", zipfile.ZIP_DEFLATED) as zout:
        for info in sorted(zin.infolist(), key=lambda x: x.filename):
            item = zipfile.ZipInfo(info.filename, timestamp)
            item.compress_type = zipfile.ZIP_DEFLATED; item.external_attr = info.external_attr; item.comment = info.comment
            zout.writestr(item, zin.read(info.filename))
    Path(str(destination) + ".tmp").replace(destination)


def set_stable_properties(prs):
    props = prs.core_properties
    props.created = datetime.datetime(2000, 1, 1); props.modified = datetime.datetime(2000, 1, 1)
    props.last_modified_by = "source-bound-presentation"; props.revision = 1

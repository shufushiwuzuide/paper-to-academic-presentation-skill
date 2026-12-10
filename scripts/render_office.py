"""Actual headless Office rendering; no SVG surrogate is represented as a PDF render."""
from pathlib import Path
import argparse, json, os, re, shutil, subprocess
from deck_lib import load_json, save_json


def command_version(command):
    p = subprocess.run([command, "--version"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30)
    return (p.stdout or p.stderr).strip().splitlines()[0]


def discover_candidates(kind):
    configured = os.getenv("SOFFICE_PATH" if kind == "office" else "PDFTOPPM_PATH")
    if configured and Path(configured).is_file(): return [configured]
    found = shutil.which("soffice" if kind == "office" else "pdftoppm")
    return [found] if found else []


def discover_office():
    found = discover_candidates("office")
    if found: return found[0]
    names = ["libreoffice", "libreoffice-headless"]
    for name in names:
        path = shutil.which(name)
        if path: return path
    for path in (r"C:\Program Files\LibreOffice\program\soffice.exe", "/usr/bin/libreoffice", "/usr/bin/soffice", "/opt/libreoffice/program/soffice"):
        if Path(path).is_file(): return path
    return None


def render(deck, outdir, dpi=144, require_pdf_text=True, expected_titles=None):
    outdir = Path(outdir); outdir.mkdir(parents=True, exist_ok=True)
    result = {"pptx": str(deck), "outdir": str(outdir), "requested_dpi": dpi, "backend": None, "render_status": "unavailable", "pdf": None, "previews": []}
    if int(dpi) < 72: raise ValueError("preview DPI must be at least 72")
    office = discover_office(); raster = discover_candidates("pdftoppm")
    if not office:
        result["errors"] = ["no actual Office/LibreOffice renderer discovered; inspect environment/resources.yaml and install/authorize the platform office-renderer"]
        return result, 2
    try: result["office_version"] = command_version(office)
    except Exception as exc: result["version_warning"] = str(exc)
    try:
        run = subprocess.run([office, "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(Path(deck).resolve())], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=180)
    except subprocess.TimeoutExpired:
        result["errors"] = ["headless Office conversion exceeded 180 seconds"]; return result, 2
    result["backend"] = office; result["returncode"] = run.returncode; result["office_log"] = (run.stdout + run.stderr)[-3000:]
    pdf = outdir / (Path(deck).stem + ".pdf")
    if run.returncode != 0 or not pdf.is_file() or pdf.stat().st_size < 200:
        result["errors"] = ["actual Office conversion failed or produced no nonempty PDF"]; return result, 2
    result["pdf"] = str(pdf); result["pdf_bytes"] = pdf.stat().st_size
    if not raster:
        result["warnings"] = ["pdftoppm unavailable; actual PDF retained but there are no rendered page PNGs"]; result["render_status"] = "partial"; return result, 0
    prefix = str(outdir / "slide")
    try:
        run = subprocess.run([raster[0], "-png", "-r", str(dpi), str(pdf), prefix], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=240)
    except subprocess.TimeoutExpired:
        result["errors"] = ["PDF rasterization exceeded 240 seconds"]; return result, 2
    if run.returncode: result["errors"] = [run.stdout + run.stderr]; return result, 2
    previews = sorted(outdir.glob("slide-*.png"))
    result["previews"] = [{"path": str(p), "bytes": p.stat().st_size} for p in previews]
    result["page_count"] = len(previews)
    result["expected_page_count"] = len(expected_titles or [])
    if expected_titles and len(previews) != len(expected_titles):
        result["errors"] = [f"rendered page count {len(previews)} differs from deck model {len(expected_titles)}"]
        result["render_status"] = "fail"
        return result, 2
    result["render_status"] = "pass" if previews else "fail"
    if not previews: result["errors"] = ["no page preview PNGs rendered"]; return result, 2
    if require_pdf_text:
        text_tool = shutil.which("pdftotext")
        if text_tool:
            run = subprocess.run([text_tool, str(pdf), "-"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=60)
            result["pdf_text_check"] = {"executed": True, "characters": len(run.stdout.strip()), "searchable": bool(run.stdout.strip())}
            normalized = " ".join(run.stdout.split()).lower()
            missing = [title for title in (expected_titles or []) if " ".join(title.split()).lower() not in normalized]
            if missing:
                result["missing_expected_titles_in_pdf"] = missing
                result["render_status"] = "partial"
                result.setdefault("warnings", []).append("exported PDF text does not contain every page title; check fonts/layout and do not claim searchable PDF verified")
        else: result["pdf_text_check"] = {"executed": False, "reason": "pdftotext unavailable"}
    font_tool = shutil.which("pdffonts")
    if font_tool:
        font_run = subprocess.run([font_tool, str(pdf)], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30)
        rows = [line for line in font_run.stdout.splitlines()[2:] if line.strip()]
        result["pdf_fonts"] = {"checked": True, "raw": font_run.stdout, "all_embedded": bool(rows) and all(len(row.split()) >= 7 and row.split()[-5] == "yes" for row in rows)}
    else: result["pdf_fonts"] = {"checked": False, "reason": "pdffonts unavailable; do not claim embedded fonts"}
    result["pdf_byte_sha256"] = __import__("hashlib").sha256(pdf.read_bytes()).hexdigest()
    return result, 0


def main():
    ap = argparse.ArgumentParser(description="Export PPTX to actual PDF and per-slide PNG through discovered Office tools; fail honestly if missing.")
    ap.add_argument("pptx"); ap.add_argument("--outdir", required=True); ap.add_argument("--dpi", type=int, default=144); ap.add_argument("--report", required=True); ap.add_argument("--model")
    args = ap.parse_args()
    try:
        model = load_json(args.model) if args.model else {}
        result, code = render(Path(args.pptx), Path(args.outdir), args.dpi, expected_titles=[s.get("title", "") for s in model.get("slides", [])])
    except (OSError, ValueError) as exc:
        result, code = {"pptx": args.pptx, "render_status": "error", "errors": [str(exc)], "previews": []}, 2
    save_json(args.report, result)
    print(json.dumps({"status": result["render_status"], "pdf": result.get("pdf"), "previews": len(result["previews"]), "errors": result.get("errors", [])}, ensure_ascii=False)); return code


if __name__ == "__main__": raise SystemExit(main())

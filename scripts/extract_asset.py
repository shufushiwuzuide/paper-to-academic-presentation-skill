"""Extract actual source figures with explicit PDF page/crop or using an actual supplied PNG/JPEG."""
from pathlib import Path
import argparse, hashlib, subprocess, shutil, re
from deck_lib import load_json, save_json, source_path
from PIL import Image


def sha(path): return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def extract(asset, source_model, work, dpi):
    if not isinstance(asset, dict) or not re.fullmatch(r"[A-Za-z][A-Za-z0-9_-]{0,63}", str(asset.get("id", ""))): raise ValueError("asset needs a filesystem-safe stable slug id: [A-Za-z][A-Za-z0-9_-]{0,63}")
    crop = asset.get("crop", [0, 0, 1, 1])
    if not isinstance(crop, list) or len(crop) != 4: raise ValueError("crop must be [x,y,width,height] as normalized page/image coordinates")
    values = [float(x) for x in crop]
    x, y, w, h = values
    if x < 0 or y < 0 or w <= 0 or h <= 0 or x + w > 1 or y + h > 1: raise ValueError("normalized crop must lie within the source and have positive size")
    pdf = asset.get("source_pdf")
    if pdf:
        tool = shutil.which("pdftoppm")
        if not tool: raise RuntimeError("actual PDF page rendering requires pdftoppm from environment/resources.yaml")
        page = asset.get("page")
        if not isinstance(page, int) or isinstance(page, bool) or page < 1: raise ValueError("PDF source must have a real 1-based page number")
        pdf_path = Path(source_path(pdf, source_model)); work.mkdir(parents=True, exist_ok=True)
        prefix = str(work / (asset["id"] + "-page"))
        run = subprocess.run([tool, "-f", str(page), "-l", str(page), "-singlefile", "-r", str(dpi), "-png", str(pdf_path), prefix], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=90)
        if run.returncode: raise RuntimeError("PDF page rendering failed: " + (run.stdout + run.stderr)[-1600:])
        full = Path(prefix + ".png")
        if not full.is_file(): raise FileNotFoundError("no rendered PDF page")
        source_file = pdf_path
    else:
        path = asset.get("source_image") or asset.get("path")
        if not path: raise ValueError("provide actual source_pdf+page or source_image")
        full = Path(source_path(path, source_model)); source_file = full
    with Image.open(full) as image:
        width, height = image.size
        bounds = (round(x * width), round(y * height), round((x + w) * width), round((y + h) * height))
        if bounds[2] <= bounds[0] or bounds[3] <= bounds[1]: raise ValueError("crop becomes empty at rendering resolution")
        cropped = image.crop(bounds).convert("RGB"); target = work / (asset["id"] + ".png")
        cropped.save(target, "PNG", dpi=(dpi, dpi)); image_size = cropped.size
    return dict(asset, path=str(target.resolve()), sha256=sha(target), source_material_sha256=sha(source_file), source_width=image_size[0], source_height=image_size[1],
                crop_normalised=values, extraction_backend="pdftoppm+Pillow" if pdf else "Pillow; actual supplied image", render_dpi=dpi if pdf else None)


def main():
    ap = argparse.ArgumentParser(description="Extract source figures without inferred data; preserve all normalized page/crop and image hashes.")
    ap.add_argument("model"); ap.add_argument("--work", required=True); ap.add_argument("--out", required=True); ap.add_argument("--manifest", required=True); ap.add_argument("--dpi", type=int, default=240)
    args = ap.parse_args(); model = load_json(args.model)
    if args.dpi < 100 or args.dpi > 600: raise ValueError("asset DPI must be between 100 and 600")
    records = []
    try:
        for slide in model["slides"]:
            assets = []
            for asset in slide.get("assets", []):
                if asset.get("source_pdf") or asset.get("source_image") or not asset.get("path"):
                    asset = extract(asset, args.model, Path(args.work), args.dpi)
                asset.pop("resolved_path", None); assets.append(asset); records.append(dict(asset, slide_id=slide["id"]))
            slide["assets"] = assets
        save_json(args.out, model); save_json(args.manifest, {"status": "ok", "assets": records, "source_note": "image extraction records do not assign scientific meaning to figures; Agent checked actual captions and surrounding text"})
    except Exception as exc:
        save_json(args.manifest, {"status": "error", "asset": asset.get("id") if isinstance(asset, dict) else None, "error": str(exc)})
        print(type(exc).__name__ + ": " + str(exc)); return 2
    print("status ok assets", len(records), "model", args.out)
    return 0


if __name__ == "__main__": raise SystemExit(main())

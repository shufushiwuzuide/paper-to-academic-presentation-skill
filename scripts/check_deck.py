from deck_lib import load_json, report, save_json
import argparse, sys


def main():
    parser = argparse.ArgumentParser(description="Validate page-level claims, exact numerical evidence, notes, assets and slide constraints before PPTX generation.")
    parser.add_argument("model")
    parser.add_argument("--out", required=True, help="diagnostic JSON, written for both pass and failure")
    args = parser.parse_args()
    try:
        model = load_json(args.model)
        if not isinstance(model, dict): raise ValueError("model root must be a JSON object")
    except (OSError, ValueError) as error:
        result = {"status": "fail", "errors": [{"code": "model_unreadable", "path": args.model, "message": str(error)}], "warnings": []}
    else: result = report(model, args.model)
    save_json(args.out, result)
    print("status", result["status"], "errors", len(result["errors"]), "warnings", len(result["warnings"]))
    for item in result["errors"]: print(item["code"], item["path"], item["message"])
    return 1 if result["status"] == "fail" else 0


if __name__ == "__main__": sys.exit(main())

#!/usr/bin/env python3
"""Helper utilities to inspect/export batches for translation workers and verify batch JSONL files."""
import argparse
import json
from pathlib import Path

WS = Path(__file__).resolve().parent.parent
UNITS_PATH = WS / "data" / "source_units.jsonl"
MANIFEST_PATH = WS / "data" / "phase_manifest.json"
BATCH_DIR = WS / "data" / "batches"


def main() -> None:
    parser = argparse.ArgumentParser(description="Export batch source files for workers.")
    parser.add_argument("--phase", required=True, help="Phase name from phase_manifest.json")
    args = parser.parse_args()

    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    if args.phase not in manifest["phases"]:
        raise SystemExit(f"Unknown phase: {args.phase}")

    units_by_id = {}
    with UNITS_PATH.open("r", encoding="utf-8") as f:
        for line in f:
            if line.strip():
                u = json.loads(line)
                units_by_id[u["unit_id"]] = u

    BATCH_DIR.mkdir(parents=True, exist_ok=True)
    batches = manifest["phases"][args.phase]["batches"]
    for b in batches:
        out_p = BATCH_DIR / f"{b['batch_id']}.jsonl"
        with out_p.open("w", encoding="utf-8") as f:
            for uid in b["unit_ids"]:
                f.write(json.dumps(units_by_id[uid], ensure_ascii=False) + "\n")
    print(f"Exported {len(batches)} batch files for {args.phase} into {BATCH_DIR}")


if __name__ == "__main__":
    main()

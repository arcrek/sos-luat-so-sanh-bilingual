#!/usr/bin/env python3
"""QA validator for translated Comparative Law units."""
import argparse
import json
import re
import sys
from pathlib import Path

WS = Path(__file__).resolve().parent.parent
UNITS_PATH = WS / "data" / "source_units.jsonl"
GLOSSARY_PATH = WS / "glossary.json"
TRANS_DIR = WS / "translations"

BRITISH_SPELLING_PATTERNS = [
    (r"\bharmonisation\b", "harmonization"),
    (r"\borganisation\b", "organization"),
    (r"\bsystematisation\b", "systematization"),
    (r"\bmodernisation\b", "modernization"),
    (r"\bglobalisation\b", "globalization"),
    (r"\bstandardisation\b", "standardization"),
    (r"\bspecialised\b", "specialized"),
    (r"\bcharacterised\b", "characterized"),
    (r"\bcentralised\b", "centralized"),
    (r"\bdecentralised\b", "decentralized"),
    (r"\banalyse[ds]?\b", "analyze/analyzed/analyzes"),
    (r"\brealise[ds]?\b", "realize/realized"),
    (r"\brecognise[ds]?\b", "recognize/recognized"),
    (r"\bemphasise[ds]?\b", "emphasize/emphasized"),
    (r"\bcategorise[ds]?\b", "categorize/categorized"),
    (r"\bdefence\b", "defense"),
    (r"\boffence\b", "offense"),
    (r"\bcentre\b", "center"),
    (r"\bjudgement\b", "judgment"),
    (r"\bfavour\b", "favor"),
    (r"\blabour\b", "labor"),
    (r"\bbehaviour\b", "behavior"),
    (r"\bprogramme\b", "program"),
]


def load_source_units() -> list[dict]:
    units = []
    with UNITS_PATH.open("r", encoding="utf-8") as f:
        for line in f:
            if line.strip():
                units.append(json.loads(line))
    return units


def load_translations(trans_file: str | None = None) -> tuple[dict[str, dict], list[str]]:
    trans: dict[str, dict] = {}
    duplicates: list[str] = []
    paths = [Path(trans_file)] if trans_file else (sorted(TRANS_DIR.glob("*.jsonl")) if TRANS_DIR.exists() else [])
    for path in paths:
        if not path.exists():
            continue
        with path.open("r", encoding="utf-8") as f:
            for lineno, line in enumerate(f, 1):
                if not line.strip():
                    continue
                try:
                    obj = json.loads(line)
                except json.JSONDecodeError as e:
                    print(f"[ERROR] Malformed JSON in {path.name}:{lineno}: {e}", file=sys.stderr)
                    sys.exit(2)
                uid = obj["unit_id"]
                if uid in trans:
                    duplicates.append(f"{uid} ({path.name})")
                trans[uid] = obj
    return trans, duplicates


def main() -> None:
    parser = argparse.ArgumentParser(description="Validate translated Comparative Law units.")
    parser.add_argument("--phase", action="append", help="Phase name(s) to check; omit for all phases")
    parser.add_argument("--unit-ids", help="Comma-separated specific unit_ids to check (e.g. for sample mode)")
    parser.add_argument("--trans-file", help="Optional single translation JSONL file (instead of scanning translations/*.jsonl)")
    parser.add_argument("--strict-ratio", action="store_true", help="Fail on unreviewed length-ratio outliers")
    parser.add_argument("--report", help="Optional path to save JSON report")
    args = parser.parse_args()

    units = load_source_units()
    all_unit_ids = {u["unit_id"] for u in units}
    glossary = json.loads(GLOSSARY_PATH.read_text(encoding="utf-8"))
    trans, duplicate_uids = load_translations(args.trans_file)

    if args.unit_ids:
        target_set = {x.strip() for x in args.unit_ids.split(",") if x.strip()}
        unknown = sorted(target_set - all_unit_ids)
        if unknown:
            print(f"[ERROR] Unknown unit_ids requested: {unknown}", file=sys.stderr)
            sys.exit(2)
        target_units = [u for u in units if u["unit_id"] in target_set]
    elif args.phase:
        target_phases = set(args.phase)
        target_units = [u for u in units if u["phase"] in target_phases]
    else:
        target_units = units

    missing = []
    empty = []
    table_dim_errors = []
    glossary_violations = []
    british_warnings = []
    anomaly_missing_notes = []
    ratio_outliers = []

    forbidden = glossary.get("forbidden_mistranslations", [])

    for u in target_units:
        uid = u["unit_id"]
        if uid not in trans:
            missing.append(uid)
            continue
        t = trans[uid]

        if u["kind"] == "paragraph":
            en_text = (t.get("en") or "").strip()
            if not en_text:
                empty.append(uid)
                continue
            vi_text = u["text"]

            # Length ratio check (skip short headings/labels < 50 chars; strip [Note: ...] before measuring)
            en_for_ratio = re.sub(r"\s*\[Note:[^\]]+\]", "", en_text).strip()
            if len(vi_text) >= 50:
                ratio = len(en_for_ratio) / max(1, len(vi_text))
                if ratio < 0.65 or ratio > 1.45:
                    if not t.get("ratio_reviewed"):
                        ratio_outliers.append({
                            "unit_id": uid,
                            "vi_chars": len(vi_text),
                            "en_chars": len(en_for_ratio),
                            "ratio": round(ratio, 3),
                            "vi_preview": vi_text[:80],
                            "en_preview": en_for_ratio[:80],
                        })

            # Forbidden mistranslations
            lower_en = en_text.lower()
            for item in forbidden:
                if item["bad"].lower() in lower_en:
                    glossary_violations.append({
                        "unit_id": uid,
                        "bad": item["bad"],
                        "use_instead": item["use_instead"],
                    })

            # British spelling consistency check
            for pat, us_form in BRITISH_SPELLING_PATTERNS:
                if re.search(pat, en_text, re.IGNORECASE):
                    british_warnings.append({
                        "unit_id": uid,
                        "pattern": pat,
                        "use_instead": us_form,
                    })

            # Anomaly tag check
            if u.get("anomaly") and "[Note:" not in en_text:
                anomaly_missing_notes.append(uid)

        elif u["kind"] == "table":
            en_rows = t.get("en_rows")
            vi_rows = u["rows"]
            if not isinstance(en_rows, list) or len(en_rows) != len(vi_rows):
                table_dim_errors.append(f"{uid}: row count mismatch (en={len(en_rows) if isinstance(en_rows, list) else 'None'} vs vi={len(vi_rows)})")
                continue
            for r_idx, (er, vr) in enumerate(zip(en_rows, vi_rows)):
                if not isinstance(er, list) or len(er) != len(vr):
                    table_dim_errors.append(f"{uid} row {r_idx}: col count mismatch")
                else:
                    for c_idx, (ec, vc) in enumerate(zip(er, vr)):
                        ec_clean = (ec or "").strip()
                        vc_clean = vc.strip()
                        if vc_clean and not ec_clean:
                            empty.append(f"{uid}[{r_idx},{c_idx}]")
                        if len(vc_clean) >= 50 and ec_clean:
                            ratio = len(ec_clean) / max(1, len(vc_clean))
                            if (ratio < 0.65 or ratio > 1.45) and not t.get("ratio_reviewed"):
                                ratio_outliers.append({
                                    "unit_id": f"{uid}[{r_idx},{c_idx}]",
                                    "vi_chars": len(vc_clean),
                                    "en_chars": len(ec_clean),
                                    "ratio": round(ratio, 3),
                                    "vi_preview": vc_clean[:80],
                                    "en_preview": ec_clean[:80],
                                })
                        lower_ec = ec_clean.lower()
                        for item in forbidden:
                            if item["bad"].lower() in lower_ec:
                                glossary_violations.append({
                                    "unit_id": f"{uid}[{r_idx},{c_idx}]",
                                    "bad": item["bad"],
                                    "use_instead": item["use_instead"],
                                })
                        for pat, us_form in BRITISH_SPELLING_PATTERNS:
                            if re.search(pat, ec_clean, re.IGNORECASE):
                                british_warnings.append({
                                    "unit_id": f"{uid}[{r_idx},{c_idx}]",
                                    "pattern": pat,
                                    "use_instead": us_form,
                                })

    report = {
        "checked_units": len(target_units),
        "translated_units": len(target_units) - len(missing),
        "duplicate_unit_ids_count": len(duplicate_uids),
        "duplicate_unit_ids": duplicate_uids[:30],
        "missing_count": len(missing),
        "missing": missing[:50],
        "empty_count": len(empty),
        "empty": empty[:50],
        "table_dim_errors": table_dim_errors,
        "glossary_violations_count": len(glossary_violations),
        "glossary_violations": glossary_violations[:50],
        "british_spelling_warnings_count": len(british_warnings),
        "british_spelling_warnings": british_warnings[:30],
        "anomaly_missing_notes": anomaly_missing_notes,
        "ratio_outliers_count": len(ratio_outliers),
        "ratio_outliers": ratio_outliers[:50],
    }

    if args.report:
        Path(args.report).parent.mkdir(parents=True, exist_ok=True)
        Path(args.report).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"QA Checked: {report['translated_units']}/{report['checked_units']} units (duplicate IDs: {report['duplicate_unit_ids_count']})")
    print(f"  Missing: {report['missing_count']} | Empty: {report['empty_count']} | Table dim errors: {len(table_dim_errors)}")
    print(f"  Glossary violations: {report['glossary_violations_count']} | Missing anomaly [Note:]: {len(anomaly_missing_notes)}")
    print(f"  British spelling warnings: {report['british_spelling_warnings_count']} | Length ratio outliers: {report['ratio_outliers_count']}")

    blocking = (
        report["duplicate_unit_ids_count"] > 0
        or report["missing_count"] > 0
        or report["empty_count"] > 0
        or len(table_dim_errors) > 0
        or report["glossary_violations_count"] > 0
        or len(anomaly_missing_notes) > 0
        or report["british_spelling_warnings_count"] > 0
        or (args.strict_ratio and report["ratio_outliers_count"] > 0)
    )
    if blocking:
        if missing:
            print("  Sample missing:", missing[:15])
        if glossary_violations:
            print("  Sample glossary violations:", glossary_violations[:10])
        if british_warnings:
            print("  Sample British spellings:", british_warnings[:10])
        if anomaly_missing_notes:
            print("  Missing anomaly notes:", anomaly_missing_notes)
        if ratio_outliers:
            print("  Sample ratio outliers:", ratio_outliers[:10])
        sys.exit(1)
    print("QA PASSED!")


if __name__ == "__main__":
    main()

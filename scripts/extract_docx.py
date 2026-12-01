#!/usr/bin/env python3
"""Extract SOS - LUẬT SO SÁNH.docx into structured JSONL units, anomaly report, and phase/batch manifest."""
import json
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

WS = Path(__file__).resolve().parent.parent
SRC_DOCX = WS / "source" / "SOS - LUẬT SO SÁNH.docx"
DATA_DIR = WS / "data"
DATA_DIR.mkdir(parents=True, exist_ok=True)

NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}


def clean_ws(text: str) -> str:
    return text.strip()


def detect_part(body_idx: int) -> str:
    if body_idx < 315:
        return "part1_intros"
    elif body_idx < 588:
        return "part2_conclusions"
    elif body_idx < 1268:
        return "part3_theory"
    elif body_idx < 2215:
        return "part4_essays"
    else:
        return "part5_outcomes"


def detect_heading_level(text: str, style: str, part: str, body_idx: int) -> int:
    # Demote internal essay body labels like "BÀI LÀM" or "3. Phân tích – Bình luận"
    if re.match(r"^(BÀI LÀM|PHẦN MỞ BÀI|PHẦN THÂN BÀI|PHẦN KẾT BÀI|KẾT LUẬN)\b", text, re.IGNORECASE):
        return 0
    if style == "Heading1":
        return 2
    if style == "Heading2":
        return 3
    if re.match(r"^Vấn đề \d+\.\s", text) and len(text) < 160:
        return 2
    if re.match(r"^Vấn đề \d+\.\d+\.", text) and len(text) < 180:
        return 3
    if part == "part4_essays" and body_idx >= 1332:
        if re.match(r"^(Đề bài:|Đề \d+[:.]|\d+\.\s)", text) and len(text) < 260:
            if text.startswith("Đề bài"):
                return 2
            # Exclude internal section labels like "3. Phân tích – Bình luận"
            if re.match(r"^\d{1,2}\.\s+Phân tích\s*[–-]\s*Bình luận", text):
                return 0
            if re.match(r"^\d{1,2}\.\s+(Phân tích|So sánh|Bình luận|Chứng minh|Mô tả|Thế nào|Lý giải|Án lệ|Đặc điểm|Hành nghề|Mô hình)", text):
                return 2
    if part == "part5_outcomes":
        if re.match(r"^[123][ABC]\d+\.\s", text) and len(text) < 260:
            return 2
    return 0


def main() -> None:
    with zipfile.ZipFile(SRC_DOCX) as z:
        root = ET.fromstring(z.read("word/document.xml"))

    body = list(root.find("w:body", NS))
    units = []
    anomalies = []
    uid_counter = 0

    # Track current major topic per part to detect heading/content anomalies
    seen_headings_by_part: dict[tuple[str, str], list[str]] = {}
    current_major_topic: dict[str, str] = {}
    current_subtopic_anomaly: str | None = None

    for body_idx, el in enumerate(body):
        tag = el.tag.split("}")[-1]
        if tag not in ("p", "tbl"):
            continue

        part = detect_part(body_idx)

        if tag == "p":
            raw_text = "".join(el.itertext())
            text = clean_ws(raw_text)
            if not text:
                continue
            pStyle = el.find("w:pPr/w:pStyle", NS)
            style = pStyle.attrib.get(f"{{{NS['w']}}}val", "Normal") if pStyle is not None else "Normal"
            h_level = detect_heading_level(text, style, part, body_idx)
            words = len(text.split())

            uid_counter += 1
            unit_id = f"u{uid_counter:04d}"

            # Anomaly detection
            anomaly = None
            m_major = re.match(r"^Vấn đề (\d+)\.\s*(.+)$", text)
            m_sub = re.match(r"^Vấn đề (\d+)\.(\d+)\.\s*(.+)$", text)

            if m_major and not m_sub:
                current_major_topic[part] = f"Vấn đề {m_major.group(1)}: {m_major.group(2)}"
                current_subtopic_anomaly = None
            elif m_sub:
                major_num = m_sub.group(1)
                sub_title = m_sub.group(3)
                current_subtopic_anomaly = None
                # Check Common Law section (Topic 3) referencing Civil Law
                if major_num == "3" and re.search(r"Civil Law", sub_title, re.IGNORECASE):
                    anomaly = (
                        f"In the source document, '{text}' appears under Topic 3 (Common Law) "
                        "but its heading and body text discuss Civil Law; translated faithfully as written."
                    )
                    current_subtopic_anomaly = anomaly
                # Check duplicate subtopic title within same part & major topic
                key = (part, f"VD{major_num}:{sub_title.lower()}")
                if key in seen_headings_by_part:
                    prev = ", ".join(seen_headings_by_part[key])
                    dup_msg = (
                        f"Duplicate heading in source document: '{text}' repeats an earlier subtopic "
                        f"({prev}) in the same section; translated faithfully as written."
                    )
                    anomaly = f"{anomaly} {dup_msg}".strip() if anomaly else dup_msg
                    current_subtopic_anomaly = anomaly
                seen_headings_by_part.setdefault(key, []).append(unit_id)
            else:
                # Clear subtopic anomaly when entering a new Part
                if body_idx in (0, 315, 588, 1268, 2215):
                    current_subtopic_anomaly = None

            if anomaly:
                anomalies.append({
                    "unit_id": unit_id,
                    "body_idx": body_idx,
                    "part": part,
                    "text": text[:200],
                    "anomaly": anomaly,
                })

            units.append({
                "unit_id": unit_id,
                "body_idx": body_idx,
                "kind": "paragraph",
                "part": part,
                "style": style,
                "heading_level": h_level,
                "words": words,
                "text": text,
                "anomaly": anomaly,
            })

        elif tag == "tbl":
            rows = []
            words = 0
            for tr in el.findall("w:tr", NS):
                row_cells = []
                for tc in tr.findall("w:tc", NS):
                    # Preserve paragraph breaks inside cells using \n
                    cell_paras = ["".join(p.itertext()).strip() for p in tc.findall("w:p", NS)]
                    cell_text = "\n".join([p for p in cell_paras if p])
                    row_cells.append(cell_text)
                    words += len(cell_text.split())
                rows.append(row_cells)
            uid_counter += 1
            unit_id = f"u{uid_counter:04d}"
            units.append({
                "unit_id": unit_id,
                "body_idx": body_idx,
                "kind": "table",
                "part": part,
                "style": "Table",
                "heading_level": 0,
                "words": words,
                "rows": rows,
                "anomaly": None,
            })

    # Assign phases cleanly:
    # Phase 1: part3_theory
    # Phase 2: part5_outcomes
    # Phases 3-7: part4_essays split evenly into 5 phases along essay boundaries
    # Phase 8: part1_intros + part2_conclusions
    p4_units = [u for u in units if u["part"] == "part4_essays"]
    p4_total_words = sum(u["words"] for u in p4_units)
    target_p4_per_phase = p4_total_words / 5.0

    # Find split indices inside p4_units at heading_level == 2 boundaries
    p4_phase_names = ["phase3_p4a", "phase4_p4b", "phase5_p4c", "phase6_p4d", "phase7_p4e"]
    p4_assignment: dict[str, str] = {}
    cur_p4_idx = 0
    acc_words = 0
    for i, u in enumerate(p4_units):
        if (
            cur_p4_idx < 4
            and acc_words >= target_p4_per_phase * (cur_p4_idx + 1)
            and u["heading_level"] == 2
        ):
            cur_p4_idx += 1
        p4_assignment[u["unit_id"]] = p4_phase_names[cur_p4_idx]
        acc_words += u["words"]

    for u in units:
        p = u["part"]
        if p == "part3_theory":
            u["phase"] = "phase1_part3"
        elif p == "part5_outcomes":
            u["phase"] = "phase2_part5"
        elif p == "part4_essays":
            u["phase"] = p4_assignment[u["unit_id"]]
        else:
            u["phase"] = "phase8_p1p2"

    # Write source_units.jsonl
    units_path = DATA_DIR / "source_units.jsonl"
    with units_path.open("w", encoding="utf-8") as f:
        for u in units:
            f.write(json.dumps(u, ensure_ascii=False) + "\n")

    # Build phase & batch manifest (~3,500 words per batch, breaking cleanly on heading or paragraph boundary)
    phase_order = [
        "phase1_part3",
        "phase2_part5",
        "phase3_p4a",
        "phase4_p4b",
        "phase5_p4c",
        "phase6_p4d",
        "phase7_p4e",
        "phase8_p1p2",
    ]
    manifest = {"total_units": len(units), "total_paragraphs": sum(1 for u in units if u["kind"] == "paragraph"), "total_tables": sum(1 for u in units if u["kind"] == "table"), "total_words": sum(u["words"] for u in units), "phases": {}}

    for ph in phase_order:
        ph_units = [u for u in units if u["phase"] == ph]
        batches = []
        cur_batch = []
        cur_words = 0
        batch_num = 1
        for u in ph_units:
            # Start a new batch if current batch >= 3200 words (or >= 2600 words and hitting a heading)
            if cur_batch and (cur_words >= 3400 or (cur_words >= 2400 and u["heading_level"] in (2, 3))):
                batches.append({
                    "batch_id": f"{ph}_b{batch_num:02d}",
                    "phase": ph,
                    "start_unit": cur_batch[0]["unit_id"],
                    "end_unit": cur_batch[-1]["unit_id"],
                    "unit_count": len(cur_batch),
                    "words": cur_words,
                    "unit_ids": [x["unit_id"] for x in cur_batch],
                })
                batch_num += 1
                cur_batch = []
                cur_words = 0
            cur_batch.append(u)
            cur_words += u["words"]
        if cur_batch:
            batches.append({
                "batch_id": f"{ph}_b{batch_num:02d}",
                "phase": ph,
                "start_unit": cur_batch[0]["unit_id"],
                "end_unit": cur_batch[-1]["unit_id"],
                "unit_count": len(cur_batch),
                "words": cur_words,
                "unit_ids": [x["unit_id"] for x in cur_batch],
            })
        manifest["phases"][ph] = {
            "unit_count": len(ph_units),
            "words": sum(u["words"] for u in ph_units),
            "table_count": sum(1 for u in ph_units if u["kind"] == "table"),
            "batch_count": len(batches),
            "batches": batches,
        }

    with (DATA_DIR / "phase_manifest.json").open("w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)

    with (DATA_DIR / "anomalies.json").open("w", encoding="utf-8") as f:
        json.dump(anomalies, f, ensure_ascii=False, indent=2)

    print(f"Extracted {manifest['total_units']} units ({manifest['total_paragraphs']} paragraphs, {manifest['total_tables']} tables), {manifest['total_words']:,} words")
    print(f"Detected {len(anomalies)} source anomalies:")
    for a in anomalies:
        print(f"  - {a['unit_id']} ({a['part']}): {a['text'][:90]}")
    print("\nPhase summary:")
    for ph in phase_order:
        info = manifest["phases"][ph]
        print(f"  {ph:14s}: {info['unit_count']:4d} units | {info['words']:7,d} words | {info['table_count']} tables | {info['batch_count']:2d} batches")


if __name__ == "__main__":
    main()

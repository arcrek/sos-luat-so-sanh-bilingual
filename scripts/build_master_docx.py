#!/usr/bin/env python3
"""Build a single A4-landscape paragraph-aligned bilingual Word (.docx) document (EN left, VN right)."""
import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

WS = Path(__file__).resolve().parent.parent
UNITS_PATH = WS / "data" / "source_units.jsonl"
GLOSSARY_PATH = WS / "glossary.json"
TRANS_DIR = WS / "translations"

PART_TITLES = {
    "part1_intros": ("Part I. Sample Introductions (Topics 1–7)", "Phần I. Mở bài mẫu (Vấn đề 1–7)"),
    "part2_conclusions": ("Part II. Sample Conclusions (Topics 1–7)", "Phần II. Kết bài mẫu (Vấn đề 1–7)"),
    "part3_theory": ("Part III. Core Comparative Law Theory (Topics 1–7)", "Phần III. Lý thuyết chuyên sâu (Vấn đề 1–7)"),
    "part4_essays": ("Part IV. Comparative Law Analytical Essays (53 Prompts)", "Phần IV. Đề bài & Bài luận phân tích chuyên sâu"),
    "part5_outcomes": ("Part V. Learning Outcomes Matrix & Q&A (1A1–3C7)", "Phần V. Ma trận mục tiêu & Bộ câu hỏi chuẩn đầu ra (1A1–3C7)"),
}

# Colors
NAVY = "1B365D"
SLATE_BG = "EEF2F7"
ALT_BG = "F9FAFC"
BORDER_COLOR = "CBD5E1"
NOTE_COLOR = RGBColor(0x9A, 0x34, 0x12)


def set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=BORDER_COLOR) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def set_table_fixed_layout(table, col_widths_cm: list[float] | None = None) -> None:
    tblPr = table._tbl.tblPr
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)
    if col_widths_cm:
        total_dxa = int(round(sum(col_widths_cm) * 566.929))
        tblW = tblPr.find(qn("w:tblW"))
        if tblW is None:
            tblW = OxmlElement("w:tblW")
            tblPr.append(tblW)
        tblW.set(qn("w:w"), str(total_dxa))
        tblW.set(qn("w:type"), "dxa")
        tblGrid = table._tbl.tblGrid
        if tblGrid is not None:
            grid_cols = tblGrid.findall(qn("w:gridCol"))
            for gc, w_cm in zip(grid_cols, col_widths_cm):
                gc.set(qn("w:w"), str(int(round(w_cm * 566.929))))


def add_formatted_runs(p, text: str, base_bold: bool = False, font_size: float = 9.5, text_color: RGBColor | None = None) -> None:
    """Render plain text with basic italic *...* and [Note: ...] highlighting."""
    # Split out [Note: ...] blocks first
    note_parts = re.split(r"(\[Note:[^\]]+\])", text)
    for part in note_parts:
        if not part:
            continue
        if part.startswith("[Note:") and part.endswith("]"):
            # Entire [Note: ...] block is styled italic; strip any stray markdown asterisks inside it
            r = p.add_run(part.replace("*", ""))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size - 0.5)
            r.font.color.rgb = NOTE_COLOR
            continue
        # Handle *italic* spans cleanly
        tokens = re.split(r"(\*[^*\n]+\*)", part)
        for tok in tokens:
            if not tok:
                continue
            is_italic = tok.startswith("*") and tok.endswith("*") and len(tok) > 2
            content = tok[1:-1] if is_italic else tok
            r = p.add_run(content)
            r.bold = base_bold
            r.italic = is_italic
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            if text_color is not None:
                r.font.color.rgb = text_color


def create_bilingual_table(doc: Document):
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    set_table_fixed_layout(tbl, [13.35, 13.35])

    col_w = Cm(13.35)
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)

    headers = ("English (Comparative Law)", "Tiếng Việt (Bản gốc)")
    for idx, label in enumerate(headers):
        cell = hdr_row.cells[idx]
        cell.width = col_w
        set_cell_shading(cell, NAVY)
        set_cell_margins(cell, top=90, bottom=90, left=130, right=130)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(label)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    return tbl


def add_bilingual_row(tbl, en_text: str, vi_text: str, is_sub_label: bool = False, alt: bool = False) -> None:
    row = tbl.add_row()
    # Only apply cantSplit to rows under ~2200 chars so ultra-long paragraphs still paginate safely
    if max(len(en_text), len(vi_text)) < 2200:
        set_row_cant_split(row)
    col_w = Cm(13.35)
    bg = SLATE_BG if is_sub_label else (ALT_BG if alt else None)

    for idx, txt in enumerate((en_text, vi_text)):
        cell = row.cells[idx]
        cell.width = col_w
        if bg:
            set_cell_shading(cell, bg)
        set_cell_margins(cell, top=70, bottom=70, left=120, right=120)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.12
        add_formatted_runs(p, txt, base_bold=is_sub_label, font_size=9.5)


def add_fullwidth_table(doc: Document, title: str, rows_data: list[list[str]], header_hex: str, fallback_header: list[str] | None = None) -> None:
    p_lbl = doc.add_paragraph()
    p_lbl.paragraph_format.space_before = Pt(6)
    p_lbl.paragraph_format.space_after = Pt(3)
    r_lbl = p_lbl.add_run(title)
    r_lbl.bold = True
    r_lbl.italic = True
    r_lbl.font.name = "Calibri"
    r_lbl.font.size = Pt(9.5)
    r_lbl.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    if not rows_data:
        return
    # Handle 1-row data-only continuation tables (e.g., Part V u2169/u2296) by prepending their matrix header
    has_header = len(rows_data) > 1
    render_rows = list(rows_data)
    if not has_header and fallback_header and len(fallback_header) == len(rows_data[0]):
        render_rows = [fallback_header] + render_rows
        has_header = True

    ncols = max(len(r) for r in render_rows)
    col_w_cm = round(26.7 / ncols, 2)
    tbl = doc.add_table(rows=len(render_rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    set_table_fixed_layout(tbl, [col_w_cm] * ncols)
    col_w = Cm(col_w_cm)

    for r_idx, row_vals in enumerate(render_rows):
        row = tbl.rows[r_idx]
        is_header = has_header and (r_idx == 0)
        if is_header:
            set_row_header(row)
        # Guard cantSplit so tall multi-bullet cells can paginate cleanly on A4 landscape
        if max((len(c) for c in row_vals), default=0) < 1000:
            set_row_cant_split(row)
        for c_idx in range(ncols):
            cell = row.cells[c_idx]
            cell.width = col_w
            set_cell_margins(cell, top=60, bottom=60, left=90, right=90)
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            if is_header:
                set_cell_shading(cell, header_hex)
            elif r_idx % 2 == 1:
                set_cell_shading(cell, ALT_BG)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.1
            txt_color = RGBColor(0xFF, 0xFF, 0xFF) if is_header else None
            for line_i, line in enumerate(val.split("\n")):
                if line_i > 0:
                    p = cell.add_paragraph()
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(1)
                    p.paragraph_format.line_spacing = 1.1
                add_formatted_runs(p, line, base_bold=is_header, font_size=9.0, text_color=txt_color)


def load_source_units() -> list[dict]:
    with UNITS_PATH.open("r", encoding="utf-8") as f:
        return [json.loads(line) for line in f if line.strip()]


def load_translations(trans_file: str | None = None) -> dict[str, dict]:
    trans: dict[str, dict] = {}
    paths = [Path(trans_file)] if trans_file else (sorted(TRANS_DIR.glob("*.jsonl")) if TRANS_DIR.exists() else [])
    for path in paths:
        if not path.exists():
            continue
        with path.open("r", encoding="utf-8") as f:
            for line in f:
                if line.strip():
                    obj = json.loads(line)
                    trans[obj["unit_id"]] = obj
    return trans


def add_glossary_appendix(doc: Document, glossary: dict) -> None:
    doc.add_heading("Appendix: Locked Comparative Law Glossary (EN – VN)", level=1)
    meta = glossary.get("metadata", {})
    p_intro = doc.add_paragraph()
    p_intro.paragraph_format.space_after = Pt(6)
    r = p_intro.add_run(
        f"Spelling standard: {meta.get('spelling_standard', 'American English')}. "
        f"{meta.get('foreign_term_rule', '')} {meta.get('anomaly_rule', '')}"
    )
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.italic = True

    terms = glossary.get("terms", [])
    tbl = doc.add_table(rows=len(terms) + 1, cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    widths_cm = [8.5, 7.5, 4.0, 6.7]
    set_table_fixed_layout(tbl, widths_cm)
    widths = tuple(Cm(w) for w in widths_cm)
    headers = ("English (Comparative Law)", "Tiếng Việt", "Category", "Usage Notes")

    hdr = tbl.rows[0]
    set_row_header(hdr)
    set_row_cant_split(hdr)
    for i, h in enumerate(headers):
        c = hdr.cells[i]
        c.width = widths[i]
        set_cell_shading(c, NAVY)
        set_cell_margins(c, top=70, bottom=70, left=90, right=90)
        p = c.paragraphs[0]
        run = p.add_run(h)
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(9.0)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for idx, item in enumerate(terms, 1):
        row = tbl.rows[idx]
        set_row_cant_split(row)
        vals = (item["en"], item["vi"], item.get("category", ""), item.get("notes", ""))
        for i, v in enumerate(vals):
            c = row.cells[i]
            c.width = widths[i]
            if idx % 2 == 0:
                set_cell_shading(c, ALT_BG)
            set_cell_margins(c, top=50, bottom=50, left=90, right=90)
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(v)
            run.bold = (i == 0)
            run.font.name = "Calibri"
            run.font.size = Pt(8.5)
    doc.add_page_break()


def main() -> None:
    parser = argparse.ArgumentParser(description="Build bilingual EN-VN Comparative Law master DOCX.")
    parser.add_argument("--out", required=True, help="Output .docx path")
    parser.add_argument("--title", default="COMPARATIVE LAW — BILINGUAL STUDY GUIDE (EN – VN)", help="Document title")
    parser.add_argument("--subtitle", default="SOS - LUẬT SO SÁNH | Paragraph-Aligned Academic Translation", help="Document subtitle")
    parser.add_argument("--unit-ids", help="Comma-separated unit_ids for sample build")
    parser.add_argument("--trans-file", help="Optional single translation JSONL file")
    parser.add_argument("--phases", help="Comma-separated phase names to include; default = all translated units")
    parser.add_argument("--require-complete", action="store_true", help="Fail if any unit in scope lacks a translation")
    parser.add_argument("--no-glossary", action="store_true", help="Omit front glossary appendix")
    args = parser.parse_args()

    units = load_source_units()
    trans = load_translations(args.trans_file)
    glossary = json.loads(GLOSSARY_PATH.read_text(encoding="utf-8"))

    if args.unit_ids:
        wanted = {x.strip() for x in args.unit_ids.split(",") if x.strip()}
        selected = [u for u in units if u["unit_id"] in wanted]
    elif args.phases:
        wanted_p = {x.strip() for x in args.phases.split(",") if x.strip()}
        selected = [u for u in units if u["phase"] in wanted_p]
    else:
        if args.require_complete:
            selected = units
        else:
            selected = [u for u in units if u["unit_id"] in trans]

    if args.require_complete:
        missing = [u["unit_id"] for u in selected if u["unit_id"] not in trans]
        if missing:
            raise SystemExit(f"ERROR: {len(missing)} units missing translations (first 10: {missing[:10]})")

    doc = Document()

    # Configure A4 Landscape with balanced margins (29.7cm x 21.0cm, 1.5cm L/R -> 26.7cm content width)
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Cm(29.7)
    section.page_height = Cm(21.0)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)

    # Configure base styles
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # Cover / Header Block
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(24)
    p_title.paragraph_format.space_after = Pt(6)
    rt = p_title.add_run(args.title)
    rt.bold = True
    rt.font.name = "Calibri"
    rt.font.size = Pt(20)
    rt.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(12)
    rs = p_sub.add_run(args.subtitle)
    rs.font.name = "Calibri"
    rs.font.size = Pt(12)
    rs.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_meta.paragraph_format.space_after = Pt(18)
    rm = p_meta.add_run(
        f"Format: A4 Landscape, Paragraph-Aligned 2-Column Bilingual (Left: English — Right: Vietnamese)\n"
        f"Included Units: {len(selected):,} ({sum(1 for u in selected if u['kind']=='paragraph'):,} paragraphs, "
        f"{sum(1 for u in selected if u['kind']=='table')} tables) | Source Words: {sum(u['words'] for u in selected):,}\n"
        f"Use Word's Navigation Pane (View -> Navigation Pane) and Ctrl+F to jump directly to any Topic, Essay Prompt, or 1A1–3C7 Question."
    )
    rm.font.name = "Calibri"
    rm.font.size = Pt(9.5)
    rm.font.color.rgb = RGBColor(0x33, 0x41, 0x55)

    doc.add_page_break()

    if not args.no_glossary:
        add_glossary_appendix(doc, glossary)

    current_part = None
    active_tbl = None
    row_counter = 0

    for u in selected:
        uid = u["unit_id"]
        t = trans.get(uid, {})

        # New major Part -> Heading 1
        if u["part"] != current_part:
            current_part = u["part"]
            active_tbl = None
            en_pt, vi_pt = PART_TITLES.get(current_part, (current_part, current_part))
            doc.add_heading(f"{en_pt} | {vi_pt}", level=1)

        if u["kind"] == "table":
            # Break active 2-column table and render full-width EN stacked above VN
            active_tbl = None
            en_rows = t.get("en_rows", [["[MISSING TRANSLATION]"]])
            vi_rows = u["rows"]
            en_fallback = ["Learning Objectives by Topic", "Level 1", "Level 2", "Level 3"] if u["part"] == "part5_outcomes" else None
            vi_fallback = ["MT VĐ", "Bậc 1", "Bậc 2", "Bậc 3"] if u["part"] == "part5_outcomes" else None
            add_fullwidth_table(doc, f"Table ({uid}) — English (Comparative Law)", en_rows, NAVY, fallback_header=en_fallback)
            add_fullwidth_table(doc, f"Bảng gốc ({uid}) — Tiếng Việt", vi_rows, "334155", fallback_header=vi_fallback)
            continue

        en_text = (t.get("en") or "[PENDING TRANSLATION]").strip()
        vi_text = u["text"]
        h_level = u.get("heading_level", 0)

        if h_level in (2, 3):
            # Start a fresh section heading for Navigation Pane + fresh 2-column table for Word performance
            active_tbl = None
            # Strip [Note: ...] and *italic* markers from Navigation Pane heading text for cleanliness
            en_heading_clean = re.sub(r"\s*\[Note:[^\]]+\]", "", en_text).replace("*", "").strip()
            heading_label = f"{en_heading_clean[:120]}  —  {vi_text[:100]}"
            doc.add_heading(heading_label, level=h_level)
            active_tbl = create_bilingual_table(doc)
            row_counter = 0
            add_bilingual_row(active_tbl, en_text, vi_text, is_sub_label=True, alt=False)
        else:
            if active_tbl is None:
                active_tbl = create_bilingual_table(doc)
                row_counter = 0
            is_label = (u.get("style") == "Heading3") or (len(vi_text) < 45 and re.match(r"^(Mở bài|MỞ BÀI|Kết bài|KẾT BÀI)\s+\d", vi_text) is not None)
            add_bilingual_row(active_tbl, en_text, vi_text, is_sub_label=is_label, alt=(row_counter % 2 == 1))
            row_counter += 1

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    print(f"Built {out_path} ({out_path.stat().st_size:,} bytes, {len(selected)} units)")


if __name__ == "__main__":
    main()

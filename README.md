# SOS - LUẬT SO SÁNH — Bilingual Comparative Law Study Guide (EN – VN)

Full academic translation of `SOS - LUẬT SO SÁNH.docx` (**316,630 words**, **2,528 paragraphs**, **4 tables**) into standardized Comparative Law English, compiled into a single A4-landscape, paragraph-aligned 2-column Word document (**Left: English — Right: Vietnamese**).

## Standards & Architecture
- **Terminology**: Locked in [`glossary.json`](glossary.json) following international Comparative Law scholarship (Zweigert & Kötz, Glenn, Glendon, Bogdan) with American English spelling and canonical French/German/Latin institutional terms preserved with concise English glosses on first mention per topic.
- **Fidelity**: Verbatim Vietnamese source column; detected source anomalies (e.g., `Vấn đề 3.3` & `3.4` placed under Common Law while discussing Civil Law) are translated faithfully with explicit `[Note: ...]` tags in the English column.
- **Pipeline**:
  - `scripts/extract_docx.py` → extracts `data/source_units.jsonl`, `data/anomalies.json`, and `data/phase_manifest.json`.
  - Translation workers (**Gemini 4 Hydrogen**) write per-batch JSONL checkpoints under `translations/`.
  - Isolated phase verification (**Gemini 4 Neon**) + `scripts/qa_check.py` verify completeness, glossary adherence, length ratios, and academic accuracy before every commit & push.
  - `scripts/build_master_docx.py` compiles the single master `.docx` incrementally (`output/sample_preview.docx` → `output/Master_v1.docx` → `output/Master_v2.docx` → `output/Master_Final.docx`).

## Phases
- **Phase 0**: Workspace setup, extraction, locked glossary, build/QA tooling, 10-unit `sample_preview.docx`
- **Phase 1**: Part 3 — Core Comparative Law Theory (Topics 1–7, 56,342 words, 1 table)
- **Phase 2**: Part 5 — Learning Outcomes Matrix & Q&A `1A1–3C7` (40,689 words, 3 tables) → `Master_v1.docx`
- **Phases 3–7**: Part 4 — 53 Analytical Comparative Law Essays (168,928 words, 5 sub-phases) → `Master_v2.docx`
- **Phase 8**: Parts 1–2 — Sample Introductions & Conclusions (50,671 words) → `Master_Final.docx` + final isolated Neon review

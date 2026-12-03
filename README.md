# Management Cockpit Training Deck — metric definitions & read-only AI queries

20-slide management training deck (16:9, ~60-minute session) for a fictional
business membership-space platform's "management cockpit" dashboard: four tabs
(经营看板 / 商机漏斗 / 风险 / 审批) plus an "Agent 质量月报" entry. Chinese-language
delivery. All sample data is fictional; no client name, real company, phone
number or local machine path appears in any deliverable.

## Deliverables

| File | What it is |
|---|---|
| `management_cockpit_training.pptx` | 20-slide source deck (16:9), verbatim speaker notes embedded on every slide |
| `management_cockpit_training.pdf` | Vector PDF exported from the deck (PowerPoint COM) |
| `lesson_plan.md` | Verbatim-level instructor plan: 7 chapters matching the order brief verbatim, objectives, question chains, per-page lecture script with question prompts / common-error responses / time allocation |
| `notes_per_page.json` | page_id (P01–P20) → full speaker note (talk track + prompts + error responses + time) |
| `wireframes/*.svg` | 5 wireframe source files (SVG): business dashboard with the employee-AI entry at bottom-right, funnel, risk (site vs group scope), approval, agent quality monthly report |
| `build_pptx.py`, `tools/` | Reproducible build + wireframe rendering + verification + QA + render scripts |
| `evidence/` | Real command outputs (verify 32/32 checks, QA gates, env) and rendered-page PNGs |

## Reproduce

```bash
python -m pip install python-pptx pillow   # python-pptx 1.0.2 verified
python tools/render_wireframes.py          # SVG wireframes -> build/render PNGs (Edge headless; run before build_pptx)
python build_pptx.py                       # rebuild pptx + notes from lesson_plan.md (reads build/render/*.png)
python tools/verify.py                     # 32 acceptance checks -> evidence/verify.txt
python -m pytest tests/ -q                 # 13 acceptance tests, real output: 13 passed
python tools/orphan_line_gate.py           # 0 hits (evidence/qa_orphan_line.txt)
python tools/geometry_gate.py management_cockpit_training.pptx      # PASS
python tools/ai_flavor_gate.py management_cockpit_training.pptx     # FAIL=0 WARN=0
# vector PDF (PowerPoint COM, Windows + pywin32):
python tools/export_pdf.py
# per-page PNG renders (PowerPoint COM):
python tools/render_pages.py
```

Wireframe SVGs render to PNG via Edge headless before being embedded; see
`build/render/` (PNGs, gitignored) and `wireframes/` (editable SVG sources).
Rendered slide previews used for visual QA are committed under `evidence/render/`.

## Content boundaries

- The seven core metrics, their numerator/denominator/period definitions, the
  renewal-rate formula (本期到期且已续约的会员企业数 ÷ 本期到期的会员企业数), the
  four AI-assistant boundaries (read-only, cannot trigger writes, answers carry
  metric definition + data time, AI never computes amounts, results must enter
  the review queue before external citation) and the four agent-quality-report
  metrics (采纳率、复核退回率、转人工率、差错数) follow the order brief verbatim.
- All numbers (108 家、76%、320 条线索 etc.) are fictional and tagged 虚构.
- Zero-denominator rule: rates with a zero denominator display 「—」, never 0%.
- Dashboard tab names, metric names and chapter titles use the order brief's
  exact wording; no synonyms.
- Exclusions per the bid: no video scripts, no question banks, no third-party
  model API/cloud integration, no real-account data work.

## Verification mapping (acceptance criteria → checks)

| AC | Check in `tools/verify.py` |
|---|---|
| 1. 18–22 pages, notes on every page | C1-pages 18-22 (slides=20); C1-notes embedded 20/20; four-element notes; order 1:1 |
| 2. 7 metrics with numerator/denominator/period | C2-metric verbatim ×7; C2-definition table 8 rows; C2-renewal-rate formula verbatim; zero-denominator rule |
| 3. read-only / cannot trigger writes / review before citation | C3 six boundary terms, verified on P15–P17 |
| 4. all example numbers marked fictional | C4-fictional tags (27 hits), cover declaration, 5 wireframes marked, no real phone/company names |

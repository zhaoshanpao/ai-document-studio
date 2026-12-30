# Word & PowerPoint Document Creator 2.5

Create editable, polished Word reports and PowerPoint presentations from a brief and source material. The AI agent handles reasoning, outlining and writing; local Python scripts handle formatting and structural checks.

## What is included
- Premium-style DOCX generator with editable cover, running header, page numbers, semantic headings, lists, quotations, code blocks and Markdown tables.
- PowerPoint generator with four structurally distinct themes: technology, business, academic and minimal.
- 17 slide layouts including comparison, process, timeline, matrix, diagram, chart, key takeaways, agenda, callout, recommendation and next steps.
- Six languages: English, Chinese, Spanish, French, German and Japanese.
- Offline validator for file integrity, content density, placeholders and slide bounds.

## Requirements
Python 3.9+, `python-docx`, `python-pptx`.

```bash
pip install python-docx python-pptx
python scripts/generate_docx.py brief.json --output report.docx
python scripts/generate_pptx.py slides.json --output presentation.pptx
python scripts/validate_outputs.py report.docx presentation.pptx
```

See `SKILL.md`, `references/content-playbook.md` and `references/quality-rubric.md` for the required content workflow and quality bar.

## Honest limitations
The scripts do not call an AI API, browse the web, fact-check claims, translate text or perform professional proofreading. The agent must ground content in supplied sources. The validator is structural and heuristic; visual rendering and inspection should be performed when available.


PowerPoint visual upgrade: editable vector background motifs vary by theme and slide; decks use native slide transitions plus sequential per-object content entrance effects. Set `transition` to `varied`, `fade`, `push`, `wipe`, `cover`, or `none`; set `object_animation` to `fade` (default), `wipe`, `zoom`, `fly`, or `none`. `animation_duration_ms` (150–1500) and `animation_interval_ms` (0–1000) tune the pacing. Background decoration stays static so the content motion remains clear.

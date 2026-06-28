# Word-to-PowerPoint Converter — Welspun Corp Pipe Division

Automates conversion of internal Word (.docx) reports into branded Welspun PowerPoint decks.
Extracts headings, paragraphs, bullet lists, and tables, then builds a formatted slide deck using the standard Welspun corporate colour scheme (Navy #003366, Gold #C9A84C).

---

## Quick Start

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Generate the mock Word report (for testing)

```bash
python generate_mock_report.py
# Output: mock_report.docx
```

### 3. Run the converter

```bash
python pipeline.py --input mock_report.docx --output output/
```

Output: `output/mock_report_welspun.pptx`

### 4. Use with a real Word document

```bash
python pipeline.py --input your_report.docx --output output/
```

---

## Full Pipeline Options

```
python pipeline.py --input <file.docx> [options]

Required:
  --input FILE          Path to input .docx file

Optional:
  --output DIR          Output directory (default: output/)
  --template FILE       Path to .pptx template (informational; branding is built-in)
  --openai              Force OpenAI GPT-4o summarization (requires OPENAI_API_KEY)
  --no-openai           Force heuristic summarization (no API key needed)
  --keep-intermediates  Keep extracted + summarized JSON in output/_intermediate/
  --quiet               Suppress progress output
```

---

## Configuring OpenAI

By default the converter uses a sentence-extraction heuristic (no API key required).
To enable GPT-4o for better bullet compression:

```bash
# Windows
set OPENAI_API_KEY=sk-your-key-here
python pipeline.py --input report.docx --output output/ --openai

# Or pass explicitly:
OPENAI_API_KEY=sk-... python pipeline.py --input report.docx --output output/
```

When `OPENAI_API_KEY` is set, the pipeline auto-detects it and uses OpenAI unless `--no-openai` is passed.

---

## Architecture

```
generate_mock_report.py   Generate a realistic test Word document
create_template.py        Create welspun_template.pptx (or copy from 003 if available)

extractor.py              Word .docx -> intermediate JSON
  - Parses H1/H2/H3 headings -> slide structure
  - Extracts paragraphs -> sentence bullets
  - Extracts tables -> structured data
  - Chunks content: max 5 bullets / ~100 words per slide

summarizer.py             Intermediate JSON -> refined JSON
  - With OPENAI_API_KEY: GPT-4o compresses to 3-5 crisp bullets per slide
  - Without: Heuristic sentence scorer (picks top sentences by position + metrics)

builder.py                Refined JSON -> .pptx
  - Renders slides from code (no template dependency)
  - Slide types: title, section, content, bullets, table, closing
  - Welspun branding: Navy header bands, gold accents, footer with page numbers

pipeline.py               CLI glue: extract -> summarize -> build
```

### Slide Type Mapping

| Word content | Slide type |
|---|---|
| Document Title | Title slide (slide 1) |
| Heading 1 | Section header slide |
| Heading 2 | Content slide (bullets) |
| Heading 3 | Bold bullet under current slide |
| Normal paragraphs | Sentence-level bullets (chunked at 5/slide) |
| Bullet/numbered lists | Bullet points |
| Tables | Dedicated table slide |
| End of document | Closing "Thank You" slide |

---

## Swapping In Real Documents and Templates

### Real Word documents
Drop any `.docx` file into the working directory and run:
```bash
python pipeline.py --input YourRealReport.docx --output output/
```

For best results, use standard Word heading styles (Heading 1, Heading 2, Heading 3) to structure the document. The converter falls back gracefully if styles are inconsistent.

### Real Welspun PPT template
The builder renders branding from code (no external template required). If you want to update the colour scheme or typography, edit the constants at the top of `builder.py`:

```python
NAVY = RGBColor(0x00, 0x33, 0x66)
GOLD = RGBColor(0xC9, 0xA8, 0x4C)
```

---

## File Structure

```
004-word-to-ppt-converter/
├── generate_mock_report.py    Generate test .docx
├── create_template.py         Create welspun_template.pptx
├── extractor.py               Word -> JSON parser
├── summarizer.py              JSON -> compressed JSON (heuristic or OpenAI)
├── builder.py                 JSON -> .pptx renderer
├── pipeline.py                CLI entry point
├── requirements.txt           Python dependencies
├── mock_report.docx           Generated test document
├── welspun_template.pptx      Reference template (copied from 003 or generated)
├── output/
│   └── mock_report_welspun.pptx  Output deck
├── README.md                  This file
└── STATUS.md                  Build status and go-live checklist
```

---

## Dependencies

| Package | Version | Purpose |
|---|---|---|
| python-docx | >=1.1.0 | Read .docx files |
| python-pptx | >=0.6.23 | Write .pptx files |
| openai | >=1.30.0 | Optional GPT-4o summarization |

---

## Known Limitations

- Word documents with complex nested styles (custom theme styles, non-standard heading names) may not parse correctly. Use standard Heading 1/2/3 styles.
- Images embedded in Word documents are not transferred to PowerPoint.
- Multi-column Word layouts are not supported.
- Very large tables (>10 columns) may overflow the slide width.

"""
extractor.py
Parses a Word (.docx) file into structured intermediate JSON ready for summarization.

Heading mapping:
  Heading 1  → new top-level section (becomes a section-header slide + content slides)
  Heading 2  → sub-section title (becomes its own content slide)
  Heading 3  → treated as a strong bullet point under the current slide

Chunking rules:
  - Max 5 bullets per content slide
  - Max ~100 words per text chunk per slide
  - Tables are extracted as structured data (rows × cols) and get their own slide

Output JSON structure:
  {
    "document_title": str,
    "slides": [
      {
        "slide_type": "title" | "section" | "content" | "table" | "closing",
        "title": str,
        "subtitle": str | null,        # used for section/title slides
        "bullets": [str, ...],         # used for content slides
        "table": {                      # used for table slides
          "headers": [str, ...],
          "rows": [[str, ...], ...]
        } | null,
        "notes": str                    # speaker notes / overflow text
      }
    ]
  }
"""

import json
import re
from docx import Document
from docx.oxml.ns import qn


MAX_BULLETS = 5
MAX_WORDS = 100


def _word_count(text):
    return len(text.split())


def _clean(text):
    return text.strip()


def _extract_table(table):
    """Convert a python-docx Table object to structured dict."""
    rows = []
    for row in table.rows:
        cells = [_clean(cell.text) for cell in row.cells]
        rows.append(cells)

    if not rows:
        return None

    # Attempt to detect header row: first row is headers
    headers = rows[0]
    data_rows = rows[1:]

    return {
        "headers": headers,
        "rows": data_rows,
        "num_cols": len(headers),
        "num_rows": len(data_rows),
    }


def _is_list_paragraph(para):
    """Check if paragraph is a bulleted or numbered list item."""
    style_name = para.style.name.lower() if para.style else ""
    return "list" in style_name or "bullet" in style_name


def _para_to_bullet(para):
    """Return paragraph text as a bullet string, normalising list markers."""
    text = _clean(para.text)
    if text.startswith("•") or text.startswith("-") or text.startswith("*"):
        return text.lstrip("•-* ").strip()
    return text


def _flush_slide(current_slide, slides):
    """Add current_slide to slides list if it has any content."""
    if current_slide and (current_slide.get("bullets") or current_slide.get("table")
                          or current_slide.get("slide_type") in ("section", "title")):
        slides.append(current_slide)


def _new_content_slide(title):
    return {
        "slide_type": "content",
        "title": title,
        "subtitle": None,
        "bullets": [],
        "table": None,
        "notes": "",
    }


def _new_section_slide(title):
    return {
        "slide_type": "section",
        "title": title,
        "subtitle": None,
        "bullets": [],
        "table": None,
        "notes": "",
    }


def _split_paragraph_into_bullets(text):
    """
    Split a prose paragraph into sentence-level pseudo-bullets for structured slides.
    Splits on '. ' but keeps sentences intact.
    """
    # Split on sentence boundaries
    sentences = re.split(r'(?<=[.!?])\s+', text.strip())
    return [s.strip() for s in sentences if s.strip()]


def extract(docx_path):
    doc = Document(docx_path)

    document_title = ""
    slides = []

    # Current working slide
    current_slide = None
    # Current H1 section title (for context)
    current_h1 = ""
    # Current H2 subsection title
    current_h2 = ""

    # We iterate through paragraphs and inline tables together
    # python-docx: doc.element.body children are either paragraphs or tables
    body = doc.element.body

    # Track whether we just processed the document Title paragraph
    # so the next normal para is treated as a subtitle (not a content slide)
    _just_saw_title = False

    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag

        if tag == 'tbl':
            # --- TABLE -------------------------------------------------------
            # Find the matching Table object
            for tbl in doc.tables:
                if tbl._tbl is child:
                    tbl_data = _extract_table(tbl)
                    if tbl_data:
                        # Flush current slide first
                        _flush_slide(current_slide, slides)
                        current_slide = None

                        # Build table slide title from nearest heading context
                        tbl_title = current_h2 if current_h2 else current_h1
                        if not tbl_title:
                            tbl_title = "Data Table"
                        slides.append({
                            "slide_type": "table",
                            "title": tbl_title,
                            "subtitle": None,
                            "bullets": [],
                            "table": tbl_data,
                            "notes": "",
                        })
                    break

        elif tag == 'p':
            # Find the matching Paragraph object
            for para in doc.paragraphs:
                if para._p is child:
                    text = _clean(para.text)
                    if not text:
                        break

                    style = para.style.name if para.style else ""

                    # ── Title / Heading 0 ────────────────────────────────────
                    if style in ("Title",):
                        document_title = text
                        slides.append({
                            "slide_type": "title",
                            "title": text,
                            "subtitle": None,
                            "bullets": [],
                            "table": None,
                            "notes": "",
                        })
                        _just_saw_title = True
                        break

                    # ── Subtitle paragraph immediately after document Title ────
                    # Attach it as subtitle of the title slide, not a new slide
                    if _just_saw_title and style in ("Normal", "Subtitle", ""):
                        _just_saw_title = False
                        if slides and slides[-1]["slide_type"] == "title":
                            slides[-1]["subtitle"] = text
                        break

                    _just_saw_title = False

                    # ── Heading 1 ────────────────────────────────────────────
                    if style == "Heading 1":
                        _flush_slide(current_slide, slides)
                        current_h1 = text
                        current_h2 = ""
                        current_slide = _new_section_slide(text)
                        break

                    # ── Heading 2 ────────────────────────────────────────────
                    if style == "Heading 2":
                        _flush_slide(current_slide, slides)
                        current_h2 = text
                        current_slide = _new_content_slide(text)
                        break

                    # ── Heading 3 ────────────────────────────────────────────
                    if style == "Heading 3":
                        # H3 becomes a strong bullet under current slide
                        if current_slide is None:
                            current_slide = _new_content_slide(current_h2 or current_h1)

                        # If current slide is full, start new one
                        if len(current_slide["bullets"]) >= MAX_BULLETS:
                            _flush_slide(current_slide, slides)
                            current_slide = _new_content_slide(current_h2 or current_h1)

                        current_slide["bullets"].append(f"[{text}]")
                        break

                    # ── List paragraph (bullet / numbered) ───────────────────
                    if _is_list_paragraph(para):
                        bullet_text = _para_to_bullet(para)
                        if not bullet_text:
                            break

                        if current_slide is None:
                            current_slide = _new_content_slide(current_h2 or current_h1)

                        if current_slide["slide_type"] == "section":
                            # Section slides get a subtitle from first bullet, rest becomes notes
                            if not current_slide["subtitle"]:
                                current_slide["subtitle"] = bullet_text
                            else:
                                current_slide["notes"] += bullet_text + " "
                        else:
                            if len(current_slide["bullets"]) >= MAX_BULLETS:
                                _flush_slide(current_slide, slides)
                                current_slide = _new_content_slide(current_h2 or current_h1 + " (cont.)")

                            current_slide["bullets"].append(bullet_text)
                        break

                    # ── Normal paragraph ────────────────────────────────────
                    # Normal style = body text. Split into sentence-bullets.
                    if current_slide is None:
                        current_slide = _new_content_slide(current_h2 or current_h1)

                    if current_slide["slide_type"] == "section":
                        # First paragraph under H1 becomes section subtitle
                        if not current_slide["subtitle"]:
                            # Truncate to ~120 chars for subtitle
                            subtitle_text = text[:120] + ("..." if len(text) > 120 else "")
                            current_slide["subtitle"] = subtitle_text
                        else:
                            current_slide["notes"] += text + " "
                        break

                    # For content slides: accumulate bullets from sentences
                    sentences = _split_paragraph_into_bullets(text)
                    for sentence in sentences:
                        if not sentence:
                            continue
                        if len(current_slide["bullets"]) >= MAX_BULLETS:
                            _flush_slide(current_slide, slides)
                            title_cont = (current_h2 or current_h1) + " (cont.)"
                            current_slide = _new_content_slide(title_cont)

                        # Only add if not too long (keep bullets crisp)
                        if _word_count(sentence) <= 40:
                            current_slide["bullets"].append(sentence)
                        else:
                            # Long sentence: add to notes instead
                            current_slide["notes"] += sentence + " "

                    break  # matched this child para

    # Flush final slide
    _flush_slide(current_slide, slides)

    # Add closing slide
    slides.append({
        "slide_type": "closing",
        "title": "Thank You",
        "subtitle": "Welspun Corp Ltd  |  Pipe Division  |  Operations Excellence",
        "bullets": [],
        "table": None,
        "notes": "",
    })

    result = {
        "document_title": document_title or "Welspun Report",
        "slides": slides,
    }
    return result


def extract_to_file(docx_path, json_path="extracted.json"):
    data = extract(docx_path)
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    print(f"Extracted {len(data['slides'])} slides -> {json_path}")
    return data


if __name__ == "__main__":
    import sys
    path = sys.argv[1] if len(sys.argv) > 1 else "mock_report.docx"
    extract_to_file(path, "extracted.json")

"""
summarizer.py
Refines extracted slide JSON:
  - With OPENAI_API_KEY: uses GPT-4o to compress bullets and notes into 3–5 concise points
  - Without OPENAI_API_KEY: heuristic fallback — sentence extraction + trimming

Input:  extracted JSON (from extractor.py)
Output: refined JSON with concise bullets ready for builder.py
"""

import os
import json
import re


# ── Heuristic helpers ────────────────────────────────────────────────────────

def _trim_sentence(sentence, max_words=18):
    """Trim a sentence to max_words, appending ellipsis if truncated."""
    words = sentence.split()
    if len(words) <= max_words:
        return sentence
    return " ".join(words[:max_words]) + "..."


def _extract_key_sentences(text, max_bullets=4):
    """
    Heuristic: split text into sentences, score by position and keyword density,
    return top max_bullets as concise bullets.
    """
    if not text or not text.strip():
        return []

    # Split on sentence boundaries
    raw_sentences = re.split(r'(?<=[.!?])\s+', text.strip())
    sentences = [s.strip() for s in raw_sentences if len(s.strip()) > 15]

    if not sentences:
        return []

    # Score: prefer first sentence + sentences with numbers/metrics
    def score(idx, sent):
        s = 0
        if idx == 0:
            s += 3  # lead sentence is usually summary
        # Bonus for numeric content (metrics, percentages, dates)
        if re.search(r'\d+', sent):
            s += 2
        # Bonus for key operational words
        keywords = ["target", "achiev", "complet", "increas", "decreas", "improv",
                    "reduc", "zero", "record", "launch", "commission", "approv"]
        for kw in keywords:
            if kw.lower() in sent.lower():
                s += 1
        return s

    scored = sorted(enumerate(sentences), key=lambda x: score(x[0], x[1]), reverse=True)
    top = sorted(scored[:max_bullets], key=lambda x: x[0])  # restore order
    return [_trim_sentence(s) for _, s in top]


def _heuristic_refine_slide(slide):
    """Apply heuristic compression to a single slide."""
    refined = dict(slide)

    if slide["slide_type"] in ("title", "section", "closing"):
        # These don't need bullet compression
        return refined

    existing_bullets = slide.get("bullets", [])
    notes_text = slide.get("notes", "")

    # Trim existing bullets to max 18 words each
    trimmed_bullets = [_trim_sentence(b, max_words=18) for b in existing_bullets]

    # If we have fewer than 3 bullets and there are notes, extract more from notes
    if len(trimmed_bullets) < 3 and notes_text.strip():
        extra = _extract_key_sentences(notes_text, max_bullets=5 - len(trimmed_bullets))
        trimmed_bullets.extend(extra)

    # Cap at 5
    refined["bullets"] = trimmed_bullets[:5]

    # Move overflow back to notes
    if len(slide.get("bullets", [])) > 5:
        overflow = slide["bullets"][5:]
        refined["notes"] = notes_text + " | overflow: " + " | ".join(overflow)

    return refined


def heuristic_summarize(data):
    """
    Fallback summarizer — no OpenAI required.
    Compresses bullets and notes using sentence scoring heuristics.
    """
    refined_slides = []
    for slide in data["slides"]:
        refined_slides.append(_heuristic_refine_slide(slide))

    return {
        "document_title": data["document_title"],
        "slides": refined_slides,
        "summarizer": "heuristic",
    }


# ── OpenAI summarizer ────────────────────────────────────────────────────────

def _openai_refine_slide(client, slide):
    """Use GPT-4o to compress slide content into 3–5 concise bullets."""
    if slide["slide_type"] in ("title", "section", "closing"):
        return dict(slide)

    raw_content = "\n".join(slide.get("bullets", []))
    if slide.get("notes"):
        raw_content += "\n\nAdditional context:\n" + slide["notes"]

    if not raw_content.strip():
        return dict(slide)

    prompt = f"""You are preparing a PowerPoint slide for a Welspun Corp internal operations review.
Slide title: "{slide['title']}"

Raw content extracted from the Word document:
{raw_content}

Your task: Compress this into exactly 3–5 concise, professional bullet points.
Rules:
- Each bullet: max 15 words
- Use active voice, present or past tense
- Retain all key numbers, percentages, and metrics
- No filler words ("It is noted that...", "It should be mentioned...")
- Return ONLY the bullets, one per line, no numbering or dashes

Bullets:"""

    try:
        response = client.chat.completions.create(
            model="gpt-4o",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.3,
            max_tokens=300,
        )
        raw_output = response.choices[0].message.content.strip()
        # Parse lines into bullets
        bullets = [line.strip().lstrip("•-* ").strip()
                   for line in raw_output.split("\n")
                   if line.strip()]
        bullets = [b for b in bullets if b][:5]

        refined = dict(slide)
        refined["bullets"] = bullets
        refined["notes"] = slide.get("notes", "")
        return refined

    except Exception as e:
        print(f"  [OpenAI error on slide '{slide['title']}': {e}] — using heuristic fallback")
        return _heuristic_refine_slide(slide)


def openai_summarize(data):
    """
    OpenAI-powered summarizer using GPT-4o.
    Requires OPENAI_API_KEY environment variable.
    """
    try:
        from openai import OpenAI
        client = OpenAI(api_key=os.environ["OPENAI_API_KEY"])
    except Exception as e:
        print(f"[summarizer] OpenAI init failed ({e}). Falling back to heuristic.")
        return heuristic_summarize(data)

    refined_slides = []
    total = len(data["slides"])
    for i, slide in enumerate(data["slides"]):
        print(f"  Summarizing slide {i+1}/{total}: {slide['title'][:50]}")
        refined_slides.append(_openai_refine_slide(client, slide))

    return {
        "document_title": data["document_title"],
        "slides": refined_slides,
        "summarizer": "openai-gpt-4o",
    }


# ── Public entry point ───────────────────────────────────────────────────────

def summarize(data, use_openai=None):
    """
    Summarize extracted slide data.
    use_openai=True  → force OpenAI
    use_openai=False → force heuristic
    use_openai=None  → auto-detect from OPENAI_API_KEY env var
    """
    if use_openai is None:
        use_openai = bool(os.environ.get("OPENAI_API_KEY", "").strip())

    if use_openai:
        print("[summarizer] Using OpenAI GPT-4o")
        return openai_summarize(data)
    else:
        print("[summarizer] Using heuristic fallback (no OPENAI_API_KEY)")
        return heuristic_summarize(data)


def summarize_file(input_json="extracted.json", output_json="summarized.json"):
    with open(input_json, "r", encoding="utf-8") as f:
        data = json.load(f)

    refined = summarize(data)

    with open(output_json, "w", encoding="utf-8") as f:
        json.dump(refined, f, indent=2, ensure_ascii=False)

    print(f"Summarized {len(refined['slides'])} slides -> {output_json}")
    print(f"Method used: {refined.get('summarizer', 'unknown')}")
    return refined


if __name__ == "__main__":
    import sys
    inp = sys.argv[1] if len(sys.argv) > 1 else "extracted.json"
    out = sys.argv[2] if len(sys.argv) > 2 else "summarized.json"
    summarize_file(inp, out)

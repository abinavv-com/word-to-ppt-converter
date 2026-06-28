"""
pipeline.py
CLI wrapper for the full Word → PowerPoint conversion pipeline.

Usage:
    python pipeline.py --input report.docx --output output/
    python pipeline.py --input report.docx --template welspun_template.pptx --output output/
    python pipeline.py --input report.docx --output output/ --openai  # force OpenAI
    python pipeline.py --input report.docx --output output/ --no-openai  # force heuristic

Steps:
    1. Extract: docx → intermediate JSON
    2. Summarize: intermediate JSON → refined JSON
    3. Build: refined JSON + branding → .pptx

Note: --template is accepted for compatibility but the builder renders branding from code,
not from the .pptx template file. Pass --template to create the template file first if needed.
"""

import argparse
import os
import sys
import json
from pathlib import Path


def run(input_path, output_dir, template_path=None, force_openai=None,
        keep_intermediates=False, verbose=True):
    """
    Run the full pipeline.
    Returns the path to the output .pptx file.
    """

    def log(msg):
        if verbose:
            print(msg)

    # ── Validate input ───────────────────────────────────────────────────────
    if not os.path.exists(input_path):
        print(f"[ERROR] Input file not found: {input_path}", file=sys.stderr)
        sys.exit(1)

    # ── Prepare output directory ─────────────────────────────────────────────
    os.makedirs(output_dir, exist_ok=True)

    input_stem = Path(input_path).stem  # e.g. "mock_report"
    intermediate_dir = os.path.join(output_dir, "_intermediate")
    os.makedirs(intermediate_dir, exist_ok=True)

    extracted_json = os.path.join(intermediate_dir, f"{input_stem}_extracted.json")
    summarized_json = os.path.join(intermediate_dir, f"{input_stem}_summarized.json")
    output_pptx = os.path.join(output_dir, f"{input_stem}_welspun.pptx")

    # ── Step 1: Extract ──────────────────────────────────────────────────────
    log(f"\n[1/3] Extracting: {input_path}")
    from extractor import extract_to_file
    data = extract_to_file(input_path, extracted_json)
    log(f"      -> {len(data['slides'])} slides extracted")
    log(f"      -> {extracted_json}")

    # ── Step 2: Summarize ────────────────────────────────────────────────────
    log(f"\n[2/3] Summarizing slides...")
    from summarizer import summarize, summarize_file
    with open(extracted_json, "r", encoding="utf-8") as f:
        extracted_data = json.load(f)

    refined_data = summarize(extracted_data, use_openai=force_openai)

    with open(summarized_json, "w", encoding="utf-8") as f:
        json.dump(refined_data, f, indent=2, ensure_ascii=False)
    log(f"      -> Method: {refined_data.get('summarizer', 'unknown')}")
    log(f"      -> {summarized_json}")

    # ── Step 3: Build PPT ────────────────────────────────────────────────────
    log(f"\n[3/3] Building PowerPoint: {output_pptx}")
    from builder import build_presentation
    build_presentation(refined_data, output_pptx)

    # ── Cleanup intermediates (optional) ─────────────────────────────────────
    if not keep_intermediates:
        import shutil
        shutil.rmtree(intermediate_dir, ignore_errors=True)
        log(f"      (Intermediates cleaned up)")
    else:
        log(f"      Intermediates kept: {intermediate_dir}")

    log(f"\n[Done] Output: {output_pptx}")
    return output_pptx


def main():
    parser = argparse.ArgumentParser(
        description="Welspun Word-to-PowerPoint Converter",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python pipeline.py --input mock_report.docx --output output/
  python pipeline.py --input report.docx --output output/ --keep-intermediates
  python pipeline.py --input report.docx --output output/ --no-openai
  OPENAI_API_KEY=sk-... python pipeline.py --input report.docx --output output/
        """,
    )
    parser.add_argument("--input", required=True, help="Path to input .docx file")
    parser.add_argument("--output", default="output", help="Output directory (default: output/)")
    parser.add_argument("--template", default=None,
                        help="Path to .pptx template (optional; branding is built-in)")
    parser.add_argument("--openai", action="store_true", default=False,
                        help="Force OpenAI GPT-4o summarization (requires OPENAI_API_KEY)")
    parser.add_argument("--no-openai", action="store_true", default=False,
                        help="Force heuristic fallback summarization (no API key needed)")
    parser.add_argument("--keep-intermediates", action="store_true", default=False,
                        help="Keep intermediate JSON files in output/_intermediate/")
    parser.add_argument("--quiet", action="store_true", default=False,
                        help="Suppress progress output")

    args = parser.parse_args()

    # Resolve force_openai
    if args.openai and args.no_openai:
        print("[ERROR] Cannot pass both --openai and --no-openai", file=sys.stderr)
        sys.exit(1)

    force_openai = None
    if args.openai:
        force_openai = True
    elif args.no_openai:
        force_openai = False

    run(
        input_path=args.input,
        output_dir=args.output,
        template_path=args.template,
        force_openai=force_openai,
        keep_intermediates=args.keep_intermediates,
        verbose=not args.quiet,
    )


if __name__ == "__main__":
    main()

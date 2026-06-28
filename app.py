import streamlit as st
import subprocess
import sys
import os
import tempfile
from pathlib import Path

st.set_page_config(page_title="Word → PPT Converter", layout="wide", page_icon="📝")

st.markdown("""
<style>
    [data-testid="stAppViewContainer"] { background: #0F172A; color: #F1F5F9; }
    [data-testid="stSidebar"] { background: #1E293B; }
    h1, h2, h3 { color: #F59E0B; }
    .stButton > button { background: #F59E0B; color: #0F172A; font-weight: bold; }
</style>
""", unsafe_allow_html=True)

st.title("📝 Word Report → Welspun PPT")
st.caption("Welspun Pipe Division | Initiative 4")

BASE = Path(__file__).parent

with st.sidebar:
    st.header("Input")
    mode = st.radio("Source", ["Use mock report", "Upload .docx"])
    if mode == "Upload .docx":
        uploaded = st.file_uploader("Upload Word Report", type=["docx"])
    use_openai = st.checkbox("Use OpenAI for bullet compression", value=False)
    st.caption("Requires OPENAI_API_KEY env var")
    convert_btn = st.button("Convert to PPT", type="primary", use_container_width=True)

col1, col2, col3 = st.columns(3)
col1.metric("H1 Headings", "→ Section slides")
col2.metric("H2 Headings", "→ Content slides")
col3.metric("Word Tables", "→ PPT tables")

st.divider()

if convert_btn:
    with st.spinner("Converting Word report to PowerPoint..."):
        out_dir = BASE / "output"
        out_dir.mkdir(exist_ok=True)

        if mode == "Use mock report":
            docx_path = str(BASE / "mock_report.docx")
            out_name = "mock_report_welspun.pptx"
        else:
            if not uploaded:
                st.error("Please upload a .docx file.")
                st.stop()
            tmp = tempfile.NamedTemporaryFile(suffix=".docx", delete=False)
            tmp.write(uploaded.read())
            tmp.close()
            docx_path = tmp.name
            out_name = Path(uploaded.name).stem + "_welspun.pptx"

        cmd = [sys.executable, str(BASE / "pipeline.py"),
               "--input", docx_path,
               "--template", str(BASE / "welspun_template.pptx"),
               "--output", str(out_dir)]
        if not use_openai:
            cmd.append("--no-openai")

        result = subprocess.run(cmd, capture_output=True, text=True, cwd=str(BASE))

        if result.returncode != 0:
            st.error("Conversion failed.")
            st.code(result.stderr)
        else:
            st.success("Conversion complete!")
            out_file = out_dir / out_name

            if not out_file.exists():
                candidates = list(out_dir.glob("*.pptx"))
                if candidates:
                    out_file = candidates[-1]

            if out_file.exists():
                size_kb = out_file.stat().st_size // 1024

                json_files = list((out_dir / "_intermediate").glob("*extracted.json")) if (out_dir / "_intermediate").exists() else []

                c1, c2 = st.columns(2)
                c1.metric("Output file", out_file.name)
                c2.metric("File size", f"{size_kb} KB")

                if json_files:
                    import json
                    with open(json_files[-1]) as f:
                        extracted = json.load(f)
                    slides = extracted.get("slides", [])
                    st.metric("Slides generated", len(slides))

                    st.subheader("Slide Outline")
                    for i, slide in enumerate(slides, 1):
                        with st.expander(f"Slide {i}: {slide.get('title', '—')}"):
                            content_type = slide.get("content_type", "")
                            st.caption(f"Type: {content_type}")
                            if slide.get("bullets"):
                                for b in slide["bullets"]:
                                    st.markdown(f"- {b}")
                            if slide.get("table"):
                                import pandas as pd
                                tbl = slide["table"]
                                if tbl.get("rows"):
                                    df = pd.DataFrame(tbl["rows"], columns=tbl.get("headers", []))
                                    st.dataframe(df, use_container_width=True)

                with open(out_file, "rb") as f:
                    st.download_button(
                        label=f"Download {out_file.name}",
                        data=f.read(),
                        file_name=out_file.name,
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        use_container_width=True
                    )

            with st.expander("Pipeline log"):
                st.code(result.stdout, language="text")
else:
    st.markdown("#### How it works")
    steps = [
        ("1. Extract", "Reads Word doc, maps H1/H2/H3 to slide hierarchy, extracts tables"),
        ("2. Summarize", "Compresses paragraphs to 3–5 bullets (heuristic or GPT-4o)"),
        ("3. Build", "Injects into Welspun template with navy/gold branding, page numbers"),
    ]
    for step, desc in steps:
        col1, col2 = st.columns([1, 4])
        col1.markdown(f"**{step}**")
        col2.markdown(desc)

    st.divider()
    st.markdown("#### Go Live Checklist")
    st.markdown("""
- [ ] Upload real Word report (must use Heading 1/2/3 styles)
- [ ] Replace `welspun_template.pptx` with official branded template
- [ ] Set `OPENAI_API_KEY` and enable OpenAI for crisper bullets
    """)

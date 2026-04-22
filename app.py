"""
Streamlit UI for PPT Agents — generate presentations in two steps:
1. Draft markdown from a topic via LLM
2. Generate PPTX from that markdown
"""

import os
import glob
import tempfile
import streamlit as st
from datetime import datetime
from dotenv import load_dotenv

load_dotenv()

st.set_page_config(page_title="PPT Generator", page_icon="📊", layout="centered")
st.title("📊 PPT Generator")

# ── Discover available templates ──────────────────────────────────────────────
TEMPLATE_DIR = "templates"
_templates = sorted(glob.glob(os.path.join(TEMPLATE_DIR, "*.pptx")))
template_names = {os.path.splitext(os.path.basename(t))[0]: t for t in _templates}

# ── Sidebar: settings ────────────────────────────────────────────────────────
with st.sidebar:
    st.header("Settings")
    template_choice = st.selectbox(
        "Template",
        options=list(template_names.keys()),
        index=list(template_names.keys()).index("hpe_template_2026")
        if "hpe_template_2026" in template_names
        else 0,
        key="sidebar_template",
    )
    template_path = template_names[template_choice]

    st.divider()
    st.subheader("LLM")
    llm_base_url = st.text_input(
        "Base URL",
        value=os.getenv("LLM_BASE_URL", "http://10.10.78.12:8080/v1"),
        key="sidebar_llm_url",
    )
    llm_model = st.text_input(
        "Model",
        value=os.getenv("LLM_MODEL", "Qwen/Qwen3-VL-30B-A3B-Instruct-FP8"),
        key="sidebar_llm_model",
    )
    llm_api_key = st.text_input(
        "API Key",
        value=os.getenv("LLM_API_KEY", "none"),
        type="password",
        key="sidebar_llm_key",
    )

# ── Step 1: Generate Markdown ────────────────────────────────────────────────
st.header("Step 1 — Draft Markdown with AI")

topic = st.text_area("Topic / prompt", placeholder="e.g. AI in Healthcare", key="topic_input")

col1, col2, col3 = st.columns(3)
with col1:
    num_slides = st.number_input("Slides", min_value=3, max_value=30, value=7, key="num_slides")
with col2:
    language = st.text_input("Language (optional)", placeholder="English", key="language_input")
with col3:
    speaker = st.text_input("Speaker (optional)", placeholder="Your Name", key="speaker_input")

if st.button("Generate Markdown", type="primary", disabled=not topic, key="btn_gen_md"):
    with st.spinner("Calling LLM…"):
        try:
            from src.llm_md_generator import generate_md_from_llm

            md_path = os.path.join(
                tempfile.gettempdir(),
                f"draft_{datetime.now():%Y%m%d_%H%M%S}.md",
            )
            generate_md_from_llm(
                topic=topic,
                output_path=md_path,
                base_url=llm_base_url,
                api_key=llm_api_key,
                model=llm_model,
                num_slides=int(num_slides),
                language=language or None,
                speaker=speaker or None,
            )
            with open(md_path, "r", encoding="utf-8") as f:
                st.session_state["md_editor"] = f.read()
            st.success("Markdown generated!")
        except Exception as exc:
            st.error(f"LLM error: {exc}")

md_content = st.text_area(
    "Markdown (edit if needed)",
    height=350,
    key="md_editor",
)

# ── Step 2: Generate PPTX ───────────────────────────────────────────────────
st.header("Step 2 — Generate PPTX")

if st.button("Generate PPTX", type="primary", disabled=not md_content.strip(), key="btn_gen_pptx"):
    with st.spinner("Building presentation…"):
        try:
            from src.ppt_generator import PPTGenerator

            # Write markdown to a temp file
            md_tmp = os.path.join(tempfile.gettempdir(), "slides.md")
            with open(md_tmp, "w", encoding="utf-8") as f:
                f.write(md_content)

            pptx_tmp = os.path.join(
                tempfile.gettempdir(),
                f"presentation_{datetime.now():%Y%m%d_%H%M%S}.pptx",
            )
            generator = PPTGenerator(template_path)
            generator.process_markdown_file(md_tmp, pptx_tmp)

            with open(pptx_tmp, "rb") as f:
                st.session_state["pptx_bytes"] = f.read()
            st.session_state["pptx_name"] = os.path.basename(pptx_tmp)
            st.success("Presentation ready!")
        except Exception as exc:
            st.error(f"Generation error: {exc}")

if "pptx_bytes" in st.session_state:
    st.download_button(
        "⬇️  Download PPTX",
        data=st.session_state["pptx_bytes"],
        file_name=st.session_state.get("pptx_name", "presentation.pptx"),
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        key="btn_download",
    )

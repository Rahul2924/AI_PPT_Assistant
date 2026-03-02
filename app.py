# app.py

import streamlit as st
from dotenv import load_dotenv
import os
import json
import google.generativeai as genai
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
import io

# ────────────────────────────────────────────────
# Session state initialization
# ────────────────────────────────────────────────
if 'generated_data' not in st.session_state:
    st.session_state.generated_data = None

if 'edited_json_str' not in st.session_state:
    st.session_state.edited_json_str = ""

if 'num_slides' not in st.session_state:
    st.session_state.num_slides = 8

# ────────────────────────────────────────────────
# Load API key & Configure Gemini
# ────────────────────────────────────────────────
load_dotenv()

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")

if not GEMINI_API_KEY:
    GEMINI_API_KEY = st.sidebar.text_input("Gemini API Key", type="password",
                                           help="From https://aistudio.google.com/app/apikey")

if not GEMINI_API_KEY:
    st.error("Gemini API key required (in .env or sidebar)")
    st.stop()

try:
    genai.configure(api_key=GEMINI_API_KEY)
    model = genai.GenerativeModel('gemini-2.5-flash')  # or 'gemini-2.5-pro' if quota allows
except Exception as e:
    st.error(f"Gemini initialization failed: {str(e)}")
    st.stop()

# ────────────────────────────────────────────────
# UI Layout
# ────────────────────────────────────────────────
st.set_page_config(page_title="AI PPT from PDF (Editable)", layout="wide")

st.title("AI PowerPoint Generator from PDF – Editable Version")
st.markdown("Upload PDF → Generate → Edit JSON → Refine/Update → Download")

uploaded_file = st.file_uploader("Upload PDF (any type – scanned or digital)", type=["pdf"])

# Settings
col1, col2, col3 = st.columns([3, 2, 2])

with col1:
    refine_text = st.text_input(
        "Refinement / change instructions",
        placeholder="Examples: 'Make conclusion stronger', 'Change pie to bar in slide 3', 'Focus only on results section', 'Fix numbers in budget chart'"
    )

with col2:
    st.session_state.num_slides = st.slider(
        "Target number of content slides",
        min_value=4,
        max_value=16,
        value=st.session_state.num_slides,
        step=1
    )

with col3:
    temperature = st.slider("Creativity level", 0.0, 0.7, 0.15, 0.05)

generate_button = st.button("Generate / Update Presentation", type="primary", disabled=not uploaded_file)

# ────────────────────────────────────────────────
# Main Logic
# ────────────────────────────────────────────────
if generate_button and uploaded_file:

    pdf_bytes = uploaded_file.read()

    with st.spinner("Processing PDF with Gemini Vision..."):

        # Decide prompt: first generation or update
        if st.session_state.generated_data is None or not st.session_state.edited_json_str.strip():
            # First generation
            prompt_parts = [
                {"mime_type": "application/pdf", "data": pdf_bytes},
                f"""Analyze the FULL attached PDF document carefully (text, tables, charts, layout).

Create a professional presentation structure.

Output ONLY valid JSON – no extra text:

{{
  "presentation_title": "string",
  "subtitle": "string or empty",
  "slides": [
    {{
      "title": "string",
      "type": "bullets" | "chart",
      "content": ["bullet 1", "bullet 2", ...],
      "chart_type": "pie" | "bar" | "column" | "line",           // only for chart
      "chart_categories": ["Cat1", "Cat2", ...],                // only for chart
      "chart_series": [ {{"name": "Series", "values": [num,...]}} ], // only for chart
      "chart_title": "string or empty"
    }}
  ]
}}

Rules:
- Aim for approximately {st.session_state.num_slides} content slides
- Stay faithful to the document content – do NOT invent or significantly alter facts/numbers
- Use charts when clear numerical data, percentages, comparisons or trends are present
- Output ONLY the JSON
"""
            ]
        else:
            # Update / refine mode
            prompt_parts = [
                {"mime_type": "application/pdf", "data": pdf_bytes},
                f"""Previous / current presentation structure (JSON):

{st.session_state.edited_json_str}

User wants these changes:
"{refine_text or 'No specific new instructions – improve clarity and fidelity if needed'}"

Target slide count: ~{st.session_state.num_slides} content slides

Modify the existing structure accordingly.
Keep as much original content as possible unless explicitly asked to change.
Fix any inaccuracies, improve chart data if requested, adjust titles/bullets for clarity.
Output ONLY the updated valid JSON in the same schema – no explanation.
"""
            ]

        try:
            response = model.generate_content(
                prompt_parts,
                generation_config=genai.types.GenerationConfig(
                    temperature=temperature,
                    response_mime_type="application/json"
                )
            )

            raw = response.text.strip()
            if raw.startswith("```json"):
                raw = raw.split("```json")[1].split("```")[0].strip()

            new_data = json.loads(raw)

            # Update session state
            st.session_state.generated_data = new_data
            st.session_state.edited_json_str = json.dumps(new_data, indent=2, ensure_ascii=False)

            st.success("Structure updated!")

        except Exception as e:
            st.error(f"Generation failed: {str(e)}")
            if 'response' in locals():
                st.code(response.text[:1000] + "...", language="json")
            st.stop()

# ────────────────────────────────────────────────
# Show editable JSON + Download
# ────────────────────────────────────────────────
if st.session_state.generated_data is not None:

    st.subheader("Edit Presentation JSON")
    st.caption("You can change titles, bullets, chart data, etc. Then click 'Generate / Update' to apply changes.")

    edited = st.text_area(
        "Full JSON (edit here)",
        value=st.session_state.edited_json_str,
        height=400,
        key="json_editor"
    )

    # Try to parse edited JSON for PPT building
    try:
        current_data = json.loads(edited)
        # If successful, update session state silently
        st.session_state.generated_data = current_data
        st.session_state.edited_json_str = json.dumps(current_data, indent=2)
    except json.JSONDecodeError:
        current_data = st.session_state.generated_data
        st.warning("Current JSON has syntax error – using last valid version to build PPT")

    # Build PPTX from current_data
    with st.spinner("Building PowerPoint..."):
        prs = Presentation()

        # Title slide
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        slide.shapes.title.text = current_data.get("presentation_title", "Generated Presentation")
        if subtitle := current_data.get("subtitle"):
            slide.placeholders[1].text = subtitle

        # Content slides
        for slide_data in current_data.get("slides", []):
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            slide.shapes.title.text = slide_data.get("title", "Slide")

            if slide_data.get("type") == "chart":
                chart_type_map = {
                    "pie": XL_CHART_TYPE.PIE,
                    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
                    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
                    "line": XL_CHART_TYPE.LINE
                }
                ctype = chart_type_map.get(slide_data.get("chart_type", "column"), XL_CHART_TYPE.COLUMN_CLUSTERED)

                chart_data = CategoryChartData()
                chart_data.categories = slide_data.get("chart_categories", [])

                for serie in slide_data.get("chart_series", []):
                    chart_data.add_series(serie.get("name", "Series"), tuple(serie.get("values", [])))

                chart = slide.shapes.add_chart(
                    ctype, Inches(1), Inches(2), Inches(8), Inches(5), chart_data
                ).chart

                chart.has_legend = True
                chart.legend.position = XL_LEGEND_POSITION.BOTTOM
                chart.has_title = True
                chart.chart_title.text_frame.text = slide_data.get("chart_title") or slide_data["title"]

            else:
                tf = slide.placeholders[1].text_frame
                tf.clear()
                for bullet in slide_data.get("content", []):
                    p = tf.add_paragraph()
                    p.text = bullet
                    p.font.size = Pt(18)

        buffer = io.BytesIO()
        prs.save(buffer)
        buffer.seek(0)

        st.download_button(
            label="⬇ Download PPTX",
            data=buffer,
            file_name="edited_presentation.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True
        )

    with st.expander("Current JSON Preview"):
        st.json(current_data)

st.info("""
Workflow:
1. Upload PDF → click Generate
2. Edit JSON directly in the text area (titles, bullets, chart values...)
3. Add refinement instructions if needed
4. Click Generate/Update again → changes are applied
""")

st.caption("Gemini Vision + Editable JSON + Session State • Chennai 2026")
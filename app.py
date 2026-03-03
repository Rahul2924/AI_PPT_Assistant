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
import time

# ─── Google Cloud Vision imports ────────────────────────────────────────
from google.cloud import vision_v1 as vision
from google.oauth2 import service_account

# ─── PyMuPDF for PDF page → image conversion (not used for images now) ──
import fitz  # pip install PyMuPDF

# ─── Session state initialization ───────────────────────────────────────
defaults = {
    'generated_data': None,
    'edited_json_str': "",
    'num_slides': 8,
    'extracted_text': "",
    'pdf_bytes': None,
    'last_refine_text': ""
}
for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value

# ─── Configuration ───────────────────────────────────────────────────────
load_dotenv()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")

if not GEMINI_API_KEY:
    GEMINI_API_KEY = st.sidebar.text_input("Gemini API Key", type="password",
                                           help="From https://aistudio.google.com/app/apikey")

if not GEMINI_API_KEY:
    st.error("Gemini API key required (in .env or sidebar)")
    st.stop()

# Vision service account key file
VISION_KEY_PATH = "vision-377709-7ecf57251a35 (1).json"  # ← update path if needed

try:
    credentials = service_account.Credentials.from_service_account_file(
        VISION_KEY_PATH,
        scopes=["https://www.googleapis.com/auth/cloud-platform"]
    )
    vision_client = vision.ImageAnnotatorClient(credentials=credentials)
except Exception as e:
    st.error(f"Failed to initialize Google Cloud Vision: {e}")
    st.stop()

# Gemini
genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel('gemini-2.5-flash')
# ─── OCR Function ────────────────────────────────────────────────────────
def ocr_pdf_no_bucket(pdf_bytes):
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    except Exception as e:
        raise Exception(f"Failed to open PDF: {str(e)}")

    full_text = ""
    for page_num in range(len(doc)):
        page = doc.load_page(page_num)
        zoom = 3
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        img_bytes = pix.tobytes("png")

        image = vision.Image(content=img_bytes)
        response = vision_client.document_text_detection(image=image)

        if response.full_text_annotation:
            full_text += f"\n--- Page {page_num + 1} ---\n"
            full_text += response.full_text_annotation.text + "\n\n"

        time.sleep(0.8)  # rate limit safety

    doc.close()
    return full_text.strip()

# ─── UI ───────────────────────────────────────────────────────────────────
st.set_page_config(page_title="AI PPT – OCR + Gemini", layout="wide")
st.title("AI PowerPoint Generator – Vision OCR + Gemini")
st.markdown("Extracts text from scanned PDFs and turns it into structured slides")

uploaded_file = st.file_uploader("Upload PDF", type=["pdf"])

col1, col2, col3 = st.columns([4, 2, 2])
with col1:
    refine_text = st.text_area(
        "Refinement instructions (for updating an existing presentation)",
        value=st.session_state.last_refine_text,
        placeholder="Examples:\n- Focus more on results\n- Make conclusion stronger\n- Reduce bullets per slide\n- Fix chart data\n- Shorten titles",
        height=110,
        key="refine_area"
    )
    st.session_state.last_refine_text = refine_text

with col2:
    st.session_state.num_slides = st.slider(
        "Target number of content slides", 4, 16, st.session_state.num_slides
    )

with col3:
    temperature = st.slider("Creativity (temperature)", 0.0, 0.7, 0.15, 0.05)

# ─── Action buttons ──────────────────────────────────────────────────────
col_gen, col_ref = st.columns([1, 1])

generate_triggered = col_gen.button("Generate New Presentation", type="primary", disabled=not uploaded_file)
refine_triggered = col_ref.button("Apply Refinement → Update", disabled=not st.session_state.generated_data)

if uploaded_file is not None:
    st.session_state.pdf_bytes = uploaded_file.read()

# ─── Processing logic ────────────────────────────────────────────────────
if generate_triggered and st.session_state.pdf_bytes:
    with st.spinner("Extracting text with Google Cloud Vision OCR..."):
        try:
            extracted = ocr_pdf_no_bucket(st.session_state.pdf_bytes)
            st.session_state.extracted_text = extracted
        except Exception as e:
            st.error(f"OCR failed: {str(e)}")
            st.stop()

    MAX_CHARS = 95000
    text_for_prompt = st.session_state.extracted_text[:MAX_CHARS]
    if len(st.session_state.extracted_text) > MAX_CHARS:
        st.warning(f"Extracted text is very long ({len(st.session_state.extracted_text):,} chars). "
                   f"Only first {MAX_CHARS:,} chars sent to Gemini. Consider splitting PDF.")

    with st.spinner("Generating fresh presentation structure with Gemini..."):
        prompt = f"""Use this accurate OCR-extracted text from the PDF:
{text_for_prompt}

Create a professional presentation structure. Output **ONLY** valid JSON – nothing else.

{{
  "presentation_title": "string",
  "subtitle": "string or empty",
  "slides": [
    {{
      "title": "string",
      "type": "bullets" | "chart",
      "content": ["bullet 1", "bullet 2", ...],
      "chart_type": "pie" | "bar" | "column" | "line",
      "chart_categories": ["Cat1", "Cat2", ...],
      "chart_series": [{{"name": "Series", "values": [num,...]}}],
      "chart_title": "string or empty"
    }}
  ]
}}

STRICT RULES – YOU MUST FOLLOW THESE:
- Aim for approximately {st.session_state.num_slides} content slides (excluding title slide)
- Be extremely faithful to the extracted text – NEVER invent facts, numbers, dates, names, or conclusions
- DO NOT create charts unless clear, explicit numerical data (tables, lists, percentages) exists in the text
- If data is missing or unclear → use bullets instead of charts
- Keep bullets short and concise (4–7 max per slide)
- Logical academic/report flow: Introduction → Objectives → Methodology → Results → Discussion → Conclusion
"""

        try:
            response = model.generate_content(
                prompt,
                generation_config=genai.types.GenerationConfig(
                    temperature=temperature,
                    response_mime_type="application/json"
                )
            )
            raw = response.text.strip()
            if raw.startswith("```"):
                parts = raw.split("```")
                if len(parts) >= 3:
                    raw = parts[1].strip()
                if raw.lower().startswith("json"):
                    raw = raw[4:].strip()

            new_data = json.loads(raw)
            st.session_state.generated_data = new_data
            st.session_state.edited_json_str = json.dumps(new_data, indent=2, ensure_ascii=False)
            st.success("Fresh presentation generated!")
        except Exception as e:
            st.error(f"Gemini generation failed: {str(e)}")
            if 'response' in locals():
                st.code(response.text[:2000], language="text")
            st.stop()

elif refine_triggered and st.session_state.generated_data:
    if not refine_text.strip():
        st.warning("Please enter some refinement instructions first.")
    else:
        with st.spinner("Refining presentation with Gemini..."):
            prompt_parts = [
                f"""Previous JSON structure (this is what you must start from and modify):
{st.session_state.edited_json_str}""",
                
                f"Refinement / change request:\n{refine_text}",
                
                f"Original extracted text – use ONLY as reference, do NOT copy large parts or invent facts:\n{st.session_state.extracted_text[:45000]}",
                
                """
You MUST output **ONLY** valid JSON matching the original schema – no explanations, no markdown, no ```json

Rules:
- Change ONLY what the refinement instructions explicitly ask for (titles, bullets, charts, structure, wording, removal, addition, etc.)
- Keep numbers, facts, data extremely faithful – correct OCR mistakes only if refinement clearly points them out
- If refinement asks to fix/add/remove chart → do it accurately
- Improve flow/readability when asked
- Output the FULL updated JSON object (not just diff)
- Schema must stay compatible (presentation_title, subtitle, slides array with title/type/content or chart fields)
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

                # ── More aggressive cleaning for 2025–2026 Gemini behavior ──
                if "```" in raw:
                    if "```json" in raw.lower():
                        raw = raw.split("```json", 1)[-1].split("```", 1)[0].strip()
                    elif "```" in raw:
                        raw = raw.split("```", 2)[1].strip() if len(raw.split("```")) >= 3 else raw

                # Remove any leading/trailing junk like "Here is the JSON:" or trailing commas/issues
                raw = raw.strip('` \n\r\t')
                if raw.startswith('{') and raw.endswith('}'):
                    pass  # good
                elif raw.startswith('['):
                    # rare – wrap in dummy object if array only
                    raw = '{"slides": ' + raw + '}'
                else:
                    raise ValueError("Response does not appear to be JSON")

                new_data = json.loads(raw)

                # Force update
                st.session_state.generated_data = new_data
                st.session_state.edited_json_str = json.dumps(new_data, indent=2, ensure_ascii=False)
                
                # Extra safety: force rerun so UI updates immediately
                st.rerun()

                st.success("Refinement applied! (changes should now appear in JSON and PPTX)")

            except json.JSONDecodeError as je:
                st.error(f"JSON parsing failed after refinement:\n{je}")
                st.code(raw[:3000] if 'raw' in locals() else "No raw response", language="json")
            except Exception as e:
                st.error(f"Refinement failed: {str(e)}")
                if 'response' in locals() and hasattr(response, 'text'):
                    st.code(response.text[:2000], language="text")

# ─── Show & Edit JSON + Build PPTX ───────────────────────────────────────
if st.session_state.generated_data is not None:
    st.subheader("Presentation Structure (JSON)")
    st.caption("You can edit JSON directly here — changes are immediately used for PPTX download")

    edited = st.text_area(
        "Full JSON – edit freely",
        value=st.session_state.edited_json_str,
        height=400,
        key="json_editor"
    )

    try:
        current_data = json.loads(edited)
        st.session_state.generated_data = current_data
        st.session_state.edited_json_str = json.dumps(current_data, indent=2, ensure_ascii=False)
    except json.JSONDecodeError:
        current_data = st.session_state.generated_data
        st.warning("JSON syntax invalid → using last valid version")

    st.info("""
    • Small tweaks? → Enter instructions above + click **Apply Refinement → Update**  
    • Want completely different structure? → Change settings + click **Generate New Presentation**  
    • Manual fixes? → Edit JSON directly below
    """)

    with st.spinner("Building PowerPoint file..."):
        prs = Presentation()

        # Title slide
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        slide.shapes.title.text = current_data.get("presentation_title", "Generated Presentation")
        if subtitle := current_data.get("subtitle", ""):
            slide.placeholders[1].text = subtitle

        # Content slides
        for slide_data in current_data.get("slides", []):
            if slide_data.get("type") == "chart":
                layout = prs.slide_layouts[5]  # blank / more space for chart
            else:
                layout = prs.slide_layouts[1]  # title + content

            slide = prs.slides.add_slide(layout)
            title_shape = slide.shapes.title
            title_shape.text = slide_data.get("title", "Slide")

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
                    chart_data.add_series(
                        serie.get("name", "Series"),
                        tuple(serie.get("values", []))
                    )

                chart = slide.shapes.add_chart(
                    ctype, Inches(1), Inches(1.8), Inches(8), Inches(5), chart_data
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
            file_name="ai_generated_presentation.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True
        )

    with st.expander("Raw extracted OCR text (for debugging)"):
        st.text_area("OCR Output", st.session_state.extracted_text, height=180)

st.info("Best for PDFs up to ~15 pages. Very long documents may be slow or truncated.")
st.caption("App built with Google Cloud Vision OCR + Gemini + python-pptx")
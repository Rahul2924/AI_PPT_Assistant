import streamlit as st
from dotenv import load_dotenv
import os
import json
import google.generativeai as genai
from pptx import Presentation
from pptx.util import Inches, Pt
import io


load_dotenv()

# Get API key from .env or ask user as fallback
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")

if not GEMINI_API_KEY:
    GEMINI_API_KEY = st.sidebar.text_input("Gemini API Key", type="password", 
                                           help="Get your key from https://aistudio.google.com/app/apikey")

if not GEMINI_API_KEY:
    st.error("""
    No Gemini API key found.
    
    Two ways to fix this:
    1. Create file `.env` in the same folder as this app.py
       and write:
       
       GEMINI_API_KEY=your-key-here
    
    2. Or paste your key in the sidebar input field above.
    """)
    st.stop()

# Configure Gemini
try:
    genai.configure(api_key=GEMINI_API_KEY)
    model = genai.GenerativeModel('gemini-2.5-flash')
except Exception as e:
    st.error(f"Error initializing Gemini:\n{str(e)}")
    st.stop()


st.set_page_config(page_title="AI PPT Generator", layout="wide")

st.title("AI PowerPoint Generator")
st.markdown("Describe your idea → get a structured PowerPoint presentation")

# ── Input Form ───────────────────────────────────────
with st.form("presentation_form"):
    col1, col2 = st.columns([3, 1])

    with col1:
        topic = st.text_area(
            "Project / Topic / Idea",
            height=160,
            placeholder="Examples:\n• Smart waste management system using IoT and ML for Chennai municipalities\n• Blockchain-based land registry for Tamil Nadu\n• AI-powered early flood prediction model"
        )

    with col2:
        num_slides = st.slider("Number of content slides", 5, 15, 8)
        model_choice = st.radio("Model", ["gemini-1.5-pro", "gemini-1.5-flash"], index=0)
        temperature = st.slider("Creativity (temperature)", 0.0, 1.0, 0.4, 0.1)

    submitted = st.form_submit_button("Generate Presentation", use_container_width=True, type="primary")

# ── Generation Logic ─────────────────────────────────
if submitted and topic.strip():
    with st.spinner("Generating presentation structure..."):
        prompt = f"""You are a professional presentation designer.

Topic / Abstract:
\"\"\"{topic}\"\"\"

Create a well-structured, professional PowerPoint presentation in **JSON format only**.
Do NOT write any explanation, markdown, or extra text outside the JSON.

Required exact JSON structure:

{{
  "presentation_title": "Clear main title of the presentation",
  "subtitle": "Optional short subtitle or tagline",
  "slides": [
    {{
      "title": "Slide title",
      "content": [
        "First bullet point or key sentence",
        "Second bullet point",
        "..."
      ]
    }}
  ]
}}

Rules:
- First slide will be auto-created as title slide → you do NOT need to include it
- Generate **exactly {num_slides}** content slides
- Use clear, concise, professional language
- Logical flow: Introduction → Problem → Objectives → Methodology → Results/Features → Conclusion → References (if applicable)
- Each slide should have 3–7 bullet points maximum
- Use powerful, action-oriented phrasing
"""

        try:
            response = model.generate_content(
                prompt,
                generation_config=genai.types.GenerationConfig(
                    temperature=temperature,
                    candidate_count=1
                )
            )

            text = response.text.strip()

            # Clean possible markdown code block
            if text.startswith("```json"):
                text = text.split("```json", 1)[1].split("```", 1)[0]
            elif text.startswith("```"):
                text = text.split("```", 2)[1]

            data = json.loads(text)

        except json.JSONDecodeError:
            st.error("Gemini response was not valid JSON. Please try again with a different description.")
            st.stop()
        except Exception as e:
            st.error(f"API error: {str(e)}")
            st.stop()

    st.success("Structure ready! Building PowerPoint file...")

    # ── Create PPTX ──────────────────────────────────────
    prs = Presentation()

    # Title slide
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    title.text = data.get("presentation_title", "AI Generated Presentation")

    subtitle_placeholder = slide.placeholders[1]
    subtitle_placeholder.text = data.get("subtitle", "Generated with Gemini & Streamlit")

    # Content slides
    content_layout = prs.slide_layouts[1]  # Title + Content

    for slide_data in data.get("slides", []):
        slide = prs.slides.add_slide(content_layout)
        title_shape = slide.shapes.title
        title_shape.text = slide_data.get("title", "Untitled Slide")

        tf = slide.placeholders[1].text_frame
        tf.clear()

        for point in slide_data.get("content", []):
            p = tf.add_paragraph()
            p.text = point.strip()
            p.level = 0
            p.font.size = Pt(18)

    # ── Download Button ──────────────────────────────────
    buffer = io.BytesIO()
    prs.save(buffer)
    buffer.seek(0)

    filename = "generated_presentation.pptx"

    st.download_button(
        label="⬇️ Download PowerPoint (.pptx)",
        data=buffer,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        use_container_width=True
    )

    # Optional preview
    with st.expander("See generated JSON structure"):
        st.json(data)

else:
    if submitted and not topic.strip():
        st.warning("Please enter a topic or project description.")

st.markdown("---")
st.caption("Made with Gemini 1.5 + python-pptx + Streamlit • API key stored in `.env`")
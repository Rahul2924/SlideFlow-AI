import streamlit as st
import fitz
import json
import io
import os
from dotenv import load_dotenv
import google.generativeai as genai
from pptx import Presentation
from pptx.util import Inches, Pt

# ---------------- CONFIG ----------------
load_dotenv()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
if not GEMINI_API_KEY:
    GEMINI_API_KEY = st.sidebar.text_input("Gemini API Key", type="password")
if not GEMINI_API_KEY:
    st.error("Gemini API key required")
    st.stop()

genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel("gemini-2.5-flash")

# ---------------- SESSION ----------------
if "pages_data" not in st.session_state:
    st.session_state.pages_data = None
if "chat_history" not in st.session_state:
    st.session_state.chat_history = []
if "filtered_pages" not in st.session_state:
    st.session_state.filtered_pages = None
if "instructions" not in st.session_state:
    st.session_state.instructions = {}

# ---------------- PDF EXTRACTION ----------------
def extract_pdf_structured(file_bytes):
    doc = fitz.open(stream=file_bytes, filetype="pdf")
    pages_data = []
    for i, page in enumerate(doc):
        text = page.get_text()
        images = []
        for img in page.get_images(full=True):
            xref = img[0]
            base_image = doc.extract_image(xref)
            image_bytes = base_image["image"]
            images.append({"bytes": image_bytes})
        pages_data.append(
            {
                "page": i + 1,
                "text": text,
                "images": images,
            }
        )
    doc.close()
    return pages_data

# ---------------- FILTER ----------------
def apply_instructions(pages_data, instructions):
    selected = []
    for p in pages_data:
        if instructions.get("include_pages"):
            if p["page"] not in instructions["include_pages"]:
                continue
        if instructions.get("exclude_pages"):
            if p["page"] in instructions["exclude_pages"]:
                continue
        selected.append(p)
    return selected

# ---------------- UI ----------------
st.title("AI PPT Generator with Chat Control")
uploaded_file = st.file_uploader("Upload PDF", type=["pdf"])

# ---------------- LOAD PDF ----------------
if uploaded_file and st.session_state.pages_data is None:
    with st.spinner("Extracting PDF..."):
        st.session_state.pages_data = extract_pdf_structured(uploaded_file.getvalue())
    st.success("PDF Loaded!")

# ---------------- CHAT ----------------
if st.session_state.pages_data:
    st.subheader("Chat with your document")
    user_input = st.chat_input("Example: Use pages 2-5 and include images from page 3")
    if user_input:
        st.session_state.chat_history.append({"role": "user", "content": user_input})
        prompt = f"""
User request:
{user_input}
Available pages:
{[p['page'] for p in st.session_state.pages_data]}
Convert into JSON:
{{
"include_pages": [],
"exclude_pages": [],
"extract_images_from_pages": []
}}
Rules:
- pages 2-5 → [2,3,4,5]
- "ignore page 1" → exclude_pages [1]
- "include images from page 3" → extract_images_from_pages [3]
- Output ONLY JSON
"""
        try:
            response = model.generate_content(
                prompt,
                generation_config={"response_mime_type": "application/json"},
            )
            instructions = json.loads(response.text)
            st.session_state.instructions = instructions
            st.session_state.filtered_pages = apply_instructions(
                st.session_state.pages_data, instructions
            )
            st.session_state.chat_history.append(
                {"role": "assistant", "content": f"Applied: {instructions}"}
            )
        except Exception:
            st.session_state.chat_history.append(
                {"role": "assistant", "content": "Couldn't understand request"}
            )

    for msg in st.session_state.chat_history:
        with st.chat_message(msg["role"]):
            st.write(msg["content"])

# ---------------- GENERATE PPT ----------------
if st.session_state.filtered_pages:
    if st.button("Generate PPT"):
        combined_text = "\n".join([p["text"] for p in st.session_state.filtered_pages])
        prompt = f"""
Create PPT structure.
Text:
{combined_text[:40000]}
Return JSON:
{{
"title": "",
"slides": [
{{
"title": "",
"bullets": []
}}
]
}}
"""
        try:
            response = model.generate_content(
                prompt,
                generation_config={"response_mime_type": "application/json"},
            )
            data = json.loads(response.text)
        except Exception as e:
            st.error(f"Failed to generate PPT structure: {e}")
            data = {"title": "Presentation", "slides": []}

        prs = Presentation()
        # -------- TITLE --------
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        slide.shapes.title.text = data.get("title", "Presentation")
        # -------- SLIDES --------
        for i, slide_data in enumerate(data.get("slides", [])):
            # Match page
            page = st.session_state.filtered_pages[
                min(i, len(st.session_state.filtered_pages) - 1)
            ]
            use_image = (
                "extract_images_from_pages" in st.session_state.instructions
                and page["page"] in st.session_state.instructions["extract_images_from_pages"]
                and len(page["images"]) > 0
            )

            # -------- IMAGE SLIDE --------
            if use_image:
                slide_obj = prs.slides.add_slide(prs.slide_layouts[5])  # Title only
                slide_obj.shapes.title.text = slide_data.get("title", "")
                image_stream = io.BytesIO(page["images"][0]["bytes"])
                # position and size
                img_width = Inches(5)
                img_height = Inches(3.5)
                slide_width = prs.slide_width
                slide_height = prs.slide_height
                # center the image
                left = int((slide_width - img_width) / 2)
                top = int((slide_height - img_height) / 2)
                slide_obj.shapes.add_picture(image_stream, left, top, width=img_width, height=img_height)
            # -------- TEXT SLIDE --------
            else:
                slide_obj = prs.slides.add_slide(prs.slide_layouts[1])
                slide_obj.shapes.title.text = slide_data.get("title", "")
                tf = slide_obj.placeholders[1].text_frame
                tf.clear()
                for bullet in slide_data.get("bullets", []):
                    p = tf.add_paragraph()
                    p.text = bullet
                    p.font.size = Pt(18)

        buffer = io.BytesIO()
        prs.save(buffer)
        buffer.seek(0)

        st.download_button(
            "⬇ Download PPT",
            data=buffer,
            file_name="AI_Presentation.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )
# main.py
import os
import io
import json
import uuid
import logging
from pathlib import Path
from datetime import datetime, timedelta
from jinja2 import TemplateNotFound
from werkzeug.routing import BuildError
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE

from flask import (
    Flask, render_template, request, redirect, url_for,
    session, send_file, flash, abort, jsonify, g
)
from dotenv import load_dotenv
import fitz  # pymupdf
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
import google.generativeai as genai

# Optional/external libs
try:
    import pandas as pd
except Exception:
    pd = None

try:
    from docx import Document as DocxDocument
except Exception:
    DocxDocument = None

try:
    from PIL import Image
except Exception:
    Image = None

# ---------------- CONFIG ----------------
load_dotenv()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
if not GEMINI_API_KEY:
    raise RuntimeError("GEMINI_API_KEY not set in environment")

genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel("gemini-2.5-flash")

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)

SECRET_KEY = os.getenv("FLASK_SESSION_SECRET", "change_this_secret_in_production")

# ---------------- LOGGING ----------------
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("ai-ppt-generator")

# ---------------- FLASK APP ----------------
app = Flask(__name__, static_folder="static", template_folder="templates")
app.secret_key = SECRET_KEY
app.config["MAX_CONTENT_LENGTH"] = 400 * 1024 * 1024  # 400MB
# keep sessions persistent for 30 days
app.permanent_session_lifetime = timedelta(days=30)

# expose a simple datetime value to templates (avoid exposing the module/class)
@app.context_processor
def inject_now():
    return {"now": datetime.utcnow()}

logger.info("Starting app with template_folder=%s static_folder=%s", app.template_folder, app.static_folder)
logger.info("Templates exist: %s", Path(app.template_folder).exists())
logger.info("Static exist: %s", Path(app.static_folder).exists())

# ---------------- SESSION / SID HANDLING ----------------
def get_session_id():
    """
    Resolve session id (sid) with persistence:
    - Prefer session['sid'] if present.
    - Else try 'user_sid' cookie and restore it into session.
    - Else create a new sid, store in session and mark g.set_user_sid_cookie to add cookie in after_request.
    """
    sid = session.get("sid")
    if sid:
        session.permanent = True
        logger.debug("get_session_id: using existing session.sid=%s", sid)
        return sid

    # Try persistent cookie
    sid_cookie = request.cookies.get("user_sid")
    if sid_cookie:
        session["sid"] = sid_cookie
        session.permanent = True
        logger.info("get_session_id: restored sid from user_sid cookie: %s", sid_cookie)
        return sid_cookie

    # Create new sid and request cookie set in after_request
    sid = str(uuid.uuid4())
    session["sid"] = sid
    session.permanent = True
    g.set_user_sid_cookie = sid
    logger.info("get_session_id: created new sid=%s and will set cookie", sid)
    return sid

@app.after_request
def set_user_sid_cookie(response):
    """
    If get_session_id created a new sid during this request, set the persistent cookie 'user_sid'.
    """
    sid_to_set = getattr(g, "set_user_sid_cookie", None)
    if sid_to_set:
        # configure cookie attributes
        max_age = 30 * 24 * 60 * 60  # 30 days
        cookie_args = {
            "max_age": max_age,
            "httponly": True,
            "samesite": "Lax",
            "path": "/",
        }
        # Optionally set Secure when running under HTTPS or when env var requires
        secure_flag = os.getenv("USER_SID_COOKIE_SECURE", "false").lower() in ("1","true","yes")
        if secure_flag:
            cookie_args["secure"] = True

        response.set_cookie("user_sid", sid_to_set, **cookie_args)
        logger.info("set_user_sid_cookie: set user_sid cookie=%s secure=%s samesite=%s", sid_to_set, cookie_args.get("secure", False), cookie_args["samesite"])
    return response

# ---------------- HELPERS / EXTRACTORS ----------------
def session_dir_for(sid: str) -> Path:
    d = DATA_DIR / sid
    d.mkdir(parents=True, exist_ok=True)
    (d / "images").mkdir(exist_ok=True)
    return d

def extract_pdf_structured(file_bytes: bytes, dest_dir: Path):
    doc = fitz.open(stream=file_bytes, filetype="pdf")
    pages_data = []
    for i, page in enumerate(doc):
        text = page.get_text()
        images = []
        for img in page.get_images(full=True):
            xref = img[0]
            base_image = doc.extract_image(xref)
            image_bytes = base_image["image"]
            img_ext = base_image.get("ext", "bin")
            img_filename = f"page{i+1}_img{xref}.{img_ext}"
            img_path = dest_dir / "images" / img_filename
            with open(img_path, "wb") as f:
                f.write(image_bytes)
            images.append({"path": str(img_path)})
        pages_data.append({
            "page": i + 1,
            "text": text,
            "images": images
        })
    doc.close()
    return pages_data

def extract_txt(file_bytes: bytes, filename: str):
    try:
        text = file_bytes.decode("utf-8")
    except Exception:
        try:
            text = file_bytes.decode("latin-1")
        except Exception:
            text = ""
    return [{"page": 1, "text": text, "images": []}]

def extract_csv(file_bytes: bytes, filename: str):
    if pd is None:
        return extract_txt(file_bytes, filename)
    try:
        df = pd.read_csv(io.BytesIO(file_bytes), nrows=200)
        text = df.to_string(index=False)
        return [{"page": 1, "text": text, "images": []}]
    except Exception as e:
        logger.exception("CSV extraction failed: %s", e)
        return extract_txt(file_bytes, filename)

def extract_excel(file_bytes: bytes, filename: str):
    if pd is None:
        return [{"page": 1, "text": f"Excel saved: {filename} (pandas not installed)", "images": []}]
    
    pages = []
    try:
        ext = Path(filename).suffix.lower()

        engine = "openpyxl"
        if ext == ".xls":
            engine = "xlrd"  # only if you REALLY need .xls

        xls = pd.read_excel(
            io.BytesIO(file_bytes),
            sheet_name=None,
            nrows=200,
            engine=engine
        )

        for i, (sheet_name, df) in enumerate(xls.items()):
            txt = f"Sheet: {sheet_name}\n"
            try:
                txt += df.to_string(index=False)
            except Exception:
                txt += str(df.head(50))

            pages.append({"page": i+1, "text": txt, "images": []})

        if not pages:
            pages = [{"page": 1, "text": f"Excel file {filename} had no sheets", "images": []}]

    except Exception as e:
        logger.exception("Excel extraction failed: %s", e)
        pages = [{"page": 1, "text": f"Could not parse Excel file {filename}: {e}", "images": []}]

    return pages

def extract_docx(file_bytes: bytes, filename: str):
    if DocxDocument is None:
        return [{"page": 1, "text": f"DOCX saved: {filename} (python-docx not installed)", "images": []}]
    try:
        doc = DocxDocument(io.BytesIO(file_bytes))
        full_text = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        content = "\n\n".join(full_text) or f"(No text extracted from {filename})"
        return [{"page": 1, "text": content, "images": []}]
    except Exception as e:
        logger.exception("DOCX extraction failed: %s", e)
        return [{"page": 1, "text": f"Could not parse DOCX file {filename}: {e}", "images": []}]

def extract_image_file(file_bytes: bytes, filename: str, dest_dir: Path):
    images_dir = dest_dir / "images"
    images_dir.mkdir(exist_ok=True)
    ext = Path(filename).suffix.lower().lstrip(".") or "png"
    out_name = f"uploaded_image_1.{ext}"
    out_path = images_dir / out_name
    try:
        with open(out_path, "wb") as f:
            f.write(file_bytes)
        if Image is not None:
            try:
                img = Image.open(out_path)
                img.verify()
            except Exception:
                logger.warning("Saved image could not be validated by Pillow: %s", out_path)
        return [{"page": 1, "text": "", "images": [{"path": str(out_path)}]}]
    except Exception as e:
        logger.exception("Failed to save uploaded image: %s", e)
        return [{"page": 1, "text": f"Image save failed: {filename}", "images": []}]

def extract_generic_file(file_bytes: bytes, filename: str, dest_dir: Path):
    saved_path = dest_dir / filename
    try:
        with open(saved_path, "wb") as f:
            f.write(file_bytes)
        return [{"page": 1, "text": f"File saved: {filename}", "images": []}]
    except Exception as e:
        logger.exception("Failed to save file %s: %s", filename, e)
        return [{"page": 1, "text": f"Failed to save file {filename}: {e}", "images": []}]
    
def add_bar_chart_slide(prs, title, labels, values):
    slide = prs.slides.add_slide(prs.slide_layouts[5])

    if slide.shapes.title:
        slide.shapes.title.text = title

    chart_data = CategoryChartData()
    chart_data.categories = labels
    chart_data.add_series("Data", values)

    x, y, cx, cy = Inches(1), Inches(1.5), Inches(8), Inches(4.5)

    slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        x, y, cx, cy,
        chart_data
    )
    
def extract_by_extension(filename: str, file_bytes: bytes, dest_dir: Path):
    ext = Path(filename).suffix.lower().lstrip(".")
    if ext == "pdf":
        return extract_pdf_structured(file_bytes, dest_dir)
    if ext in ("txt", "text", "md"):
        return extract_txt(file_bytes, filename)
    if ext == "csv":
        return extract_csv(file_bytes, filename)
    if ext in ("xls", "xlsx", "xlsm", "ods"):
        return extract_excel(file_bytes, filename)
    if ext == "docx":
        return extract_docx(file_bytes, filename)
    if ext in ("png", "jpg", "jpeg", "gif", "bmp", "webp", "tiff"):
        return extract_image_file(file_bytes, filename, dest_dir)
    if Image is not None:
        try:
            img = Image.open(io.BytesIO(file_bytes))
            img.verify()
            return extract_image_file(file_bytes, filename, dest_dir)
        except Exception:
            pass
    return extract_generic_file(file_bytes, filename, dest_dir)

# ---------------- LLM / UTIL ----------------
def call_gemini_json(prompt_text: str):
    try:
        response = model.generate_content(
            prompt_text,
            generation_config={"response_mime_type": "application/json"}
        )
        return response.text, None
    except Exception as e:
        logger.exception("Gemini call failed: %s", e)
        return None, str(e)

def session_image_url(sid: str, image_path: str):
    try:
        img_name = Path(image_path).name
    except Exception:
        return None
    try:
        return url_for("session_image", sid=sid, filename=img_name)
    except BuildError as e:
        logger.warning("Could not build session_image URL: %s (sid=%s img=%s)", e, sid, img_name)
        return None

def apply_instructions(pages_data, instructions):
    selected = []
    for p in pages_data:
        try:
            page_num = int(p["page"])
        except (ValueError, TypeError):
            page_num = p["page"]

        # ✅ Only filter if include_pages is non-empty
        if instructions.get("include_pages"):
            include = [int(x) for x in instructions["include_pages"]]
            if page_num not in include:
                continue

        # ✅ Only filter if exclude_pages is non-empty
        if instructions.get("exclude_pages"):
            exclude = [int(x) for x in instructions["exclude_pages"]]
            if page_num in exclude:
                continue

        selected.append(p)
    return selected

# ---------------- IMAGE SLIDE HELPER (sizing + alignment rules) ----------------
def add_image_slide(prs: Presentation, title_val: str, image_path: str, bullets: list):
    
    try:
        # target physical size in cm (width x height)
        target_w_cm = 16.15
        target_h_cm = 13.5
        cm_to_in = 1.0 / 2.54
        target_w_in = target_w_cm * cm_to_in
        target_h_in = target_h_cm * cm_to_in

        EMU_TO_IN = 914400
        slide_w_in = prs.slide_width / EMU_TO_IN
        slide_h_in = prs.slide_height / EMU_TO_IN

        layout = prs.slide_layouts[5] if len(prs.slide_layouts) > 5 else (prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0])
        slide = prs.slides.add_slide(layout)

        # Title
        try:
            if slide.shapes.title:
                slide.shapes.title.text = title_val or ""
        except Exception:
            pass

        # geometry & margins
        left_margin = 0.5
        right_margin = 0.5
        top_margin = 0.6
        bottom_margin = 0.6
        gap_between = 0.3

        img_max_h_in = slide_h_in - top_margin - bottom_margin

        # get pixel dims & DPI if PIL available
        px_w = px_h = None
        dpi_x = dpi_y = None
        try:
            if Image is not None:
                with Image.open(image_path) as im:
                    px_w, px_h = im.size
                    info = im.info
                    if "dpi" in info and isinstance(info["dpi"], (tuple, list)) and len(info["dpi"]) >= 2:
                        dpi_x, dpi_y = info["dpi"][:2]
        except Exception:
            px_w = px_h = None
            dpi_x = dpi_y = None

        default_dpi = 96.0
        if not dpi_x:
            dpi_x = default_dpi
        if not dpi_y:
            dpi_y = default_dpi

        img_w_in = img_h_in = None
        if px_w and px_h:
            img_w_in = px_w / dpi_x
            img_h_in = px_h / dpi_y

        # decide if "large"
        is_large = False
        if img_w_in and img_h_in:
            if img_w_in > target_w_in or img_h_in > target_h_in:
                is_large = True
        else:
            tgt_w_px = target_w_in * default_dpi
            tgt_h_px = target_h_in * default_dpi
            try:
                if Image is not None:
                    with Image.open(image_path) as im2:
                        px_w2, px_h2 = im2.size
                    if px_w2 > tgt_w_px or px_h2 > tgt_h_px:
                        is_large = True
            except Exception:
                is_large = False

        # compute insertion size
        if is_large:
            if img_w_in and img_h_in:
                scale = min(target_w_in / img_w_in, target_h_in / img_h_in)
                new_w_in = img_w_in * scale
                new_h_in = img_h_in * scale
            else:
                new_w_in = target_w_in
                new_h_in = target_h_in
        else:
            if img_w_in and img_h_in:
                new_w_in = img_w_in
                new_h_in = img_h_in
            else:
                try:
                    if Image is not None:
                        with Image.open(image_path) as im3:
                            px_w3, px_h3 = im3.size
                        new_w_in = px_w3 / default_dpi
                        new_h_in = px_h3 / default_dpi
                    else:
                        new_w_in = min(target_w_in, slide_w_in - left_margin - right_margin - 2.0)
                        new_h_in = min(target_h_in, img_max_h_in)
                except Exception:
                    new_w_in = min(target_w_in, slide_w_in - left_margin - right_margin - 2.0)
                    new_h_in = min(target_h_in, img_max_h_in)

        # constrain to available vertical space
        if new_h_in > img_max_h_in:
            scale_h = img_max_h_in / new_h_in
            new_w_in *= scale_h
            new_h_in = img_max_h_in

        # ensure minimum text area remains
        min_text_width_in = 2.0
        available_width_for_image = slide_w_in - left_margin - right_margin - gap_between - min_text_width_in
        if new_w_in > available_width_for_image:
            scale_w = available_width_for_image / new_w_in
            new_w_in *= scale_w
            new_h_in *= scale_w

        # vertical center image
        img_top = top_margin + max(0, (img_max_h_in - new_h_in) / 2.0)
        img_left = left_margin

        # insert image
        try:
            slide.shapes.add_picture(str(image_path), Inches(img_left), Inches(img_top), width=Inches(new_w_in), height=Inches(new_h_in))
        except Exception:
            try:
                slide.shapes.add_picture(str(image_path), Inches(img_left), Inches(img_top), width=Inches(new_w_in))
            except Exception as e:
                logger.exception("Failed to add picture: %s", e)
                return False

        # text area aligned to image top and constrained to image height
        text_left = img_left + new_w_in + gap_between
        text_width_in = slide_w_in - text_left - right_margin
        text_top = img_top
        text_height_in = new_h_in

        if text_width_in < 1.5:
            reduce_by = (1.5 - text_width_in)
            new_w_in = max(1.5, new_w_in - reduce_by)
            text_left = img_left + new_w_in + gap_between
            text_width_in = slide_w_in - text_left - right_margin

        tx = slide.shapes.add_textbox(Inches(text_left), Inches(text_top), Inches(text_width_in), Inches(text_height_in))
        tf = tx.text_frame
        tf.word_wrap = True
        # small margins
        try:
            tf.margin_top = Inches(0.03)
            tf.margin_bottom = Inches(0.03)
            tf.margin_left = Inches(0.04)
            tf.margin_right = Inches(0.04)
            tf.vertical_anchor = MSO_ANCHOR.TOP
        except Exception:
            pass

        # bullets formatting
        # bullets formatting
        max_bullets = 6
        bullets = bullets or []
        bullets = bullets[:max_bullets]
        n = len(bullets)
        if n <= 2:
            font_size = 22
        elif n <= 4:
            font_size = 18
        else:
            font_size = 15
        max_chars = 160 if font_size >= 18 else 120

        tf.clear()
        first = True
        for b in bullets:
            text_line = (b or "").strip()
            if not text_line:
                continue
            if len(text_line) > max_chars:
                text_line = text_line[:max_chars].rstrip() + "..."

            if first:
                para = tf.paragraphs[0]
                first = False
            else:
                para = tf.add_paragraph()

            para.level = 0                          # ✅ no indent on any bullet
            para.alignment = PP_ALIGN.LEFT

            run = para.add_run()
            run.text = "• " + text_line             # ✅ manual bullet for consistent style
            run.font.size = Pt(font_size)
            run.font.name = "Calibri"
            run.font.bold = False

            # ✅ spacing
            from pptx.util import Pt as PtUtil
            from pptx.oxml.ns import qn
            from lxml import etree
            pPr = para._p.get_or_add_pPr()
            # space before each bullet
            spcBef = etree.SubElement(pPr, qn("a:spcBef"))
            spcPts = etree.SubElement(spcBef, qn("a:spcPts"))
            spcPts.set("val", "120")   # 12pt before each bullet
            # line spacing
            lnSpc = etree.SubElement(pPr, qn("a:lnSpc"))
            lnSpcPct = etree.SubElement(lnSpc, qn("a:spcPct"))
            lnSpcPct.set("val", "115000")  # 115% line spacing

        if not bullets:
            para = tf.paragraphs[0]
            run = para.add_run()
            run.text = (title_val or "")[:300]
            run.font.size = Pt(18)
            run.font.name = "Calibri"
            para.alignment = PP_ALIGN.LEFT
            

        return True
    except Exception as e:
        logger.exception("add_image_slide error: %s", e)
        return False

# ---------------- PER-PAGE LLM SLIDE GENERATION ----------------
def generate_slide_json_for_page(page, page_index, project_title=None, max_chars=3000):
    text = page.get("text", "") or ""
    excerpt = text[:max_chars]
    prompt = f"""
You are creating a concise presentation slide for source page {page_index}.
Project title: "{project_title or ''}"
Source excerpt (do not add new facts, only summarize / reword):
\"\"\"{excerpt}\"\"\"

Produce a JSON object only (no other text) with this structure:
{{
  "title": "A short title (6 words or fewer)",
  "bullets": ["3-6 concise bullets, each 8-18 words max"],
  "notes": "Optional speaker notes",
  "use_image": true
}}

Rules:
- Only use facts present in the excerpt. Do not invent new facts.
- Keep bullets short and presentation-ready.
- If the excerpt contains headings, use them as the title.
- "use_image" true only if the page image helps illustrate the slide.
- Output must be valid JSON and nothing else.
"""
    try:
        resp = model.generate_content(
            prompt,
            generation_config={"response_mime_type": "application/json"}
        )
        slide_json = json.loads(resp.text)
        slide_json.setdefault("title", "")
        slide_json.setdefault("bullets", [])
        slide_json.setdefault("notes", "")
        slide_json.setdefault("use_image", False)
        return slide_json, None
    except Exception as e:
        logger.exception("Per-page Gemini call failed for page %s: %s", page_index, e)
        return None, str(e)
    
# ---------------- EXCEL PPT GENERATION ----------------
def generate_ppt_from_excel(file_bytes: bytes, project_title: str, prs: Presentation, instructions: dict = None):
    if pd is None:
        return 0, "pandas not installed"

    instructions = instructions or {}
    focus_sheets    = [s.lower() for s in instructions.get("focus_sheets", [])]
    exclude_sheets  = [s.lower() for s in instructions.get("exclude_sheets", [])]
    focus_columns   = [c.lower() for c in instructions.get("focus_columns", [])]
    max_rows        = int(instructions.get("max_rows", 20))
    chart_types     = instructions.get("chart_types", "auto")
    add_summary     = instructions.get("add_summary", True)
    slides_per_page = int(instructions.get("slides_per_page", 1))

    try:
        sheets = pd.read_excel(io.BytesIO(file_bytes), sheet_name=None, nrows=500)
    except Exception as e:
        return 0, str(e)

    meaningful = 0

    for sheet_name, df in sheets.items():
        sheet_lower = sheet_name.lower()
        if focus_sheets and sheet_lower not in focus_sheets:
            continue
        if exclude_sheets and sheet_lower in exclude_sheets:
            continue
        if df.empty:
            continue

        df = df.dropna(how="all").reset_index(drop=True)

        if focus_columns:
            cols_to_keep = [c for c in df.columns if str(c).lower() in focus_columns]
            if cols_to_keep:
                df = df[cols_to_keep]

        df = df.head(max_rows)

        # -------- SUMMARY SLIDE --------
        if add_summary:
            summary_slide = prs.slides.add_slide(prs.slide_layouts[1])
            if summary_slide.shapes.title:
                summary_slide.shapes.title.text = f"Sheet: {sheet_name}"
            try:
                tf = summary_slide.placeholders[1].text_frame
                tf.clear()
                summary_lines = [
                    f"Rows: {len(df)}",
                    f"Columns: {len(df.columns)}",
                    f"Column names: {', '.join(str(c) for c in df.columns[:10])}",
                ]
                num_cols_all = df.select_dtypes(include="number").columns.tolist()
                if num_cols_all:
                    summary_lines.append(f"Numeric columns: {', '.join(str(c) for c in num_cols_all[:8])}")
                    for col in num_cols_all[:3]:
                        try:
                            summary_lines.append(
                                f"{col} — min: {df[col].min():.2f}, max: {df[col].max():.2f}, avg: {df[col].mean():.2f}"
                            )
                        except Exception:
                            pass
                for line in summary_lines:
                    p = tf.add_paragraph()
                    p.text = line
                    p.font.size = Pt(16)
                    p.level = 0
            except Exception:
                pass
            meaningful += 1

        # -------- CHART SLIDE per numeric column --------
        num_cols = df.select_dtypes(include="number").columns.tolist()

        for col in num_cols:
            col_data = df[col].dropna()
            if col_data.empty:
                continue

            label_col = None
            for c in df.columns:
                if c != col and df[c].dtype == object:
                    label_col = c
                    break

            labels = (
                [str(v)[:20] for v in df[label_col].iloc[:len(col_data)].values]
                if label_col else
                [str(i + 1) for i in range(len(col_data))]
            )
            values = col_data.tolist()

            if len(labels) > 20:
                labels = labels[:20]
                values = values[:20]

            if not values:
                continue

            n = len(values)
            if chart_types == "pie":
                ct = XL_CHART_TYPE.PIE
            elif chart_types == "bar":
                ct = XL_CHART_TYPE.COLUMN_CLUSTERED
            elif chart_types == "line":
                ct = XL_CHART_TYPE.LINE
            else:
                if n <= 6:
                    ct = XL_CHART_TYPE.PIE
                elif n <= 15:
                    ct = XL_CHART_TYPE.COLUMN_CLUSTERED
                else:
                    ct = XL_CHART_TYPE.LINE

            try:
                chart_slide = prs.slides.add_slide(prs.slide_layouts[5])
                if chart_slide.shapes.title:
                    chart_slide.shapes.title.text = f"{sheet_name} — {col}"
                chart_data = CategoryChartData()
                chart_data.categories = labels
                chart_data.add_series(str(col), values)
                x, y, cx, cy = Inches(0.5), Inches(1.5), Inches(9), Inches(5)
                chart_slide.shapes.add_chart(ct, x, y, cx, cy, chart_data)
                meaningful += 1
            except Exception as e:
                logger.warning("Chart failed for col %s: %s", col, e)
                continue

        # -------- DATA TABLE SLIDES (only when slides_per_page > 1) --------
        # -------- DATA TABLE SLIDES (only when slides_per_page > 1) --------
        if slides_per_page > 1 and not df.empty:
            # Split ROWS across multiple slides instead of columns
            rows_per_slide = max(5, len(df) // slides_per_page)
            row_chunks = [df.iloc[i:i + rows_per_slide] for i in range(0, len(df), rows_per_slide)]

            all_cols = df.columns.tolist()

            for chunk_idx, chunk_df in enumerate(row_chunks):
                try:
                    table_slide = prs.slides.add_slide(prs.slide_layouts[5])
                    if table_slide.shapes.title:
                        table_slide.shapes.title.text = f"{sheet_name} — Rows {chunk_idx * rows_per_slide + 1}–{chunk_idx * rows_per_slide + len(chunk_df)}"

                    tf_box = table_slide.shapes.add_textbox(
                        Inches(0.5), Inches(1.5), Inches(9), Inches(5)
                    )
                    tf = tf_box.text_frame
                    tf.word_wrap = True

                    # Header row
                    header = tf.paragraphs[0]
                    header.text = "  |  ".join(str(c) for c in all_cols[:8])  # cap at 8 cols for readability
                    header.font.size = Pt(12)
                    header.font.bold = True

                    # Data rows
                    for _, row in chunk_df.iterrows():
                        p = tf.add_paragraph()
                        p.text = "  |  ".join(
                            f"{row[c]:.2f}" if isinstance(row[c], float) else str(row[c])
                            for c in all_cols[:8]
                        )
                        p.font.size = Pt(11)

                    meaningful += 1
                except Exception as e:
                    logger.warning("Data table slide failed for chunk %s: %s", chunk_idx, e)
                    continue

    return meaningful, None

# ---------------- ROUTES ----------------
@app.route("/routes", methods=["GET"])
def show_routes():
    routes = []
    for rule in app.url_map.iter_rules():
        routes.append({"endpoint": rule.endpoint, "rule": str(rule), "methods": sorted([m for m in rule.methods if m not in ("HEAD","OPTIONS")])})
    return jsonify(routes)

@app.route("/session_image/<sid>/<filename>")
def session_image(sid, filename):
    sdir = session_dir_for(sid)
    images_dir = sdir / "images"
    target = images_dir / filename
    if not target.exists():
        abort(404)
    return send_file(target)

@app.route("/", methods=["GET"])
def upload_page():
    sid = get_session_id()
    sdir = session_dir_for(sid)
    session_pages = (sdir / "pages.json").exists()
    try:
        return render_template("upload.html", session_pages=session_pages)
    except TemplateNotFound as e:
        logger.warning("Template not found: %s", e)
        return "<h1>Upload page missing template</h1>", 500

@app.route("/upload", methods=["POST"])
def upload():
    sid = get_session_id()
    sdir = session_dir_for(sid)

    uploaded = request.files.get("file")
    if not uploaded:
        flash("No file uploaded")
        return redirect(url_for("upload_page"))

    filename = uploaded.filename or f"uploaded_{int(datetime.utcnow().timestamp())}"
    file_bytes = uploaded.read()
    ext = Path(filename).suffix.lower().lstrip(".")

    try:
        pages_data = extract_by_extension(filename, file_bytes, sdir)
    except Exception as e:
        logger.exception("Extraction failed: %s", e)
        pages_data = [{"page": 1, "text": f"Saved file: {filename}", "images": []}]
        flash("File saved but extraction failed; see server logs.")

    with open(sdir / "pages.json", "w", encoding="utf-8") as f:
        json.dump(pages_data, f, ensure_ascii=False)

    # ✅ save original file bytes and type for Excel PPT generation
    if ext in ("xls", "xlsx", "xlsm", "ods"):
        with open(sdir / "original_file.bin", "wb") as f:
            f.write(file_bytes)

    meta_file = sdir / "meta.json"
    meta = {"chat_history": [], "instructions": {}, "project_title": "", "selected_pages": [], "file_type": ext, "filename": filename}
    with open(meta_file, "w", encoding="utf-8") as f:
        json.dump(meta, f)

    flash("File uploaded and processed")
    return redirect(url_for("chat"))

@app.route("/chat", methods=["GET"])
def chat():
    sid = get_session_id()
    sdir = session_dir_for(sid)
    pages_file = sdir / "pages.json"
    if not pages_file.exists():
        flash("No file uploaded yet")
        return redirect(url_for("upload_page"))

    with open(pages_file, "r", encoding="utf-8") as f:
        pages_data = json.load(f)

    meta_file = sdir / "meta.json"
    if meta_file.exists():
        with open(meta_file, "r", encoding="utf-8") as f:
            meta = json.load(f)
    else:
        meta = {"chat_history": [], "instructions": {}, "project_title": "", "selected_pages": []}

    instructions = meta.get("instructions", {})
    filtered_pages = apply_instructions(pages_data, instructions) if instructions else pages_data
    selected_pages = set(meta.get("selected_pages", []))

    preview_pages = []
    for p in filtered_pages:
        page_num = p.get("page")
        preview = {
            "page": page_num,
            "text_excerpt": p.get("text", ""),      # ✅ full text, no truncation
            "image_url": None,
            "image_urls": [],                        # ✅ all image URLs
            "images_count": len(p.get("images", [])),
        }
        # ✅ collect ALL image URLs
        for img in p.get("images", []):
            img_path = img.get("path")
            if img_path:
                url = session_image_url(sid, img_path)
                if url:
                    preview["image_urls"].append(url)

        # backward compat — first image
        if preview["image_urls"]:
            preview["image_url"] = preview["image_urls"][0]

        preview_pages.append(preview)

# keep image_url for backward compat with existing template
        if preview["image_urls"]:
            preview["image_url"] = preview["image_urls"][0]

    chat_history = meta.get("chat_history", [])
    project_title = meta.get("project_title", "")
    try:
        return render_template("chat.html", chat_history=chat_history, filtered_pages=preview_pages, sid=sid, project_title=project_title)
    except TemplateNotFound as e:
        logger.warning("Template not found: %s", e)
        return "<h1>Chat template missing</h1>", 500

@app.route("/parse_instructions", methods=["POST"])
def parse_instructions():
    sid = get_session_id()
    sdir = session_dir_for(sid)
    user_input = request.form.get("user_input", "").strip()
    project_title = request.form.get("project_title", "").strip()
    pages_file = sdir / "pages.json"
    meta_file = sdir / "meta.json"

    if not pages_file.exists():
        flash("No file uploaded")
        return redirect(url_for("upload_page"))

    with open(pages_file, "r", encoding="utf-8") as f:
        pages_data = json.load(f)

    if meta_file.exists():
        with open(meta_file, "r", encoding="utf-8") as f:
            meta = json.load(f)
    else:
        meta = {"chat_history": [], "instructions": {}, "project_title": "", "selected_pages": [], "file_type": ""}

    file_type = meta.get("file_type", "")
    is_excel = file_type in ("xls", "xlsx", "xlsm", "ods")

    # ✅ EXCEL: different instruction prompt
    if is_excel:
        prompt = f"""
User request:
{user_input}

This is an Excel file. Convert the user request into JSON:
{{
    "focus_sheets": [],
    "exclude_sheets": [],
    "focus_columns": [],
    "max_rows": 20,
    "chart_types": "auto",
    "add_summary": true,
    "slides_per_page": 1
}}

Rules:
- "only sheet Sales" -> focus_sheets: ["Sales"]
- "ignore sheet Sheet2" -> exclude_sheets: ["Sheet2"]
- "only show Revenue and Profit columns" -> focus_columns: ["Revenue", "Profit"]
- "top 10 rows" -> max_rows: 10
- "use bar charts" -> chart_types: "bar"
- "use pie charts" -> chart_types: "pie"
- "use line charts" -> chart_types: "line"
- "auto" means auto-detect best chart type per column
- "no summary" -> add_summary: false
- "more slides" or "detailed slides" -> slides_per_page = 3
- default: focus_sheets [], exclude_sheets [], focus_columns [], max_rows 20, chart_types "auto", add_summary true, slides_per_page 1
- Output ONLY JSON
"""
    # ✅ NON-EXCEL: original prompt
    else:
        prompt = f"""
User request:
{user_input}

Available pages:
{[p['page'] for p in pages_data]}

Convert into JSON:
{{
    "include_pages": [],
    "exclude_pages": [],
    "extract_images_from_pages": [],
    "slides_per_page": 1,
    "add_charts": false
}}

Rules:
- "add charts", "visualize data", "pie chart", "bar chart" → add_charts = true
- pages 2-5 -> [2,3,4,5]
- "ignore page 1" -> exclude_pages [1]
- "include images from page 3" -> extract_images_from_pages [3]
- "more slides" or "detailed slides" -> slides_per_page = 3 to 5
- default slides_per_page = 1
- Output ONLY JSON
"""

    text, err = call_gemini_json(prompt)

    if err or not text:
        meta["chat_history"].append({"role": "user", "content": user_input})
        meta["chat_history"].append({"role": "assistant", "content": f"Couldn't understand request: {err}"})
        if project_title:
            meta["project_title"] = project_title
        with open(meta_file, "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False)
        flash("Could not parse instructions from model")
        return redirect(url_for("chat"))

    try:
        instructions = json.loads(text)
    except Exception as e:
        meta["chat_history"].append({"role": "user", "content": user_input})
        meta["chat_history"].append({"role": "assistant", "content": f"Parsing JSON failed: {e}"})
        if project_title:
            meta["project_title"] = project_title
        with open(meta_file, "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False)
        flash("Model response couldn't be parsed as JSON")
        return redirect(url_for("chat"))

    if not is_excel:
        existing_include = set(meta.get("instructions", {}).get("include_pages", []))
        model_include = set(instructions.get("include_pages", [])) if instructions.get("include_pages") else set()
        merged_include = sorted(list(model_include)) if model_include else sorted(list(existing_include))
        instructions["include_pages"] = merged_include

    meta["instructions"] = instructions
    if project_title:
        meta["project_title"] = project_title
    meta.setdefault("chat_history", [])
    meta["chat_history"].append({"role": "user", "content": user_input})
    meta["chat_history"].append({"role": "assistant", "content": f"Applied instructions: {instructions}"})

    with open(meta_file, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False)

    flash("Instructions applied")
    return redirect(url_for("chat"))

@app.route("/api/toggle_page", methods=["POST"])
def api_toggle_page():
    sid = get_session_id()
    sdir = session_dir_for(sid)
    data = request.get_json(silent=True)
    if not data:
        return jsonify({"success": False, "error": "Invalid JSON body"}), 400

    page = data.get("page")
    action = data.get("action", "").lower()
    try:
        page_num = int(page)
    except Exception:
        return jsonify({"success": False, "error": "Invalid page number"}), 400
    if action not in ("select", "unselect"):
        return jsonify({"success": False, "error": "Unknown action"}), 400

    meta_file = sdir / "meta.json"
    if meta_file.exists():
        with open(meta_file, "r", encoding="utf-8") as f:
            meta = json.load(f)
    else:
        meta = {"chat_history": [], "instructions": {}, "project_title": "", "selected_pages": []}

    selected_pages = set(meta.get("selected_pages", []))

    if action == "select":
        selected_pages.add(page_num)
        selected = True
    else:
        selected_pages.discard(page_num)
        selected = False

    meta["selected_pages"] = sorted(list(selected_pages))
    meta.setdefault("chat_history", [])
    meta["chat_history"].append({"role": "assistant", "content": f"Page {page_num} {'selected' if selected else 'unselected'}."})

    with open(meta_file, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False)

    return jsonify({"success": True, "selected": selected, "selected_pages": meta["selected_pages"]})

@app.route("/toggle_page", methods=["POST"])
def toggle_page():
    # fallback for non-JS clients
    sid = get_session_id()
    sdir = session_dir_for(sid)
    page_str = request.form.get("page")
    action = request.form.get("action", "").lower()
    if not page_str:
        flash("Page not specified")
        return redirect(url_for("chat"))
    try:
        page_num = int(page_str)
    except ValueError:
        flash("Invalid page number")
        return redirect(url_for("chat"))

    if action not in ("select", "unselect"):
        flash("Unknown action")
        return redirect(url_for("chat"))

    meta_file = sdir / "meta.json"
    if meta_file.exists():
        with open(meta_file, "r", encoding="utf-8") as f:
            meta = json.load(f)
    else:
        meta = {"chat_history": [], "instructions": {}, "project_title": "", "selected_pages": []}

    selected_pages = set(meta.get("selected_pages", []))
    if action == "select":
        selected_pages.add(page_num)
        action_text = "selected"
    else:
        selected_pages.discard(page_num)
        action_text = "unselected"

    meta["selected_pages"] = sorted(list(selected_pages))
    meta.setdefault("chat_history", [])
    meta["chat_history"].append({"role": "assistant", "content": f"Page {page_num} {action_text}."})

    with open(meta_file, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False)

    return redirect(url_for("chat"))

@app.route("/generate_ppt", methods=["POST"])
def generate_ppt():
    sid = get_session_id()
    sdir = session_dir_for(sid)
    pages_file = sdir / "pages.json"
    meta_file = sdir / "meta.json"

    if not pages_file.exists() or not meta_file.exists():
        flash("Missing data")
        return redirect(url_for("upload_page"))

    with open(pages_file, "r", encoding="utf-8") as f:
        pages_data = json.load(f)

    with open(meta_file, "r", encoding="utf-8") as f:
        meta = json.load(f)

    instructions = meta.get("instructions", {})
    project_title = meta.get("project_title", "").strip()
    title_text = project_title or "Presentation"
    file_type = meta.get("file_type", "")

    prs = Presentation()

    # Title slide
    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    if title_slide.shapes.title:
        title_slide.shapes.title.text = title_text

    # ✅ EXCEL BRANCH
    if file_type in ("xls", "xlsx", "xlsm", "ods"):
        original_file = sdir / "original_file.bin"
        if not original_file.exists():
            flash("Original Excel file not found.")
            return redirect(url_for("chat"))

        with open(original_file, "rb") as f:
            file_bytes = f.read()

        # ✅ EXCEL BRANCH  — find this line and add instructions=instructions
        meaningful, err = generate_ppt_from_excel(file_bytes, project_title, prs, instructions=instructions)
        if err:
            flash(f"Excel PPT generation failed: {err}")
            return redirect(url_for("chat"))

    # ✅ ALL OTHER FILE TYPES (PDF, DOCX, TXT, etc.)
    else:
        if not instructions:
            flash("No instructions provided. Please give instructions in chat.")
            return redirect(url_for("chat"))

        slides_per_page = instructions.get("slides_per_page", 1)
        add_charts = instructions.get("add_charts", False)

        pages_to_use = apply_instructions(pages_data, instructions)
        if not pages_to_use:
            pages_to_use = pages_data

        if not pages_to_use:
            flash("No pages available to generate slides from.")
            return redirect(url_for("chat"))

        meaningful = 0
        CHARS_PER_SLIDE = 800  # max characters shown per slide before continuing on next

        for page in pages_to_use:
            page_num = page.get("page")
            text = (page.get("text", "") or "").strip()
            images = page.get("images", [])

            if not text:
                continue

            # -------- SPLIT TEXT INTO CHUNKS SO NO DATA IS LOST --------
            # Always split by fixed char size regardless of slides_per_page
            # slides_per_page just reduces chunk size further for more detail
            effective_chunk_size = max(300, CHARS_PER_SLIDE // max(1, slides_per_page))

            chunks = []
            start = 0
            while start < len(text):
                end = start + effective_chunk_size
                # try to break at a newline boundary so we don't cut mid-sentence
                if end < len(text):
                    boundary = text.rfind("\n", start, end)
                    if boundary > start:
                        end = boundary
                chunks.append(text[start:end].strip())
                start = end

            chunks = [c for c in chunks if c]  # drop empty

            for idx, chunk in enumerate(chunks):
                slide_num_label = f"{page_num}-{idx+1}"
                is_continued = idx > 0
                is_more = (idx + 1) < len(chunks)

                title_val = f"Page {page_num}" + (f" (cont. {idx+1})" if is_continued else "")

                # -------- TRY LLM FOR TITLE+BULLETS, FALL BACK TO RAW TEXT --------
                slide_json, err = generate_slide_json_for_page(
                    {"page": slide_num_label, "text": chunk, "images": images if idx == 0 else []},
                    page_index=slide_num_label,
                    project_title=project_title
                )

                use_image = False
                img_path = None
                if slide_json and not err:
                    title_val = slide_json.get("title") or title_val
                    bullets = slide_json.get("bullets") or []
                    use_image = bool(slide_json.get("use_image")) and bool(images) and idx == 0
                    if use_image:
                        img_path = images[0].get("path")
                        if not img_path or not Path(img_path).exists():
                            use_image = False
                else:
                    # LLM failed — use raw chunk as plain text, no bullets
                    bullets = []

                # -------- BUILD SLIDE --------
                if use_image and img_path:
                    add_image_slide(prs, title_val, img_path, bullets)
                else:
                    slide = prs.slides.add_slide(prs.slide_layouts[1])
                    if slide.shapes.title:
                        slide.shapes.title.text = title_val

                    try:
                        tf = slide.placeholders[1].text_frame
                        tf.clear()
                        tf.word_wrap = True

                        if bullets:
                            # LLM gave us bullets — show them
                            for b in bullets:
                                if b.strip():
                                    p = tf.add_paragraph()
                                    p.text = b.strip()
                                    p.font.size = Pt(18)
                            # ✅ always append the raw chunk below bullets so no data is lost
                                
                        else:
                            # No bullets — show raw text directly
                            p = tf.add_paragraph()
                            p.text = chunk
                            p.font.size = Pt(14)

                        # ✅ continued indicator
                        if is_more:
                            cont = tf.add_paragraph()
                            cont.text = "▶ Continued on next slide..."
                            cont.font.size = Pt(10)
                            cont.font.bold = True

                    except Exception as e:
                        logger.warning("Slide text fill failed page %s chunk %s: %s", page_num, idx, e)

                if add_charts and bullets:
                    try:
                        labels = [f"Point {i+1}" for i in range(len(bullets))]
                        values = [len(b) for b in bullets]
                        add_bar_chart_slide(prs, f"{title_val} - Analysis", labels, values)
                    except Exception as e:
                        logger.warning("Chart error: %s", e)

                meaningful += 1

        if meaningful == 0:
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            if slide.shapes.title:
                slide.shapes.title.text = "Summary"
            combined = "\n".join([p.get("text", "") for p in pages_to_use])
            tf = slide.placeholders[1].text_frame
            tf.text = combined[:2000]
    # ✅ SAVE
    out_buffer = io.BytesIO()
    prs.save(out_buffer)
    out_buffer.seek(0)

    ppt_path = sdir / f"presentation_{int(datetime.utcnow().timestamp())}.pptx"
    with open(ppt_path, "wb") as f:
        f.write(out_buffer.read())

    meta["latest_ppt"] = str(ppt_path)
    with open(meta_file, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False)

    flash("PPT generated successfully")
    return redirect(url_for("download_ppt"))

@app.route("/download_ppt", methods=["GET"])
def download_ppt():
    sid = get_session_id()
    sdir = session_dir_for(sid)
    meta_file = sdir / "meta.json"
    if not meta_file.exists():
        flash("No PPT available")
        return redirect(url_for("upload_page"))
    with open(meta_file, "r", encoding="utf-8") as f:
        meta = json.load(f)
    ppt_path = meta.get("latest_ppt")
    if not ppt_path or not Path(ppt_path).exists():
        flash("No PPT generated yet")
        return redirect(url_for("chat"))
    return send_file(ppt_path, as_attachment=True, download_name=Path(ppt_path).name)

# ---------------- RUN ----------------
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8000, debug=True)
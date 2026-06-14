import re
import json
import os
import uuid
import struct
from datetime import datetime

import olefile

from flask import Flask, render_template, request, redirect, url_for
from pptx import Presentation
from docx import Document
import PyPDF2
from groq import Groq, APIStatusError
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# --------------------
# Flask Setup
# --------------------
app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = "uploads"
app.config['HISTORY_FOLDER'] = "history_data"
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['HISTORY_FOLDER'], exist_ok=True)

ALLOWED_EXTENSIONS = {".pptx", ".ppt", ".pdf", ".docx"}


# --------------------
# Jinja Filters
# --------------------
@app.template_filter('format_explanation')
def format_explanation(text):
    # Convert **bold** markdown to <strong>
    text = re.sub(r'\*\*(.+?)\*\*', r'<strong>\1</strong>', text)
    # Convert line breaks into <br> for readability
    text = text.replace('\n', '<br>')
    return text


# --------------------
# Groq Client
# --------------------
API_KEY = os.getenv('GROQ_API_KEY')
if not API_KEY:
    raise RuntimeError(
        "GROQ_API_KEY is not set. Add it to your .env file "
        "(get a free key at https://console.groq.com/keys)."
    )

client = Groq(api_key=API_KEY)

# Model used for slide explanations.
# llama-3.3-70b-versatile is fast and free-tier friendly on Groq.
GROQ_MODEL = "llama-3.3-70b-versatile"


# --------------------
# Extract Text - Legacy .ppt (binary OLE format)
# --------------------
# Record types from the MS-PPT (PowerPoint 97-2003) binary file format spec.
_PPT_CONTAINER_TYPES = {
    0x03E8,  # Document
    0x03EE,  # Slide
    0x03EF,  # SlideAtom (atom, but safe to recurse - len-bounded)
    0x03F0,  # Notes
    0x03F8,  # Environment
    0x0400,  # List
    0x040C,  # MainMaster
    0x041C,  # SlideBase
    0x041D,  # SlideBaseAtom
    0x0FF0,  # SlideListWithText
    0x0F03,  # Drawing
    0x0F02,  # GroupContainer (escher)
    0x0F01,  # DrawingContainer (escher)
    0x1388,  # ExObjList
}

_RT_TEXT_CHARS_ATOM = 0x0FA0  # UTF-16LE text
_RT_TEXT_BYTES_ATOM = 0x0FA8  # 8-bit (CP1252) text
_RT_SLIDE = 0x03EE


def _ppt_iter_records(data, start, end):
    pos = start
    while pos + 8 <= end:
        _ver_inst, rec_type, rec_len = struct.unpack_from('<HHI', data, pos)
        body_start = pos + 8
        body_end = body_start + rec_len
        if body_end > end:
            break
        yield rec_type, body_start, body_end
        pos = body_end


def _ppt_collect_runs(data):
    """Walk the PowerPoint Document stream, returning a flat list of
    ('boundary' | 'text', value) tuples in document order."""
    runs = []

    def walk(start, end):
        for rec_type, b_start, b_end in _ppt_iter_records(data, start, end):
            if rec_type == _RT_SLIDE:
                runs.append(('boundary', None))
                walk(b_start, b_end)
            elif rec_type in _PPT_CONTAINER_TYPES:
                walk(b_start, b_end)
            elif rec_type == _RT_TEXT_CHARS_ATOM:
                text = data[b_start:b_end].decode('utf-16-le', errors='ignore')
                if text.strip():
                    runs.append(('text', text))
            elif rec_type == _RT_TEXT_BYTES_ATOM:
                text = data[b_start:b_end].decode('cp1252', errors='ignore')
                if text.strip():
                    runs.append(('text', text))
            elif b_end - b_start >= 8:
                # Unknown record type that's large enough to itself contain
                # nested records - recurse defensively in case it's a
                # container type not in our known list.
                walk(b_start, b_end)

    walk(0, len(data))
    return runs


def extract_text_ppt(file_path):
    if not olefile.isOleFile(file_path):
        raise ValueError(
            "This .ppt file isn't a valid PowerPoint 97-2003 binary file "
            "(or it's corrupted)."
        )

    ole = olefile.OleFileIO(file_path)
    try:
        if not ole.exists('PowerPoint Document'):
            raise ValueError(
                "This .ppt file doesn't contain a 'PowerPoint Document' stream "
                "and may be corrupted or in an unsupported format."
            )
        data = ole.openstream('PowerPoint Document').read()
    finally:
        ole.close()

    runs = _ppt_collect_runs(data)

    slides = []
    current = []
    started = False
    for marker, text in runs:
        if marker == 'boundary':
            if started:
                slides.append(' '.join(current).strip())
            current = []
            started = True
        else:
            # Normalize: .ppt uses CR (\r) as the paragraph break within a
            # text run; convert to \n to match python-pptx's convention so
            # downstream formatting (format_explanation filter) behaves the
            # same regardless of source file type.
            current.append(text.strip().replace('\r', '\n'))

    if started:
        slides.append(' '.join(current).strip())

    if not slides:
        all_text = ' '.join(t for m, t in runs if m == 'text').strip()
        slides = [all_text.replace('\r', '\n')] if all_text else []

    return slides


# --------------------
# Extract Text - PPTX/PPT
# --------------------
def extract_text_pptx(file_path):
    ppt = Presentation(file_path)
    slides_text = []

    for slide in ppt.slides:
        text = ""
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                text += shape.text + " "
        slides_text.append(text.strip())

    return slides_text


# --------------------
# Extract Text - PDF
# --------------------
def extract_text_pdf(file_path):
    pages_text = []
    with open(file_path, "rb") as f:
        reader = PyPDF2.PdfReader(f)
        for page in reader.pages:
            text = page.extract_text() or ""
            pages_text.append(text.strip())
    return pages_text


# --------------------
# Extract Text - DOCX
# --------------------
def extract_text_docx(file_path):
    doc = Document(file_path)

    chunks = []
    current_chunk = []

    def flush_chunk():
        if current_chunk:
            chunks.append("\n".join(current_chunk).strip())
            current_chunk.clear()

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        style = (para.style.name or "").lower()
        if style.startswith("heading") or style == "title":
            flush_chunk()
            current_chunk.append(text)
        else:
            current_chunk.append(text)

    flush_chunk()

    if not chunks:
        chunks = [""]

    return chunks


# --------------------
# Dispatcher
# --------------------
def extract_text(file_path, extension):
    if extension == ".ppt":
        return extract_text_ppt(file_path)
    elif extension == ".pptx":
        return extract_text_pptx(file_path)
    elif extension == ".pdf":
        return extract_text_pdf(file_path)
    elif extension == ".docx":
        return extract_text_docx(file_path)
    else:
        raise ValueError("Unsupported file type")


# --------------------
# AI Explanation Function
# --------------------
def explain_slide(text):
    try:
        response = client.chat.completions.create(
            model=GROQ_MODEL,
            messages=[
                {
                    "role": "system",
                    "content": "You are a helpful teacher who explains presentation "
                                "or document content in simple, easy English for students."
                },
                {
                    "role": "user",
                    "content": f"Explain this content in simple, easy "
                                f"English for students:\n\n{text}"
                }
            ],
            temperature=0.7,
            max_tokens=1024,
        )
        return response.choices[0].message.content
    except APIStatusError as e:
        if e.status_code == 429:
            raise Exception(
                "API quota exceeded. Please check your Groq API quota or "
                "use a different API key."
            )
        raise


# --------------------
# History Helpers
# --------------------
def history_path(entry_id):
    safe_id = re.sub(r'[^a-zA-Z0-9\-]', '', entry_id)
    return os.path.join(app.config['HISTORY_FOLDER'], f"{safe_id}.json")


def save_history_entry(filename, results):
    entry_id = str(uuid.uuid4())
    entry = {
        "id": entry_id,
        "filename": filename,
        "date": datetime.now().isoformat(),
        "slide_count": len(results),
        "results": results,
    }
    with open(history_path(entry_id), "w", encoding="utf-8") as f:
        json.dump(entry, f, ensure_ascii=False, indent=2)
    return entry_id


def load_history_entry(entry_id):
    path = history_path(entry_id)
    if not os.path.exists(path):
        return None
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def list_history_entries():
    entries = []
    folder = app.config['HISTORY_FOLDER']
    for fname in os.listdir(folder):
        if not fname.endswith(".json"):
            continue
        path = os.path.join(folder, fname)
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            entries.append({
                "id": data.get("id"),
                "filename": data.get("filename"),
                "date": data.get("date"),
                "slide_count": data.get("slide_count", 0),
                "preview": (data.get("results") or [""])[0][:220] if data.get("results") else "",
            })
        except (json.JSONDecodeError, OSError):
            continue

    entries.sort(key=lambda e: e["date"], reverse=True)
    return entries


# --------------------
# Home Route
# --------------------
@app.route('/')
def home():
    return render_template('index.html')


@app.route('/history')
def history():
    entries = list_history_entries()
    return render_template('history.html', entries=entries)


@app.route('/history/<entry_id>')
def history_detail(entry_id):
    entry = load_history_entry(entry_id)
    if entry is None:
        return render_template("error.html",
                                error="Not Found",
                                message="This history entry could not be found.")
    return render_template("result.html",
                            results=entry["results"],
                            filename=entry.get("filename"),
                            entry_date=entry.get("date"))


@app.route('/history/clear', methods=['POST'])
def clear_history():
    folder = app.config['HISTORY_FOLDER']
    for fname in os.listdir(folder):
        if fname.endswith(".json"):
            try:
                os.remove(os.path.join(folder, fname))
            except OSError:
                pass
    return redirect(url_for('history'))


@app.route('/settings')
def settings():
    return render_template('settings.html')


# --------------------
# Upload Route
# --------------------
@app.route('/upload', methods=['POST'])
def upload():
    file = request.files['ppt']

    original_name = file.filename or ""
    _, extension = os.path.splitext(original_name)
    extension = extension.lower()

    # Validate file type
    if extension not in ALLOWED_EXTENSIONS:
        return render_template("error.html",
                                error="Unsupported File Type",
                                message="Please upload a .pptx, .ppt, .pdf, or .docx file.")

    # Save file safely
    filename = str(uuid.uuid4()) + extension
    path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(path)

    # Extract content
    try:
        chunks = extract_text(path, extension)
    except Exception as e:
        return render_template("error.html",
                                error="Error Reading File",
                                message=f"Could not read the uploaded file: {e}")

    # Generate AI explanations
    results = []
    try:
        for chunk in chunks:
            if chunk.strip():
                results.append(explain_slide(chunk))
    except Exception as e:
        error_msg = str(e)
        if "API quota exceeded" in error_msg:
            return render_template("error.html",
                                  error="API Quota Exceeded",
                                  message="You have exceeded your Groq API quota. Please check your usage limits or wait for the quota to reset. You can also add your own API key in a .env file.")
        else:
            return render_template("error.html",
                                  error="Error",
                                  message=error_msg)

    # Save to history
    entry_id = save_history_entry(original_name, results)

    return redirect(url_for('history_detail', entry_id=entry_id))


# --------------------
# Run App
# --------------------
if __name__ == "__main__":
    app.run(debug=True)
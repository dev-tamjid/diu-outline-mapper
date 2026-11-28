import json
import re
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request
from google import genai
from pypdf import PdfReader

load_dotenv()  # Loads GEMINI_API_KEY from .env
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024  # Cap uploads at 5 MB
client = genai.Client()

# Backup models in case one returns a 503 (busy server)
MODELS = ["gemini-3.5-flash-lite", "gemini-3.6-flash", "gemini-3.8-flash"]


def call_gemini(prompt):
    """Tries each model in order until one succeeds."""
    last_error = None
    for model_name in MODELS:
        try:
            response = client.models.generate_content(
                model=model_name,
                contents=prompt,
            )
            if response.text:
                return response.text.strip()
        except Exception as e:
            last_error = e
            continue
    raise RuntimeError(f"All AI models failed: {last_error}")


def parse_topic_list(raw_text):
    """Safely extracts a JSON list of strings even if the AI adds extra text."""
    cleaned = re.sub(r"```(?:json)?", "", raw_text).replace("```", "").strip()
    start = cleaned.find("[")
    end = cleaned.rfind("]")
    if start == -1 or end == -1:
        raise ValueError("AI did not return a valid list.")

    items = json.loads(cleaned[start : end + 1])

    seen = set()
    topics = []
    for item in items:
        topic = str(item).strip()
        if topic and topic.lower() not in seen:
            seen.add(topic.lower())
            topics.append(topic)
    return topics


def extract_docx_text(file_stream):
    """Reads paragraphs AND table cells in exact document order."""
    doc = Document(file_stream)
    lines = []

    for block in doc.iter_inner_content():
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if text:
                lines.append(text)
        elif isinstance(block, Table):
            for row in block.rows:
                seen_cells = set()
                row_texts = []
                for cell in row.cells:
                    if cell._tc in seen_cells:
                        continue
                    seen_cells.add(cell._tc)
                    cell_text = " ".join(cell.text.split())
                    if cell_text:
                        row_texts.append(cell_text)
                if row_texts:
                    lines.append(" | ".join(row_texts))

    return "\n".join(lines)


def extract_pdf_text(file_stream):
    """Extracts readable text from every page of a PDF file."""
    reader = PdfReader(file_stream)
    if reader.is_encrypted:
        raise ValueError("PDF is password-protected.")

    pages = []
    for page in reader.pages:
        text = (page.extract_text() or "").strip()
        if text:
            pages.append(text)
    return "\n".join(pages)


@app.errorhandler(413)
def file_too_large(_e):
    return jsonify({"error": "File is too large. Please upload a file smaller than 5 MB."}), 413


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/topics", methods=["POST"])
def get_topics():
    uploaded_file = request.files.get("file")
    pasted_text = (request.form.get("text") or "").strip()

    if uploaded_file and uploaded_file.filename:
        filename = uploaded_file.filename.lower()
        if filename.endswith(".doc"):
            return jsonify({
                "error": "Old .doc files are not supported. Please save it as .docx or copy and paste the text."
            }), 400
        elif filename.endswith(".docx"):
            try:
                outline_text = extract_docx_text(uploaded_file.stream).strip()
            except Exception:
                return jsonify({
                    "error": "Could not read that .docx file. Make sure it isn't corrupted or password-protected."
                }), 400
        elif filename.endswith(".pdf"):
            try:
                outline_text = extract_pdf_text(uploaded_file.stream).strip()
            except Exception:
                return jsonify({
                    "error": "Could not read that .pdf file. Make sure it isn't corrupted or password-protected."
                }), 400
            if len(outline_text) < 30:
                return jsonify({
                    "error": "This PDF looks like a scanned image with no selectable text. Please upload a .docx or paste the outline text."
                }), 400
        else:
            return jsonify({
                "error": "Only .docx and .pdf files (or pasted text) are supported."
            }), 400
    else:
        outline_text = pasted_text

    if len(outline_text) < 30:
        return jsonify({
            "error": "Not enough readable text found. Please upload a valid outline or paste the text directly."
        }), 400

    prompt = f"""
You are helping a university student understand a messy course outline.
Extract a clean, short list of the main academic TOPICS taught in this course.

Rules:
- Return ONLY a JSON array of short topic names (strings), like ["Topic 1", "Topic 2"].
- IGNORE administrative details (course code, semester, instructor, office hours, grading, attendance, books).
- IGNORE exam/quiz markers like "Class Test - 1", "Midterm", "Final Exam", or "Week 1".
- Merge or remove duplicate topics (some outlines repeat the same list twice).
- Keep each topic short and clear (3 to 8 words). Aim for 6 to 18 topics total.

Course Outline:
{outline_text[:15000]}
"""
    try:
        raw_reply = call_gemini(prompt)
        topics = parse_topic_list(raw_reply)
        if not topics:
            return jsonify({"error": "No course topics were found in that outline."}), 422
        return jsonify({"topics": topics, "extracted_text": outline_text})
    except Exception:
        return jsonify({"error": "Could not extract topics right now. Please try again in a moment."}), 503


@app.route("/explain", methods=["POST"])
def explain_topic():
    data = request.get_json(silent=True) or {}
    topic = (data.get("topic") or "").strip()
    outline_text = (data.get("text") or "").strip()

    if not topic:
        return jsonify({"error": "No topic provided."}), 400

    prompt = f"""
Explain the university course topic "{topic}" in 2 to 3 short, plain-English sentences for a beginner student.
Base your explanation on how it appears in this course outline when possible. Do not use markdown formatting or bullet points.

Course Outline Context:
{outline_text[:10000]}
"""
    try:
        explanation = call_gemini(prompt)
        return jsonify({"explanation": explanation})
    except Exception:
        return jsonify({"error": "Could not load explanation right now. Click again to retry."}), 503


if __name__ == "__main__":
    app.run(debug=True)
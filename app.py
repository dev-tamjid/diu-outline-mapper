import json
import os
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

# Generic single words ignored during keyword matching so unrelated chapters don't false-match
STOP_WORDS = {
    "and", "or", "the", "of", "in", "to", "for", "with", "on", "a", "an",
    "software", "computer", "system", "systems", "model", "models",
    "method", "methods", "concept", "concepts", "introduction",
    "fundamentals", "basic", "basics", "types", "analysis", "engineering",
    "applications", "techniques", "principles", "problem", "solving",
    "life", "cycle", "management", "design", "development", "function",
    "functions", "motion", "light", "wave", "waves", "energy", "force",
    "forces", "velocity", "acceleration", "power", "work", "time",
    "distance", "height", "angle", "graph", "optics", "physics",
    "calculus", "programming", "testing", "security", "network", "data",
    "project", "process", "quality", "rate", "equation", "equations",
}


def load_questions():
    """Loads curated DIU past exam questions from questions.json once at startup."""
    path = os.path.join(os.path.dirname(__file__), "questions.json")
    if not os.path.exists(path):
        return {}
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


QUESTIONS_DB = load_questions()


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


def normalize_code(code):
    """Turns 'SE 113' or 'se-113' into 'SE113'."""
    return re.sub(r"[^A-Z0-9]", "", (code or "").upper())


def detect_course_code(ai_code, outline_text):
    """Uses Gemini's course code, or scans the outline for any code in questions.json."""
    clean = normalize_code(ai_code)
    if clean in QUESTIONS_DB:
        return clean

    compact_text = re.sub(r"[\s\-]+", "", outline_text[:4000].upper())
    for known_code in QUESTIONS_DB:
        if known_code in compact_text:
            return known_code

    return clean


def parse_outline_data(raw_text):
    """Safely extracts course info + topic list from Gemini's JSON object reply."""
    cleaned = re.sub(r"```(?:json)?", "", raw_text).replace("```", "").strip()
    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start == -1 or end == -1:
        raise ValueError("AI did not return a valid JSON object.")

    parsed = json.loads(cleaned[start : end + 1])

    raw_topics = parsed.get("topics") or []
    seen = set()
    topics = []
    for item in raw_topics:
        if isinstance(item, dict):
            name = str(item.get("name") or "").strip()
            tags = [str(t).strip().lower() for t in (item.get("tags") or []) if str(t).strip()]
        else:
            name = str(item).strip()
            tags = []

        if name and name.lower() not in seen:
            seen.add(name.lower())
            topics.append({"name": name, "tags": tags})

    return {
        "course_code": str(parsed.get("course_code") or "").strip(),
        "course_title": str(parsed.get("course_title") or "").strip(),
        "course_summary": str(parsed.get("course_summary") or "").strip(),
        "topics": topics,
    }


def meaningful_words(text):
    """Splits text into lowercase words, removing short/generic filler words."""
    words = re.findall(r"[a-z0-9]+", text.lower())
    result = set()
    for w in words:
        if len(w) < 3 or w in STOP_WORDS:
            continue
        # Basic plural trim: 'derivatives' -> 'derivative'
        if w.endswith("s") and len(w) > 4:
            w = w[:-1]
        result.add(w)
    return result


def find_matching_questions(course_code, topic_name, topic_tags):
    """Finds past exam questions from questions.json that match a course topic."""
    course = QUESTIONS_DB.get(course_code)
    if not course:
        return []

    search_text = " ".join([topic_name] + topic_tags).lower()
    topic_words = meaningful_words(search_text)

    matches = []
    for q in course.get("questions", []):
        keywords = [kw.lower().strip() for kw in q.get("keywords", []) if kw.strip()]
        matched = False

        for kw in keywords:
            kw_words = meaningful_words(kw)
            if not kw_words:
                continue

            # Exact phrase match (only if keyword is multi-word or not a generic stop word)
            if (" " in kw or kw not in STOP_WORDS) and re.search(r"\b" + re.escape(kw) + r"\b", search_text):
                matched = True
                break

            # All meaningful words in this keyword appear in the topic/tags
            if len(kw_words) >= 2 and kw_words.issubset(topic_words):
                matched = True
                break

        if matched:
            matches.append({
                "batch": q.get("batch", ""),
                "exam": q.get("exam", ""),
                "q_no": q.get("q_no", ""),
                "marks": q.get("marks", ""),
                "question": q.get("question", ""),
            })

    # Show newest batch first, Midterm before Final
    matches.sort(key=lambda item: (item["batch"], item["exam"] == "Midterm"), reverse=True)
    return matches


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
    covered_courses = [
        {
            "code": code,
            "title": info.get("course_title", ""),
            "count": len(info.get("questions", [])),
        }
        for code, info in QUESTIONS_DB.items()
    ]
    return render_template("index.html", covered_courses=covered_courses)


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
Extract the course info AND a clean list of the main academic TOPICS taught in this course.

Return ONLY a valid JSON object matching this exact format (no extra text):
{{
  "course_code": "SE113",
  "course_title": "Introduction to Software Engineering",
  "course_summary": "A 1 to 2 sentence plain-English overview of what this course teaches.",
  "topics": [
    {{"name": "Software Process Models", "tags": ["sdlc", "waterfall", "v-model", "spiral"]}},
    {{"name": "Software Testing Techniques", "tags": ["white-box testing", "black-box testing", "bva", "cyclomatic complexity"]}}
  ]
}}

Rules:
- Put empty string "" for course_code or course_title if not found in the outline.
- IGNORE administrative details (semester dates, instructor, office hours, grading, attendance, books) in the topics list.
- IGNORE exam/quiz markers like "Class Test - 1", "Midterm", "Final Exam", or "Week 1".
- Merge or remove duplicate topics (some outlines repeat the same list twice).
- Keep each topic "name" short and clear (3 to 8 words). Aim for 6 to 18 topics total.
- Give each topic 2 to 5 lowercase "tags" (specific sub-topics, methods, formulas, or abbreviations mentioned in the outline for that topic).

Course Outline:
{outline_text[:15000]}
"""
    try:
        raw_reply = call_gemini(prompt)
        parsed = parse_outline_data(raw_reply)
        if not parsed["topics"]:
            return jsonify({"error": "No course topics were found in that outline."}), 422

        course_code = detect_course_code(parsed["course_code"], outline_text)
        db_course = QUESTIONS_DB.get(course_code)

        course_title = parsed["course_title"] or (db_course.get("course_title", "") if db_course else "")
        enriched_topics = []
        exam_topic_count = 0

        for item in parsed["topics"]:
            matched_qs = find_matching_questions(course_code, item["name"], item["tags"])
            if matched_qs:
                exam_topic_count += 1
            enriched_topics.append({
                "name": item["name"],
                "past_questions": matched_qs,
            })

        course_info = {
            "code": course_code or "Course",
            "title": course_title or "Course Outline",
            "summary": parsed["course_summary"],
            "has_past_questions": db_course is not None,
            "exam_topic_count": exam_topic_count,
            "total_topics": len(enriched_topics),
            "department": db_course.get("department", "") if db_course else "",
        }

        return jsonify({
            "course": course_info,
            "topics": enriched_topics,
            "extracted_text": outline_text,
        })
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
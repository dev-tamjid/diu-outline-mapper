import json
import re
from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request
from google import genai

load_dotenv()  # Loads GEMINI_API_KEY from .env
app = Flask(__name__)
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
    # Remove markdown code fences like ```json ... ``` if present
    cleaned = re.sub(r"```(?:json)?", "", raw_text).replace("```", "").strip()
    start = cleaned.find("[")
    end = cleaned.rfind("]")
    if start == -1 or end == -1:
        raise ValueError("AI did not return a valid list.")

    items = json.loads(cleaned[start : end + 1])

    # Keep only non-empty text items and remove duplicates
    seen = set()
    topics = []
    for item in items:
        topic = str(item).strip()
        if topic and topic.lower() not in seen:
            seen.add(topic.lower())
            topics.append(topic)
    return topics


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/topics", methods=["POST"])
def get_topics():
    data = request.get_json(silent=True) or {}
    outline_text = (data.get("text") or "").strip()

    if len(outline_text) < 30:
        return jsonify({"error": "Please paste a course outline (at least a few lines of text)."}), 400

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
            return jsonify({"error": "No course topics were found in that text."}), 422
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
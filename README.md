# DIU Outline Mapper

Turn messy university course outlines into a clean, single-screen interactive topic map—with plain-English explanations and matching past DIU exam questions.

Built solo for **Devthon** under the **Smallest Possible Product (SPP)** theme.

---

## Theme Compliance: Smallest Possible Product (SPP)

- **One primary feature:** Turn a raw course outline into a scannable, clickable topic checklist.
- **One screen:** Upload/paste input, course summary, topic list, exam-topic filter, explanations, and past questions all live on a single page (`/`).
- **Zero bloat:** No login walls, no multi-page navigation, no databases, and no unrelated study widgets.

---

## Problem & Approach

DIU course outlines often arrive as cluttered `.docx` tables or multi-page `.pdf` files packed with schedules, grading policies, and repeated objectives—making it hard for students to quickly see *what* they actually need to study and *which* topics show up in exams.

**How DIU Outline Mapper solves it:**
1. **Extract cleanly:** Reads `.docx` (both paragraphs and weekly tables in order via `python-docx`), `.pdf` (`pypdf`), or pasted text—supporting drag-and-drop.
2. **Map topics with AI:** Sends the outline text to Google Gemini (`google-genai`) to extract the course code, course title, a 1–2 line summary, and 6–18 clean academic topics with sub-topic tags.
3. **Highlight exam-tested topics:** Matches extracted topics against a curated `questions.json` dataset of **165 past DIU Software Engineering (`SWE`) Midterm & Final questions** (batches `252`–`263`) across:
   - **`SE113`** — Introduction to Software Engineering (40 questions)
   - **`SE111`** — Computer Fundamentals (25 questions)
   - **`MAT101`** — Mathematics I (61 questions)
   - **`PHY101`** — Physics-I (39 questions)
4. **Explain & render math on demand:** Clicking any topic loads a 2–3 sentence beginner-friendly explanation and renders equations cleanly using **KaTeX**.

*(Note: Topic mapping and AI explanations work for **any** course outline. Curated past exam question lookup currently covers the four SWE courses listed above.)*

---

## Tech Stack & Third-Party Resources

- **Backend:** Python 3, Flask, `python-dotenv`
- **Document Parsing:** `python-docx`, `pypdf`
- **AI SDK / API:** `google-genai` (Google Gemini API — `gemini-3.5-flash-lite` with automatic fallback to `gemini-3.6-flash` and `gemini-3.8-flash`)
- **Frontend:** Vanilla HTML, CSS, JavaScript (dark-first theme with light mode toggle)
- **Math Rendering:** [KaTeX](https://katex.org/) (via jsDelivr CDN)

---

## AI Tools & External Resource Disclosure

In accordance with hackathon rules:
- **Google Gemini API (`google-genai`)** is used at runtime to summarize course outlines, extract topic lists, and generate short topic explanations.
- **AI coding assistants** were used during development to help draft, structure, and troubleshoot code in `app.py`, `templates/index.html`, and formatting `questions.json`.
- All integration, testing with real DIU course outlines and exam papers, UI decisions, and curation/verification of the 165 past exam questions were performed by the author (`@dev-tamjid`).

---

## Local Setup & Run Instructions

1. **Clone the repository:**
   ```bash
   git clone https://github.com/dev-tamjid/diu-outline-mapper.git
   cd diu-outline-mapper
   ```

2. **Create and activate a virtual environment:**
   ```bash
   python -m venv .venv
   # Bash / Zsh:
   source .venv/bin/activate
   # Fish:
   source .venv/bin/activate.fish
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Configure your Gemini API key:**
   Copy `.env.example` to `.env` and add your Google AI Studio API key:
   ```bash
   cp .env.example .env
   ```
   Edit `.env`:
   ```env
   GEMINI_API_KEY=your_api_key_here
   ```

5. **Run the app:**
   ```bash
   python app.py
   ```
   Open **`http://127.0.0.1:5000`** in your browser.
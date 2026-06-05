import os
import json
import tempfile
from flask import Flask, request, jsonify, send_file, render_template
import anthropic
from pptx import Presentation
import generator

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50MB upload limit

client = anthropic.Anthropic(api_key=os.environ.get("ANTHROPIC_API_KEY"))


def extract_text_from_pptx(file_bytes):
    """Extract all text from a PPTX file, grouped by slide."""
    prs = Presentation(file_bytes)
    slides_text = []
    for i, slide in enumerate(prs.slides):
        texts = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text_frame.text.strip()
                if text:
                    texts.append(text)
        if texts:
            slides_text.append(f"[Folie {i+1}]\n" + "\n".join(texts))
    return "\n\n".join(slides_text)


def structure_content_with_claude(raw_input, chapter_titles, source_pptx_text=None):
    """
    Ask Claude to format raw content into structured chapters with bullet points.
    Returns list of { title, bullets } dicts.
    """
    context = ""
    if source_pptx_text:
        context = f"\n\nHier ist der Inhalt der Quell-Präsentation:\n\n{source_pptx_text}"

    user_content = raw_input or "(Kein zusätzlicher Inhalt angegeben)"

    chapters_list = "\n".join(f"{i+1}. {t}" for i, t in enumerate(chapter_titles))

    prompt = f"""Du hilfst bei der Erstellung einer professionellen österreichischen Immobilien-Consulting-Präsentation.

Die Präsentation hat folgende Kapitel:
{chapters_list}

Zusätzliche Inhaltsangaben vom Nutzer:
{user_content}{context}

Erstelle für jedes Kapitel 4–8 prägnante Stichpunkte auf Deutsch.
Jeder Stichpunkt soll eine vollständige, aber kurze Aussage sein (max. 15 Wörter).
Fachbegriffe aus dem WGG, WEG, ABGB etc. dürfen verwendet werden.

Antworte NUR mit einem JSON-Array, keine Erklärungen:
[
  {{"title": "Kapitelname", "bullets": ["Punkt 1", "Punkt 2", ...]}},
  ...
]"""

    message = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=4096,
        messages=[{"role": "user", "content": prompt}],
    )

    text = message.content[0].text.strip()
    # Strip markdown code fences if present
    if text.startswith("```"):
        text = text.split("```")[1]
        if text.startswith("json"):
            text = text[4:]
    text = text.strip()

    chapters = json.loads(text)
    return chapters


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/generate", methods=["POST"])
def generate_presentation():
    title = request.form.get("title", "").strip()
    author = request.form.get("author", "Susanne Bock").strip()
    date = request.form.get("date", "").strip()
    chapter_titles_raw = request.form.get("chapters", "").strip()
    extra_content = request.form.get("content", "").strip()
    mode = request.form.get("mode", "manual")  # "manual" or "ai"

    if not title:
        return jsonify({"error": "Titel fehlt"}), 400

    chapter_titles = [c.strip() for c in chapter_titles_raw.split("\n") if c.strip()]
    if not chapter_titles:
        return jsonify({"error": "Mindestens ein Kapitel erforderlich"}), 400

    # Handle source PPTX upload
    source_pptx_text = None
    if "source_pptx" in request.files:
        f = request.files["source_pptx"]
        if f and f.filename:
            import io
            source_pptx_text = extract_text_from_pptx(io.BytesIO(f.read()))

    if mode == "ai":
        # Let Claude generate bullets from context
        try:
            chapters = structure_content_with_claude(
                extra_content, chapter_titles, source_pptx_text
            )
            # Ensure titles match what user entered
            for i, title_ch in enumerate(chapter_titles):
                if i < len(chapters):
                    chapters[i]["title"] = title_ch
                else:
                    chapters.append({"title": title_ch, "bullets": []})
        except Exception as e:
            return jsonify({"error": f"Claude-Fehler: {str(e)}"}), 500
    else:
        # Manual mode: use bullet content provided per chapter
        chapters = []
        for i, ch_title in enumerate(chapter_titles):
            bullets_raw = request.form.get(f"bullets_{i}", "").strip()
            bullets = [b.strip() for b in bullets_raw.split("\n") if b.strip()]
            chapters.append({"title": ch_title, "bullets": bullets})

    try:
        pptx_bytes = generator.generate(title, author, date, chapters)
    except Exception as e:
        return jsonify({"error": f"PPTX-Fehler: {str(e)}"}), 500

    import io
    buf = io.BytesIO(pptx_bytes)
    safe_title = "".join(c for c in title if c.isalnum() or c in " _-")[:50]
    filename = f"{safe_title}.pptx"

    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)

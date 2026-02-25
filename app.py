"""
PPT Builder — Flask Application
Serves the frontend and provides API endpoints for AI-powered presentation generation.
"""

import os
import traceback
from flask import Flask, request, jsonify, send_from_directory, send_file
from flask_cors import CORS
from dotenv import load_dotenv

load_dotenv()

from ai_service import generate_slides
from ppt_engine import generate_pptx

app = Flask(__name__, static_folder="static", static_url_path="")
CORS(app)

PORT = int(os.getenv("PORT", 3000))


# ── Static Frontend ──
@app.route("/")
def index():
    return send_from_directory(app.static_folder, "index.html")


# ── API: Generate Slides ──
@app.route("/api/generate", methods=["POST"])
def api_generate():
    """Accept topic + mode, call Groq AI, return slide JSON for preview."""
    try:
        data = request.get_json()
        topic = data.get("topic", "").strip()
        mode = data.get("mode", "academic").strip()

        if not topic:
            return jsonify({"error": "Topic is required"}), 400

        print(f"📊 Generating presentation: \"{topic}\" [{mode}]")
        result = generate_slides(topic, mode)
        print(f"✅ Generated {len(result.get('slides', []))} slides for \"{topic}\"")

        return jsonify(result)

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


# ── API: Export PPTX ──
@app.route("/api/export", methods=["POST"])
def api_export():
    """Accept slide JSON, generate .pptx with python-pptx, return file download."""
    try:
        data = request.get_json()

        if not data or "slides" not in data:
            return jsonify({"error": "Slide data is required"}), 400

        print(f"📦 Exporting PPTX: \"{data.get('title', 'Presentation')}\"")
        buf = generate_pptx(data)

        filename = data.get("title", "Presentation").replace(" ", "_")[:50] + ".pptx"

        return send_file(
            buf,
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            as_attachment=True,
            download_name=filename,
        )

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


if __name__ == "__main__":
    print(f"🚀 PPT Builder running at http://localhost:{PORT}")
    app.run(host="0.0.0.0", port=PORT, debug=True)

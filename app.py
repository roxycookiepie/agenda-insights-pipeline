# app.py

import os
import threading
from flask import Flask, jsonify, request
from pipeline import step1_agendaScraper, step2_parseAgendas, step3_downloadMCs, step4_parseMCs

app = Flask(__name__)

PIPELINE_API_KEY = os.getenv("PIPELINE_API_KEY")

def _check_api_key():
    """Returns an error response if the API key is missing or wrong, else None."""
    if not PIPELINE_API_KEY:
        return None  # Key not configured — open access (dev mode)
    provided = request.headers.get("X-API-Key") or request.args.get("api_key")
    if provided != PIPELINE_API_KEY:
        return jsonify({"status": "error", "error": "Unauthorized"}), 401
    return None

@app.route("/")
def index():
    return jsonify({"status": "ok", "message": "Agenda processing pipeline is online"})

@app.route("/step1_agendaScraper", methods=["POST"])
def run_step_1():
    try:
        step1_agendaScraper.run()
        return jsonify({"status": "success", "step": "scrape_and_upload_agendas"})
    except Exception as e:
        return jsonify({"status": "error", "step": "scrape_and_upload_agendas", "error": str(e)}), 500

@app.route("/step2_parseAgendas", methods=["POST"])
def run_step_2():
    try:
        step2_parseAgendas.run()
        return jsonify({"status": "success", "step": "parse_agendas"})
    except Exception as e:
        return jsonify({"status": "error", "step": "parse_agendas", "error": str(e)}), 500

@app.route("/step3_downloadMCs", methods=["POST"])
def run_step_3():
    try:
        step3_downloadMCs.run()
        return jsonify({"status": "success", "step": "attach_mc_files"})
    except Exception as e:
        return jsonify({"status": "error", "step": "attach_mc_files", "error": str(e)}), 500

@app.route("/step4_parseMCs", methods=["POST"])
def run_step_4():
    try:
        step4_parseMCs.run()
        return jsonify({"status": "success", "step": "extract_to_database"})
    except Exception as e:
        return jsonify({"status": "error", "step": "extract_to_database", "error": str(e)}), 500

def _run_pipeline_background():
    steps = [
        ("step1_agendaScraper", step1_agendaScraper.run),
        ("step2_parseAgendas",  step2_parseAgendas.run),
        ("step3_downloadMCs",   step3_downloadMCs.run),
        ("step4_parseMCs",      step4_parseMCs.run),
    ]
    for name, fn in steps:
        try:
            print(f"[pipeline] Running: {name}", flush=True)
            fn()
            print(f"[pipeline] Completed: {name}", flush=True)
        except Exception as e:
            print(f"[pipeline] ERROR in {name}: {e}", flush=True)
            break

@app.route("/run_pipeline", methods=["POST"])
def run_pipeline():
    auth_error = _check_api_key()
    if auth_error:
        return auth_error
    thread = threading.Thread(target=_run_pipeline_background, daemon=True)
    thread.start()
    return jsonify({"status": "started", "message": "Pipeline is running in the background"}), 200

if __name__ == "__main__":
    app.run(debug=True)

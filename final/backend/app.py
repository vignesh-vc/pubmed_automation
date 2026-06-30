from flask import Flask, request, send_file, jsonify, send_from_directory
from flask_cors import CORS
import os
import tempfile
from datetime import datetime
from pubmed_pdf_downloader import process_excel
import logging
import webbrowser
import threading

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
BUILD_DIR = os.path.join(BASE_DIR, "react_build")

app = Flask(__name__, static_folder=BUILD_DIR, static_url_path="")
CORS(app)

# Setup logging
logging.basicConfig(level=logging.DEBUG)

# Permanent processed files folder
PROCESSED_FOLDER = os.path.join(BASE_DIR, "processed_files")
os.makedirs(PROCESSED_FOLDER, exist_ok=True)

# =========================
# EXISTING API (UNCHANGED)
# =========================
@app.route("/upload", methods=["POST"])
def upload_and_process():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['file']

    if file.filename == '':
        return jsonify({'error': 'Empty filename'}), 400

    try:
        temp_input_path = os.path.join(tempfile.gettempdir(), 'Pubs.xlsx')
        file.save(temp_input_path)

        timestamp = datetime.now().strftime('%Y%m%d%H%M%S')
        output_filename = f'Pubs_Updated_{timestamp}.xlsx'
        output_path = os.path.join(PROCESSED_FOLDER, output_filename)

        process_excel(temp_input_path, output_path)

        return send_file(
            output_path,
            as_attachment=True,
            download_name='Pubs_Updated.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        logging.error(str(e))
        return jsonify({'error': str(e)}), 500


# =========================
# REACT FRONTEND SERVE
# =========================
@app.route("/", defaults={"path": ""})
@app.route("/<path:path>")
def serve_react(path):
    if path != "" and os.path.exists(os.path.join(BUILD_DIR, path)):
        return send_from_directory(BUILD_DIR, path)
    return send_from_directory(BUILD_DIR, "index.html")


# =========================
# AUTO OPEN BROWSER
# =========================
def open_browser():
    webbrowser.open("http://127.0.0.1:5000")


if __name__ == "__main__":
    threading.Timer(1.5, open_browser).start()
    app.run(host="127.0.0.1", port=5000)

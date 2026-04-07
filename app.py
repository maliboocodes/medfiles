import os
import json
import tempfile
from pathlib import Path
from flask import Flask, render_template, request, jsonify, send_file, session
import pdf_manager

app = Flask(__name__)
app.secret_key = os.urandom(24)

# In-memory file state (keyed by session scan_id)
_state: dict[str, list[dict]] = {}


def _get_files() -> list[dict]:
    scan_id = session.get("scan_id")
    if scan_id:
        return _state.get(scan_id, [])
    return []


def _set_files(files: list[dict]) -> None:
    scan_id = session.get("scan_id")
    if not scan_id:
        scan_id = os.urandom(8).hex()
        session["scan_id"] = scan_id
    _state[scan_id] = files


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/scan", methods=["POST"])
def scan():
    data = request.json
    directory = data.get("directory", "").strip()
    if not directory or not Path(directory).is_dir():
        return jsonify({"error": f"Directory not found: {directory}"}), 400

    files = pdf_manager.scan_directory(directory)
    files = pdf_manager.find_duplicates(files)
    _set_files(files)
    return jsonify({"files": files, "count": len(files)})


@app.route("/api/files", methods=["GET"])
def get_files():
    return jsonify({"files": _get_files()})


@app.route("/api/duplicates/delete", methods=["POST"])
def delete_duplicates():
    files = _get_files()
    if not files:
        return jsonify({"error": "No files loaded. Scan a directory first."}), 400
    files, deleted = pdf_manager.delete_duplicates(files)
    _set_files(files)
    return jsonify({"deleted": deleted, "remaining": len(files), "files": files})


@app.route("/api/group/assign", methods=["POST"])
def assign_group():
    data = request.json
    file_paths = data.get("paths", [])
    group_name = data.get("group", "").strip()
    if not group_name:
        return jsonify({"error": "Group name is required"}), 400
    files = _get_files()
    files = pdf_manager.assign_group(files, file_paths, group_name)
    _set_files(files)
    return jsonify({"files": files})


@app.route("/api/group/auto", methods=["POST"])
def auto_group():
    files = _get_files()
    if not files:
        return jsonify({"error": "No files loaded. Scan a directory first."}), 400
    files = pdf_manager.auto_group_by_prefix(files)
    _set_files(files)
    return jsonify({"files": files})


@app.route("/api/group/clear", methods=["POST"])
def clear_groups():
    data = request.json or {}
    file_paths = data.get("paths", [])
    files = _get_files()
    path_set = set(file_paths) if file_paths else None
    for f in files:
        if path_set is None or f["path"] in path_set:
            f["group"] = ""
    _set_files(files)
    return jsonify({"files": files})


@app.route("/api/rename", methods=["POST"])
def rename():
    data = request.json
    file_paths = data.get("paths", [])
    pattern = data.get("pattern", "{name}").strip()
    if not pattern:
        return jsonify({"error": "Pattern is required"}), 400
    files = _get_files()
    files, results = pdf_manager.rename_files(files, file_paths, pattern)
    _set_files(files)
    return jsonify({"results": results, "files": files})


@app.route("/api/export", methods=["POST"])
def export():
    data = request.json or {}
    files = _get_files()
    if not files:
        return jsonify({"error": "No files loaded. Scan a directory first."}), 400

    output_dir = data.get("output_dir", tempfile.gettempdir())
    output_path = str(Path(output_dir) / "pdf_inventory.xlsx")
    pdf_manager.export_to_spreadsheet(files, output_path)
    return send_file(output_path, as_attachment=True, download_name="pdf_inventory.xlsx")


if __name__ == "__main__":
    app.run(debug=True, port=5000)

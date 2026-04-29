import os
import io
import zipfile
import openpyxl
from flask import Flask, render_template, request, jsonify, send_file

app = Flask(__name__)

SUBFOLDERS = [
    "E1_Quotation",
    "E2_Source-Data",
    "E3_Outsource",
    "E4_Feedback",
    "E5_To_DTP",
    "E6_Translation",
    "E7_Others",
    "E8_Finish",
]


@app.route("/")
def index():
    default_path = os.path.join(os.path.expanduser("~"), "Desktop", "Projects")
    return render_template("index.html", default_path=default_path)


@app.route("/create", methods=["POST"])
def create():
    data = request.get_json()
    base_dir = (data.get("base_dir") or "").strip()
    projects = data.get("projects", [])

    if not base_dir:
        return jsonify({"error": "Please enter a save location."}), 400
    if not projects:
        return jsonify({"error": "No projects provided."}), 400

    try:
        os.makedirs(base_dir, exist_ok=True)
    except Exception as e:
        return jsonify({"error": f"Cannot access folder: {e}"}), 400

    results = []
    for p in projects:
        number = (p.get("number") or "").strip()
        name   = (p.get("name")   or "").strip()

        if not number or not name:
            results.append({"status": "skip", "folder": f"{number}_{name}", "reason": "Missing number or name"})
            continue

        folder_name  = f"{number}_{name}"
        project_path = os.path.join(base_dir, folder_name)

        if os.path.exists(project_path):
            results.append({"status": "exists", "folder": folder_name})
            continue

        try:
            os.makedirs(project_path)
            for sub in SUBFOLDERS:
                os.makedirs(os.path.join(project_path, sub))
            results.append({"status": "created", "folder": folder_name})
        except Exception as e:
            results.append({"status": "error", "folder": folder_name, "reason": str(e)})

    return jsonify({"results": results, "base_dir": base_dir})


@app.route("/download-zip", methods=["POST"])
def download_zip():
    """Generate a ZIP file containing the full folder structure for all projects."""
    data = request.get_json()
    projects = data.get("projects", [])

    if not projects:
        return jsonify({"error": "No projects provided."}), 400

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in projects:
            number = (p.get("number") or "").strip()
            name   = (p.get("name")   or "").strip()
            if not number or not name:
                continue
            folder_name = f"{number}_{name}"
            for sub in SUBFOLDERS:
                # ZIP needs at least one file per folder; add an invisible placeholder
                zf.writestr(f"{folder_name}/{sub}/.keep", "")

    buf.seek(0)
    zip_name = "Projects.zip" if len(projects) > 1 else f"{projects[0].get('number','')}_{projects[0].get('name','')}.zip"
    return send_file(buf, mimetype="application/zip",
                     as_attachment=True, download_name=zip_name)


@app.route("/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded."}), 400

    f = request.files["file"]
    if not f.filename.endswith((".xlsx", ".xlsm", ".xls")):
        return jsonify({"error": "Please upload an Excel file (.xlsx or .xls)."}), 400

    try:
        wb = openpyxl.load_workbook(f, data_only=True)
        ws = wb.active
        rows = [[str(c) if c is not None else "" for c in row]
                for row in ws.iter_rows(values_only=True)]

        if not rows:
            return jsonify({"error": "The Excel file is empty."}), 400

        headers = rows[0]
        preview = rows[1:6]
        return jsonify({"headers": headers, "preview": preview, "total": len(rows) - 1})

    except Exception as e:
        return jsonify({"error": f"Could not read file: {e}"}), 400


@app.route("/import", methods=["POST"])
def import_excel():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded."}), 400

    f = request.files["file"]
    num_col     = request.form.get("num_col",  type=int)
    name_col    = request.form.get("name_col", type=int)
    skip_header = request.form.get("skip_header", "true") == "true"

    try:
        wb = openpyxl.load_workbook(f, data_only=True)
        ws = wb.active
        projects = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if skip_header and i == 0:
                continue
            num  = str(row[num_col]).strip()  if num_col  < len(row) and row[num_col]  is not None else ""
            name = str(row[name_col]).strip() if name_col < len(row) and row[name_col] is not None else ""
            if num or name:
                projects.append({"number": num, "name": name})
        return jsonify({"projects": projects})

    except Exception as e:
        return jsonify({"error": f"Could not read file: {e}"}), 400

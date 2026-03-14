#!/usr/bin/env python3

from __future__ import annotations

import os
import re
import tempfile
import uuid
from pathlib import Path

from flask import Flask, Response, render_template_string, request, send_file
from werkzeug.utils import secure_filename

from excel_team_converter import FormatError, convert_excel


ALLOWED_EXTENSIONS = {".xlsx"}
WORK_DIR = Path(tempfile.mkdtemp(prefix="excel_team_webui_"))


HTML_TEMPLATE = """
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Excel Team Converter</title>
  <style>
    body { font-family: Arial, sans-serif; margin: 0; background: #f5f7fb; color: #1f2937; }
    .wrap { max-width: 760px; margin: 40px auto; background: #fff; border-radius: 12px; padding: 24px; box-shadow: 0 8px 24px rgba(0,0,0,.08); }
    h1 { margin-top: 0; }
    .muted { color: #6b7280; margin-bottom: 20px; }
    label { display: block; margin: 14px 0 6px; font-weight: 600; }
    input[type=file], input[type=text] { width: 100%; padding: 10px; border: 1px solid #d1d5db; border-radius: 8px; box-sizing: border-box; }
    button { margin-top: 16px; padding: 11px 16px; border: none; border-radius: 8px; background: #2563eb; color: #fff; font-weight: 700; cursor: pointer; }
    .error { margin-top: 16px; background: #fef2f2; border: 1px solid #fecaca; color: #991b1b; border-radius: 8px; padding: 12px; }
    .ok { margin-top: 16px; background: #ecfdf5; border: 1px solid #a7f3d0; color: #065f46; border-radius: 8px; padding: 12px; }
    code { background: #f3f4f6; padding: 2px 6px; border-radius: 4px; }
  </style>
</head>
<body>
  <div class="wrap">
    <h1>Excel Team Summary Converter</h1>
    <p class="muted">Upload your workbook, then download the converted team summary file.</p>
    <form method="post" enctype="multipart/form-data">
      <label for="excel_file">Excel file (.xlsx)</label>
      <input id="excel_file" name="excel_file" type="file" accept=".xlsx" required />

      <label for="sheet_pattern">Sheet pattern (regex)</label>
      <input id="sheet_pattern" name="sheet_pattern" type="text" value="{{ sheet_pattern }}" />
      <p class="muted">Default <code>.*</code> converts all sheets. Example: <code>^Q(1[0-6]|[1-9])$</code></p>

            <label for="range_query">Range query (AI include/exclude check)</label>
            <input id="range_query" name="range_query" type="text" value="{{ range_query }}" />
            <p class="muted">AI uses this query to decide whether each page should be included.</p>

            <label for="ai_model">AI model</label>
            <input id="ai_model" name="ai_model" type="text" value="{{ ai_model }}" />

            <label for="use_ai" style="display:flex; align-items:center; gap:8px; font-weight:600; margin-top:12px;">
                <input id="use_ai" name="use_ai" type="checkbox" {% if use_ai %}checked{% endif %} />
                Enable AI-assisted uniformilize phase
            </label>
            <p class="muted">Requires environment variable <code>OPENAI_API_KEY</code>.</p>

      <button type="submit">Convert and Download</button>
    </form>

    {% if error_message %}
    <div class="error">
      <strong>{{ error_title }}</strong><br />
      {% if error_sheet %}sheet: {{ error_sheet }}<br />{% endif %}
      detail: {{ error_message }}
    </div>
    {% endif %}

    {% if success_message %}
    <div class="ok">{{ success_message }}</div>
    {% endif %}
  </div>
</body>
</html>
"""


app = Flask(__name__)


def _render(
    sheet_pattern: str = r".*",
    range_query: str = "",
    use_ai: bool = False,
    ai_model: str = "gpt-4o",
    error_title: str = "",
    error_message: str = "",
    error_sheet: str = "",
    success_message: str = "",
) -> str:
    return render_template_string(
        HTML_TEMPLATE,
        sheet_pattern=sheet_pattern,
        range_query=range_query,
        use_ai=use_ai,
        ai_model=ai_model,
        error_title=error_title,
        error_message=error_message,
        error_sheet=error_sheet,
        success_message=success_message,
    )


def _invalid_extension(name: str) -> bool:
    return Path(name).suffix.lower() not in ALLOWED_EXTENSIONS


@app.route("/", methods=["GET", "POST"])
def index() -> Response | str:
    if request.method == "GET":
        return _render()

    uploaded = request.files.get("excel_file")
    sheet_pattern = request.form.get("sheet_pattern", r".*").strip() or r".*"
    range_query = request.form.get("range_query", "").strip()
    use_ai = request.form.get("use_ai") == "on"
    ai_model = request.form.get("ai_model", "gpt-4o").strip() or "gpt-4o"

    if uploaded is None or uploaded.filename is None or uploaded.filename.strip() == "":
        return _render(
            sheet_pattern=sheet_pattern,
            range_query=range_query,
            use_ai=use_ai,
            ai_model=ai_model,
            error_title="INPUT ERROR",
            error_message="Please choose an Excel file.",
        )

    safe_name = secure_filename(uploaded.filename)
    if _invalid_extension(safe_name):
        return _render(
            sheet_pattern=sheet_pattern,
            range_query=range_query,
            use_ai=use_ai,
            ai_model=ai_model,
            error_title="INPUT ERROR",
            error_message="Only .xlsx files are supported.",
        )

    try:
        re.compile(sheet_pattern)
    except re.error as exc:
        return _render(
            sheet_pattern=sheet_pattern,
            range_query=range_query,
            use_ai=use_ai,
            ai_model=ai_model,
            error_title="INPUT ERROR",
            error_message=f"Invalid regex in sheet pattern: {exc}",
        )

    token = uuid.uuid4().hex
    input_path = WORK_DIR / f"{token}_{safe_name}"
    output_path = WORK_DIR / f"{token}_{Path(safe_name).stem}_team_summary.xlsx"

    uploaded.save(input_path)

    try:
        convert_excel(
            input_path,
            output_path,
            sheet_pattern,
            use_ai=use_ai,
            ai_model=ai_model,
            range_query=range_query,
        )
    except FormatError as exc:
        return _render(
            sheet_pattern=sheet_pattern,
            range_query=range_query,
            use_ai=use_ai,
            ai_model=ai_model,
            error_title="FORMAT ERROR",
            error_message=str(exc),
            error_sheet=exc.sheet_name or "",
        )
    except Exception as exc:  # pragma: no cover
        return _render(
            sheet_pattern=sheet_pattern,
            range_query=range_query,
            use_ai=use_ai,
            ai_model=ai_model,
            error_title="ERROR",
            error_message=str(exc),
        )

    return send_file(
        output_path,
        as_attachment=True,
        download_name=f"{Path(safe_name).stem}_team_summary.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8000"))
    app.run(host="0.0.0.0", port=port, debug=False)

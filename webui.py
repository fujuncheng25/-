#!/usr/bin/env python3

from __future__ import annotations

import os
import re
import tempfile
import uuid
import zipfile
from pathlib import Path

from flask import Flask, Response, render_template_string, request, send_file
from werkzeug.utils import secure_filename

from excel_team_converter import FormatError, convert_excel


ALLOWED_EXTENSIONS = {".xlsx"}
WORK_DIR = Path(tempfile.mkdtemp(prefix="excel_team_webui_"))


def _load_dotenv_if_present(dotenv_path: Path = Path(".env")) -> None:
    if not dotenv_path.exists():
        return

    for raw_line in dotenv_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue

        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if not key:
            continue
        if key not in os.environ:
            os.environ[key] = value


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
                <p class="muted">Upload your workbook, describe your scope in natural language, then download a ZIP with results.</p>
    <form method="post" enctype="multipart/form-data">
      <label for="excel_file">Excel file (.xlsx)</label>
      <input id="excel_file" name="excel_file" type="file" accept=".xlsx" required />

      <label for="sheet_pattern">Sheet pattern (regex)</label>
      <input id="sheet_pattern" name="sheet_pattern" type="text" value="{{ sheet_pattern }}" />
      <p class="muted">Default <code>.*</code> converts all sheets. Example: <code>^Q(1[0-6]|[1-9])$</code></p>

            <label for="task_description">Scope description</label>
            <input id="task_description" name="task_description" type="text" value="{{ task_description }}" placeholder="Example: Please include only qualification matches from Q1 to Q16 and ignore empty pages." />
            <p class="muted">Write one clear sentence describing what should be included.</p>

            <button type="submit">Convert and Download ZIP</button>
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
_load_dotenv_if_present()


def _render(
    sheet_pattern: str = r".*",
    task_description: str = "",
    error_title: str = "",
    error_message: str = "",
    error_sheet: str = "",
    success_message: str = "",
) -> str:
    return render_template_string(
        HTML_TEMPLATE,
        sheet_pattern=sheet_pattern,
        task_description=task_description,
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
    task_description = request.form.get("task_description", "").strip()
    use_ai = True
    ai_model = "gpt-4o"

    if uploaded is None or uploaded.filename is None or uploaded.filename.strip() == "":
        return _render(
            sheet_pattern=sheet_pattern,
            task_description=task_description,
            error_title="INPUT ERROR",
            error_message="Please choose an Excel file.",
        )

    safe_name = secure_filename(uploaded.filename)
    if _invalid_extension(safe_name):
        return _render(
            sheet_pattern=sheet_pattern,
            task_description=task_description,
            error_title="INPUT ERROR",
            error_message="Only .xlsx files are supported.",
        )

    try:
        re.compile(sheet_pattern)
    except re.error as exc:
        return _render(
            sheet_pattern=sheet_pattern,
            task_description=task_description,
            error_title="INPUT ERROR",
            error_message=f"Invalid regex in sheet pattern: {exc}",
        )

    token = uuid.uuid4().hex
    input_path = WORK_DIR / f"{token}_{safe_name}"
    summary_output_path = WORK_DIR / f"{token}_{Path(safe_name).stem}_team_summary.xlsx"
    uniformized_output_path = WORK_DIR / f"{token}_{Path(safe_name).stem}_uniformized.xlsx"
    zip_output_path = WORK_DIR / f"{token}_{Path(safe_name).stem}_outputs.zip"

    uploaded.save(input_path)

    def _run_conversion(smart: bool) -> None:
        convert_excel(
            input_path,
            summary_output_path,
            sheet_pattern,
            use_ai=smart,
            ai_model=ai_model,
            range_query=task_description,
            uniformized_output_path=uniformized_output_path,
        )

    try:
        _run_conversion(smart=use_ai)
    except FormatError as exc:
        recoverable_tokens = [
            "requires credentials",
            "requires the 'openai' package",
            "429",
            "rate limit",
            "timeout",
            "connection",
            "temporarily unavailable",
            "api",
        ]
        detail = str(exc)
        if any(token in detail.lower() for token in recoverable_tokens):
            try:
                _run_conversion(smart=False)
            except FormatError:
                pass
            except Exception:
                pass

        if summary_output_path.exists() and uniformized_output_path.exists():
            with zipfile.ZipFile(zip_output_path, mode="w", compression=zipfile.ZIP_DEFLATED) as bundle:
                bundle.write(summary_output_path, arcname=f"{Path(safe_name).stem}_team_summary.xlsx")
                bundle.write(uniformized_output_path, arcname=f"{Path(safe_name).stem}_uniformized.xlsx")

            return send_file(
                zip_output_path,
                as_attachment=True,
                download_name=f"{Path(safe_name).stem}_outputs.zip",
                mimetype="application/zip",
            )

        return _render(
            sheet_pattern=sheet_pattern,
            task_description=task_description,
            error_title="FORMAT ERROR",
            error_message=detail,
            error_sheet=exc.sheet_name or "",
        )
    except Exception as exc:  # pragma: no cover
        try:
            _run_conversion(smart=False)
        except Exception:
            pass

        if summary_output_path.exists() and uniformized_output_path.exists():
            with zipfile.ZipFile(zip_output_path, mode="w", compression=zipfile.ZIP_DEFLATED) as bundle:
                bundle.write(summary_output_path, arcname=f"{Path(safe_name).stem}_team_summary.xlsx")
                bundle.write(uniformized_output_path, arcname=f"{Path(safe_name).stem}_uniformized.xlsx")

            return send_file(
                zip_output_path,
                as_attachment=True,
                download_name=f"{Path(safe_name).stem}_outputs.zip",
                mimetype="application/zip",
            )

        return _render(
            sheet_pattern=sheet_pattern,
            task_description=task_description,
            error_title="ERROR",
            error_message=str(exc),
        )

    with zipfile.ZipFile(zip_output_path, mode="w", compression=zipfile.ZIP_DEFLATED) as bundle:
        bundle.write(summary_output_path, arcname=f"{Path(safe_name).stem}_team_summary.xlsx")
        bundle.write(uniformized_output_path, arcname=f"{Path(safe_name).stem}_uniformized.xlsx")

    return send_file(
        zip_output_path,
        as_attachment=True,
        download_name=f"{Path(safe_name).stem}_outputs.zip",
        mimetype="application/zip",
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8000"))
    app.run(host="0.0.0.0", port=port, debug=False)

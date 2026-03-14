# Excel Team Summary Converter

Converts paged scouting Excel workbooks into a team-level summary sheet with this exact column order:

`Team# | Total RP | Average RP | Game Times | DQ Times | Auto Fuel Out | Auto Fuel In | Teleop Fuel Out | Teleop Fuel In | Total Fuel Out | Total Fuel In | 平均自动得分 | 自动命中率 | 平均手动得分 | 手动命中率 | 平均总得分`

## Install

```bash
python -m pip install -r requirements.txt
```

## Usage

```bash
python excel_team_converter.py INPUT.xlsx -o OUTPUT.xlsx
```

Two-phase flow:

1. `uniformilize`: validates/filters pages and normalizes repetitive team patches.
2. `analyze`: aggregates normalized patches into the final team summary.

Enable AI-assisted uniformilize (default model `gpt-4o`):

```bash
export OPENAI_API_KEY="<your_key>"
python excel_team_converter.py INPUT.xlsx -o OUTPUT.xlsx --use-ai --range-query "Q1-Q16 qualification"
```

Or use `.env` (auto-loaded). For GitHub AI Marketplace/GitHub Models you can set:

```env
GITHUB_MODELS_API_KEY=<your_key>
# Optional if you want to set explicitly:
# OPENAI_BASE_URL=https://models.github.ai/inference
```

Optional AI flags:

- `--ai-model` (default `gpt-4o`)
- `--openai-api-key` (alternative to env var)

## Web UI

Start the upload/download web UI:

```bash
python webui.py
```

Then open:

```text
http://localhost:8000
```

In the page:

- Upload an `.xlsx` workbook.
- Optionally set sheet regex (default `.*`).
- Optionally provide a natural-language scope description.
- Click **Convert and Download ZIP** to get both files:
	- `<input>_team_summary.xlsx` (analyzer result)
	- `<input>_uniformized.xlsx` (processed/uniformized workbook)
- If smart processing service is unavailable, the app automatically falls back to local processing.

Optional: only convert selected pages/sheets (regex):

```bash
python excel_team_converter.py matches_20260314.xlsx -o team_summary.xlsx --sheet-pattern '^Q(1[0-6]|[1-9])$'
```

Optional: combine regex prefilter + AI inclusion check:

```bash
python excel_team_converter.py matches_20260314.xlsx -o team_summary.xlsx \
	--sheet-pattern '^Q.*$' \
	--use-ai \
	--range-query 'Qualification range Q1 to Q16 only'
```

## Input format expectations

Each converted sheet/page must:

- Have `Section` and `Field` in row 1, columns A/B.
- Use team headers in row 1 from column C onward, like `Red 6941` or `Blue 6399`.
- Include required rows:
	- `Autonomous / Fuel Out`
	- `Autonomous / Fuel In`
	- `Teleop / Fuel Out`
	- `Teleop / Fuel In`
	- `End&AfterGame / Ranking Points`

If a sheet does not conform, converter exits with a formatted error:

```text
FORMAT ERROR
- sheet: <sheet_name>
- detail: <reason>
```

The Web UI shows the same formatted error on the page.

## DQ handling

`DQ Times` increments when any of these per-game fields is invalid/special (`DQ`, `P`, or negative):

- Autonomous Fuel Out
- Autonomous Fuel In
- Teleop Fuel Out
- Teleop Fuel In

Invalid/special values are counted as `0` for numeric aggregation.
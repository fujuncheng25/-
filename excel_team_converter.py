#!/usr/bin/env python3

from __future__ import annotations

import argparse
import dataclasses
import json
import os
import re
import sys
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple, Union

from openpyxl import Workbook, load_workbook


EXPECTED_OUTPUT_HEADERS: List[str] = [
    "Team#",
    "Total RP",
    "Average RP",
    "Game Times",
    "DQ Times",
    "Auto Fuel Out",
    "Auto Fuel In",
    "Teleop Fuel Out",
    "Teleop Fuel In",
    "Total Fuel Out",
    "Total Fuel In",
    "平均自动得分",
    "自动命中率",
    "平均手动得分",
    "手动命中率",
    "平均总得分",
]


REQUIRED_FIELD_KEYS: List[Tuple[str, str]] = [
    ("Autonomous", "Fuel Out"),
    ("Autonomous", "Fuel In"),
    ("Teleop", "Fuel Out"),
    ("Teleop", "Fuel In"),
    ("End&AfterGame", "Ranking Points"),
]


TEAM_HEADER_RE = re.compile(r"^(Red|Blue)\s+(\d+)$", re.IGNORECASE)
TEAM_HEADER_RELAXED_RE = re.compile(r"^(red|blue|r|b)\s*[-_:]?\s*(\d+)$", re.IGNORECASE)
DEFAULT_GITHUB_MODELS_BASE_URL = "https://models.github.ai/inference"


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


class FormatError(Exception):
    def __init__(self, message: str, sheet_name: Optional[str] = None):
        super().__init__(message)
        self.sheet_name = sheet_name


@dataclasses.dataclass
class TeamStats:
    team_id: int
    total_rp: float = 0.0
    game_times: int = 0
    dq_times: int = 0
    auto_fuel_out: float = 0.0
    auto_fuel_in: float = 0.0
    teleop_fuel_out: float = 0.0
    teleop_fuel_in: float = 0.0


@dataclasses.dataclass
class UniformizedPatch:
    sheet_name: str
    team_header: str
    team_id: int
    values: Dict[Tuple[str, str], str]


class AiUniformizer:
    def __init__(self, model: str, api_key: Optional[str] = None):
        _load_dotenv_if_present()
        try:
            from openai import OpenAI
        except ImportError as exc:
            raise FormatError(
                "AI mode requires the 'openai' package. Install with: pip install openai"
            ) from exc

        github_market_key = (
            os.environ.get("GITHUB_MODELS_API_KEY")
            or os.environ.get("GITHUB_AI_MARKET_API_KEY")
            or os.environ.get("GITHUB_TOKEN")
            or os.environ.get("GITHUB_PAT")
        )
        resolved_key = api_key or os.environ.get("OPENAI_API_KEY") or github_market_key
        if not resolved_key:
            raise FormatError(
                (
                    "AI mode requires credentials in .env or environment: "
                    "OPENAI_API_KEY / GITHUB_MODELS_API_KEY / GITHUB_TOKEN "
                    "(or --openai-api-key)."
                )
            )

        configured_base_url = os.environ.get("OPENAI_BASE_URL")
        use_github_base = bool(github_market_key and not os.environ.get("OPENAI_API_KEY") and not configured_base_url)
        base_url = configured_base_url or (DEFAULT_GITHUB_MODELS_BASE_URL if use_github_base else None)

        if base_url and "models.github.ai" in base_url and model == "gpt-4o":
            model = "openai/gpt-4o"

        self.model = model
        if base_url:
            self._client = OpenAI(api_key=resolved_key, base_url=base_url)
        else:
            self._client = OpenAI(api_key=resolved_key)

    def _request_json(self, system_prompt: str, payload: Dict[str, object]) -> Dict[str, object]:
        response = self._client.chat.completions.create(
            model=self.model,
            temperature=0,
            response_format={"type": "json_object"},
            messages=[
                {"role": "system", "content": system_prompt},
                {
                    "role": "user",
                    "content": json.dumps(payload, ensure_ascii=False),
                },
            ],
        )
        content = response.choices[0].message.content
        if not content:
            return {}
        try:
            return json.loads(content)
        except json.JSONDecodeError:
            return {}

    def should_include_sheet(
        self,
        range_query: str,
        sheet_name: str,
        preview_rows: List[List[str]],
        non_empty_cell_count: int,
    ) -> Tuple[bool, str]:
        payload = {
            "range_query": range_query,
            "sheet_name": sheet_name,
            "preview_rows": preview_rows,
            "non_empty_cell_count": non_empty_cell_count,
            "required_rows": [
                _required_key_label(key) for key in REQUIRED_FIELD_KEYS
            ],
            "decision_rule": (
                "Include only if this sheet is relevant to range_query and appears to "
                "contain meaningful scouting records. Exclude irrelevant, empty, or damaged pages."
            ),
        }
        result = self._request_json(
            system_prompt=(
                "You are an Excel scouting sheet inspector. Return strict JSON only. "
                "Schema: {\"include_sheet\": bool, \"reason\": string}."
            ),
            payload=payload,
        )
        include = bool(result.get("include_sheet", False))
        reason = str(result.get("reason", ""))
        return include, reason

    def map_required_rows(
        self,
        sheet_name: str,
        row_pairs: List[Dict[str, object]],
    ) -> Dict[Tuple[str, str], int]:
        payload = {
            "sheet_name": sheet_name,
            "required_rows": [_required_key_label(key) for key in REQUIRED_FIELD_KEYS],
            "row_pairs": row_pairs,
            "instruction": (
                "Map each required row to a row index based on Section and Field text, "
                "including typos and variants."
            ),
        }
        result = self._request_json(
            system_prompt=(
                "You map damaged Excel section/field names to canonical keys. Return JSON only. "
                "Schema: {\"required_rows\": {\"Autonomous|Fuel Out\": <row_index_or_null>, ...}}"
            ),
            payload=payload,
        )

        row_map: Dict[Tuple[str, str], int] = {}
        mapped = result.get("required_rows", {})
        if not isinstance(mapped, dict):
            return row_map

        for label, row_idx in mapped.items():
            key = _required_label_to_key(str(label))
            if key is None:
                continue
            if isinstance(row_idx, (int, float)):
                row_map[key] = int(row_idx)
            elif isinstance(row_idx, str) and row_idx.strip().isdigit():
                row_map[key] = int(row_idx.strip())

        return row_map

    def normalize_team_header(
        self,
        sheet_name: str,
        raw_header: str,
        has_required_content: bool,
    ) -> Optional[str]:
        payload = {
            "sheet_name": sheet_name,
            "raw_header": raw_header,
            "has_required_content": has_required_content,
            "required_format": "Red <team_id> or Blue <team_id>",
        }
        result = self._request_json(
            system_prompt=(
                "Normalize one team header. Return JSON only. "
                "Schema: {\"include\": bool, \"normalized_header\": string|null}."
            ),
            payload=payload,
        )

        if not bool(result.get("include", False)):
            return None

        normalized = _normalize_text(result.get("normalized_header"))
        if not normalized:
            return None

        direct = TEAM_HEADER_RE.match(normalized)
        if direct:
            return f"{direct.group(1).title()} {direct.group(2)}"

        relaxed = TEAM_HEADER_RELAXED_RE.match(normalized)
        if relaxed:
            color_raw, number = relaxed.groups()
            color = "Red" if color_raw.lower().startswith("r") else "Blue"
            return f"{color} {int(number)}"

        return None

    def uniformize_patch(
        self,
        sheet_name: str,
        team_header: str,
        raw_values: Dict[Tuple[str, str], str],
    ) -> Tuple[bool, Dict[Tuple[str, str], str], str]:
        values_payload = {
            _required_key_label(key): raw_values.get(key, "")
            for key in REQUIRED_FIELD_KEYS
        }
        payload = {
            "sheet_name": sheet_name,
            "team_header": team_header,
            "raw_values": values_payload,
            "normalization_rules": [
                "Keep numeric intent.",
                "Allow DQ/P as special value for fuel metrics.",
                "Ranking Points should be numeric and non-negative when possible.",
                "If missing or broken and no intent can be inferred, use empty string.",
            ],
        }
        result = self._request_json(
            system_prompt=(
                "You uniformize one repetitive team patch from an Excel sheet. Return JSON only. "
                "Schema: {\"include_patch\": bool, \"reason\": string, "
                "\"normalized_values\": {\"Autonomous|Fuel Out\": string, ...}}"
            ),
            payload=payload,
        )

        include_patch = bool(result.get("include_patch", True))
        reason = str(result.get("reason", ""))
        normalized_values_raw = result.get("normalized_values", {})
        normalized_values: Dict[Tuple[str, str], str] = dict(raw_values)

        if isinstance(normalized_values_raw, dict):
            for label, value in normalized_values_raw.items():
                key = _required_label_to_key(str(label))
                if key is None:
                    continue
                normalized_values[key] = _normalize_text(value)

        return include_patch, normalized_values, reason


def _normalize_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _required_key_label(key: Tuple[str, str]) -> str:
    return f"{key[0]}|{key[1]}"


def _required_label_to_key(label: str) -> Optional[Tuple[str, str]]:
    parts = label.split("|", 1)
    if len(parts) != 2:
        return None
    key = (parts[0].strip(), parts[1].strip())
    if key in REQUIRED_FIELD_KEYS:
        return key
    return None


def _canonical_token(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", text.lower())


def _canonicalize_required_key(section: str, field: str) -> Optional[Tuple[str, str]]:
    s = _canonical_token(section)
    f = _canonical_token(field)

    auto_tokens = {"autonomous", "auto"}
    teleop_tokens = {"teleop", "teleoperation", "manual"}
    end_tokens = {"endaftergame", "endgame", "aftergame", "endafter"}

    if s in auto_tokens and f in {"fuelout", "outfuel", "fuelshotout"}:
        return ("Autonomous", "Fuel Out")
    if s in auto_tokens and f in {"fuelin", "infuel", "fuelshotin"}:
        return ("Autonomous", "Fuel In")
    if s in teleop_tokens and f in {"fuelout", "outfuel", "fuelshotout"}:
        return ("Teleop", "Fuel Out")
    if s in teleop_tokens and f in {"fuelin", "infuel", "fuelshotin"}:
        return ("Teleop", "Fuel In")
    if s in end_tokens and f in {"rankingpoints", "rp", "rankpoints"}:
        return ("End&AfterGame", "Ranking Points")

    return None


def _find_required_rows_exact(ws, sheet_name: str) -> Dict[Tuple[str, str], int]:
    key_to_row: Dict[Tuple[str, str], int] = {}
    for row_idx in range(1, ws.max_row + 1):
        section = _normalize_text(ws.cell(row=row_idx, column=1).value)
        field = _normalize_text(ws.cell(row=row_idx, column=2).value)
        key = (section, field)
        if key in REQUIRED_FIELD_KEYS and key not in key_to_row:
            key_to_row[key] = row_idx

    missing = [key for key in REQUIRED_FIELD_KEYS if key not in key_to_row]
    if missing:
        readable = ", ".join([f"{sec}/{field}" for sec, field in missing])
        raise FormatError(f"Missing required rows: {readable}", sheet_name=sheet_name)

    return key_to_row


def _find_required_rows_fuzzy(ws, sheet_name: str) -> Dict[Tuple[str, str], int]:
    key_to_row: Dict[Tuple[str, str], int] = {}
    for row_idx in range(1, ws.max_row + 1):
        section = _normalize_text(ws.cell(row=row_idx, column=1).value)
        field = _normalize_text(ws.cell(row=row_idx, column=2).value)
        key = _canonicalize_required_key(section, field)
        if key and key not in key_to_row:
            key_to_row[key] = row_idx

    missing = [key for key in REQUIRED_FIELD_KEYS if key not in key_to_row]
    if missing:
        readable = ", ".join([f"{sec}/{field}" for sec, field in missing])
        raise FormatError(f"Missing required rows (fuzzy): {readable}", sheet_name=sheet_name)

    return key_to_row


def _sheet_preview(ws, max_rows: int = 30, max_cols: int = 10) -> List[List[str]]:
    rows: List[List[str]] = []
    for row_idx in range(1, min(ws.max_row, max_rows) + 1):
        rows.append([
            _normalize_text(ws.cell(row=row_idx, column=col_idx).value)
            for col_idx in range(1, min(ws.max_column, max_cols) + 1)
        ])
    return rows


def _count_non_empty_cells(ws, max_rows: int = 200, max_cols: int = 40) -> int:
    count = 0
    for row_idx in range(1, min(ws.max_row, max_rows) + 1):
        for col_idx in range(1, min(ws.max_column, max_cols) + 1):
            if _normalize_text(ws.cell(row=row_idx, column=col_idx).value) != "":
                count += 1
    return count


def _collect_row_pairs(ws, max_rows: int = 300) -> List[Dict[str, object]]:
    pairs: List[Dict[str, object]] = []
    for row_idx in range(1, min(ws.max_row, max_rows) + 1):
        section = _normalize_text(ws.cell(row=row_idx, column=1).value)
        field = _normalize_text(ws.cell(row=row_idx, column=2).value)
        if section == "" and field == "":
            continue
        pairs.append({"row": row_idx, "section": section, "field": field})
    return pairs


def _has_any_required_value(ws, row_map: Dict[Tuple[str, str], int], col_idx: int) -> bool:
    for key in REQUIRED_FIELD_KEYS:
        row_idx = row_map[key]
        value = ws.cell(row=row_idx, column=col_idx).value
        if _normalize_text(value) != "":
            return True
    return False


def _parse_score_number(value: object, field_name: str, sheet_name: str, team_id: int) -> Tuple[float, bool]:
    text = _normalize_text(value)
    if text == "":
        return 0.0, False

    upper = text.upper()
    if upper in {"DQ", "P"}:
        return 0.0, True

    try:
        numeric = float(text)
    except ValueError as exc:
        raise FormatError(
            f"Invalid numeric value for Team {team_id} in {field_name}: {text}",
            sheet_name=sheet_name,
        ) from exc

    if numeric < 0:
        return 0.0, True
    return numeric, False


def _parse_ranking_points(value: object, sheet_name: str, team_id: int) -> float:
    text = _normalize_text(value)
    if text == "":
        return 0.0
    try:
        numeric = float(text)
    except ValueError as exc:
        raise FormatError(
            f"Invalid numeric value for Team {team_id} in Ranking Points: {text}",
            sheet_name=sheet_name,
        ) from exc

    if numeric < 0:
        raise FormatError(
            f"Ranking Points cannot be negative for Team {team_id}: {numeric}",
            sheet_name=sheet_name,
        )
    return numeric


def _coerce_number(value: float) -> Union[int, float]:
    if float(value).is_integer():
        return int(value)
    return value


def _build_output_row(stats: TeamStats) -> List[Union[int, float, str]]:
    average_rp = stats.total_rp / stats.game_times if stats.game_times else 0.0
    total_fuel_out = stats.auto_fuel_out + stats.teleop_fuel_out
    total_fuel_in = stats.auto_fuel_in + stats.teleop_fuel_in

    avg_auto_score = stats.auto_fuel_in / stats.game_times if stats.game_times else 0.0
    auto_hit_rate: Union[float, str]
    if stats.auto_fuel_out == 0:
        auto_hit_rate = "#DIV/0!"
    else:
        auto_hit_rate = stats.auto_fuel_in / stats.auto_fuel_out

    avg_teleop_score = stats.teleop_fuel_in / stats.game_times if stats.game_times else 0.0
    teleop_hit_rate: Union[float, str]
    if stats.teleop_fuel_out == 0:
        teleop_hit_rate = "#DIV/0!"
    else:
        teleop_hit_rate = stats.teleop_fuel_in / stats.teleop_fuel_out

    avg_total_score = avg_auto_score + avg_teleop_score

    return [
        stats.team_id,
        _coerce_number(stats.total_rp),
        _coerce_number(average_rp),
        stats.game_times,
        stats.dq_times,
        _coerce_number(stats.auto_fuel_out),
        _coerce_number(stats.auto_fuel_in),
        _coerce_number(stats.teleop_fuel_out),
        _coerce_number(stats.teleop_fuel_in),
        _coerce_number(total_fuel_out),
        _coerce_number(total_fuel_in),
        _coerce_number(avg_auto_score),
        auto_hit_rate if isinstance(auto_hit_rate, str) else _coerce_number(auto_hit_rate),
        _coerce_number(avg_teleop_score),
        teleop_hit_rate if isinstance(teleop_hit_rate, str) else _coerce_number(teleop_hit_rate),
        _coerce_number(avg_total_score),
    ]


def _iter_target_sheets(workbook, sheet_pattern: str):
    compiled = re.compile(sheet_pattern)
    for name in workbook.sheetnames:
        if compiled.search(name):
            yield workbook[name]


def _normalize_team_header_text(raw_header: str) -> Optional[str]:
    header = _normalize_text(raw_header)
    if header == "":
        return None

    direct_match = TEAM_HEADER_RE.match(header)
    if direct_match:
        return f"{direct_match.group(1).title()} {direct_match.group(2)}"

    relaxed_match = TEAM_HEADER_RELAXED_RE.match(header)
    if relaxed_match:
        color_raw, number = relaxed_match.groups()
        color = "Red" if color_raw.lower().startswith("r") else "Blue"
        return f"{color} {int(number)}"

    token_match = re.match(r"^(?:team\s*)?(\d+)\s*(red|blue|r|b)?$", header, re.IGNORECASE)
    if token_match:
        number, color_raw = token_match.groups()
        if color_raw:
            color = "Red" if color_raw.lower().startswith("r") else "Blue"
            return f"{color} {int(number)}"

    return None


def _uniformilize_sheet_strict(ws) -> List[UniformizedPatch]:
    sheet_name = ws.title
    section_header = _normalize_text(ws.cell(row=1, column=1).value)
    field_header = _normalize_text(ws.cell(row=1, column=2).value)

    if section_header.lower() != "section" or field_header.lower() != "field":
        raise FormatError(
            "Expected first-row headers 'Section' and 'Field' in columns A/B",
            sheet_name=sheet_name,
        )

    row_map = _find_required_rows_exact(ws, sheet_name)
    patches: List[UniformizedPatch] = []

    for col_idx in range(3, ws.max_column + 1):
        raw_header = _normalize_text(ws.cell(row=1, column=col_idx).value)
        has_required_content = _has_any_required_value(ws, row_map, col_idx)

        if raw_header == "" and not has_required_content:
            continue

        normalized_header = _normalize_team_header_text(raw_header)
        if not normalized_header:
            raise FormatError(
                (
                    "Invalid team header in row 1. "
                    "Expected format like 'Red 6941' or 'Blue 6399', got: "
                    f"{raw_header or '<empty>'}"
                ),
                sheet_name=sheet_name,
            )

        match = TEAM_HEADER_RE.match(normalized_header)
        if not match:
            raise FormatError(
                f"Failed to normalize team header: {raw_header}",
                sheet_name=sheet_name,
            )

        team_id = int(match.group(2))
        values = {
            key: _normalize_text(ws.cell(row=row_map[key], column=col_idx).value)
            for key in REQUIRED_FIELD_KEYS
        }
        patches.append(
            UniformizedPatch(
                sheet_name=sheet_name,
                team_header=normalized_header,
                team_id=team_id,
                values=values,
            )
        )

    if not patches:
        raise FormatError(
            "No valid team columns were found in this sheet",
            sheet_name=sheet_name,
        )

    return patches


def _try_get_required_rows_with_ai(ws, sheet_name: str, ai_uniformizer: AiUniformizer) -> Dict[Tuple[str, str], int]:
    try:
        return _find_required_rows_fuzzy(ws, sheet_name)
    except FormatError:
        pass

    row_pairs = _collect_row_pairs(ws)
    mapped_rows = ai_uniformizer.map_required_rows(sheet_name, row_pairs)
    if all(key in mapped_rows and mapped_rows[key] > 0 for key in REQUIRED_FIELD_KEYS):
        return mapped_rows

    raise FormatError(
        "Unable to locate required rows, even with AI-assisted mapping",
        sheet_name=sheet_name,
    )


def _uniformilize_sheet_ai(
    ws,
    range_query: str,
    ai_uniformizer: AiUniformizer,
) -> List[UniformizedPatch]:
    sheet_name = ws.title
    include_sheet, _ = ai_uniformizer.should_include_sheet(
        range_query=range_query,
        sheet_name=sheet_name,
        preview_rows=_sheet_preview(ws),
        non_empty_cell_count=_count_non_empty_cells(ws),
    )
    if not include_sheet:
        return []

    try:
        row_map = _find_required_rows_exact(ws, sheet_name)
    except FormatError:
        try:
            row_map = _try_get_required_rows_with_ai(ws, sheet_name, ai_uniformizer)
        except FormatError:
            return []

    patches: List[UniformizedPatch] = []

    for col_idx in range(3, ws.max_column + 1):
        raw_header = _normalize_text(ws.cell(row=1, column=col_idx).value)
        has_required_content = _has_any_required_value(ws, row_map, col_idx)

        if raw_header == "" and not has_required_content:
            continue

        normalized_header = _normalize_team_header_text(raw_header)
        if normalized_header is None:
            normalized_header = ai_uniformizer.normalize_team_header(
                sheet_name=sheet_name,
                raw_header=raw_header,
                has_required_content=has_required_content,
            )

        if normalized_header is None:
            continue

        match = TEAM_HEADER_RE.match(normalized_header)
        if not match:
            continue

        team_id = int(match.group(2))
        raw_values = {
            key: _normalize_text(ws.cell(row=row_map[key], column=col_idx).value)
            for key in REQUIRED_FIELD_KEYS
        }

        include_patch, normalized_values, _ = ai_uniformizer.uniformize_patch(
            sheet_name=sheet_name,
            team_header=normalized_header,
            raw_values=raw_values,
        )
        if not include_patch:
            continue

        for key in REQUIRED_FIELD_KEYS:
            normalized_values.setdefault(key, raw_values.get(key, ""))

        patches.append(
            UniformizedPatch(
                sheet_name=sheet_name,
                team_header=normalized_header,
                team_id=team_id,
                values=normalized_values,
            )
        )

    return patches


def uniformilize_workbook(
    input_path: Path,
    sheet_pattern: str,
    range_query: Optional[str],
    ai_uniformizer: Optional[AiUniformizer],
) -> List[UniformizedPatch]:
    if not input_path.exists():
        raise FileNotFoundError(f"Input file does not exist: {input_path}")

    workbook = load_workbook(input_path, data_only=True)
    target_sheets = list(_iter_target_sheets(workbook, sheet_pattern))
    if not target_sheets:
        raise FormatError(f"No sheets matched pattern: {sheet_pattern}")

    patches: List[UniformizedPatch] = []
    effective_query = (range_query or sheet_pattern).strip() or sheet_pattern

    for ws in target_sheets:
        if ai_uniformizer is None:
            patches.extend(_uniformilize_sheet_strict(ws))
        else:
            patches.extend(
                _uniformilize_sheet_ai(
                    ws=ws,
                    range_query=effective_query,
                    ai_uniformizer=ai_uniformizer,
                )
            )

    if not patches:
        raise FormatError("No valid team patches were produced in uniformilize phase")

    return patches


def analyze_uniformized_patches(patches: List[UniformizedPatch], output_path: Path) -> int:
    team_stats: Dict[int, TeamStats] = {}

    for patch in patches:
        team_id = patch.team_id
        sheet_name = patch.sheet_name

        auto_out, dq_auto_out = _parse_score_number(
            patch.values[("Autonomous", "Fuel Out")],
            "Autonomous Fuel Out",
            sheet_name,
            team_id,
        )
        auto_in, dq_auto_in = _parse_score_number(
            patch.values[("Autonomous", "Fuel In")],
            "Autonomous Fuel In",
            sheet_name,
            team_id,
        )
        teleop_out, dq_teleop_out = _parse_score_number(
            patch.values[("Teleop", "Fuel Out")],
            "Teleop Fuel Out",
            sheet_name,
            team_id,
        )
        teleop_in, dq_teleop_in = _parse_score_number(
            patch.values[("Teleop", "Fuel In")],
            "Teleop Fuel In",
            sheet_name,
            team_id,
        )
        ranking_points = _parse_ranking_points(
            patch.values[("End&AfterGame", "Ranking Points")],
            sheet_name,
            team_id,
        )

        stats = team_stats.get(team_id)
        if stats is None:
            stats = TeamStats(team_id=team_id)
            team_stats[team_id] = stats

        stats.game_times += 1
        if dq_auto_out or dq_auto_in or dq_teleop_out or dq_teleop_in:
            stats.dq_times += 1
        stats.total_rp += ranking_points
        stats.auto_fuel_out += auto_out
        stats.auto_fuel_in += auto_in
        stats.teleop_fuel_out += teleop_out
        stats.teleop_fuel_in += teleop_in

    out_wb = Workbook()
    out_ws = out_wb.active
    out_ws.title = "Team Summary"
    out_ws.append(EXPECTED_OUTPUT_HEADERS)

    for team_id in sorted(team_stats):
        out_ws.append(_build_output_row(team_stats[team_id]))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    out_wb.save(output_path)
    return len(team_stats)


def write_uniformized_patches_workbook(patches: List[UniformizedPatch], output_path: Path) -> None:
    out_wb = Workbook()
    out_ws = out_wb.active
    out_ws.title = "Uniformized Patches"
    out_ws.append(
        [
            "Source Sheet",
            "Team Header",
            "Team#",
            "Autonomous Fuel Out",
            "Autonomous Fuel In",
            "Teleop Fuel Out",
            "Teleop Fuel In",
            "Ranking Points",
        ]
    )

    for patch in patches:
        out_ws.append(
            [
                patch.sheet_name,
                patch.team_header,
                patch.team_id,
                patch.values[("Autonomous", "Fuel Out")],
                patch.values[("Autonomous", "Fuel In")],
                patch.values[("Teleop", "Fuel Out")],
                patch.values[("Teleop", "Fuel In")],
                patch.values[("End&AfterGame", "Ranking Points")],
            ]
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    out_wb.save(output_path)


def convert_excel(
    input_path: Path,
    output_path: Path,
    sheet_pattern: str,
    *,
    use_ai: bool = False,
    ai_model: str = "gpt-4o",
    range_query: Optional[str] = None,
    openai_api_key: Optional[str] = None,
    uniformized_output_path: Optional[Path] = None,
) -> int:
    _load_dotenv_if_present()

    ai_uniformizer: Optional[AiUniformizer] = None
    if use_ai:
        ai_uniformizer = AiUniformizer(model=ai_model, api_key=openai_api_key)

    patches = uniformilize_workbook(
        input_path=input_path,
        sheet_pattern=sheet_pattern,
        range_query=range_query,
        ai_uniformizer=ai_uniformizer,
    )
    if uniformized_output_path is not None:
        write_uniformized_patches_workbook(patches, uniformized_output_path)
    return analyze_uniformized_patches(patches, output_path)


def parse_args(argv: Optional[Iterable[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Convert paged scouting workbook(s) using two phases: "
            "uniformilize (sheet normalization) and analyze (team summary)."
        )
    )
    parser.add_argument("input", type=Path, help="Input Excel file (.xlsx)")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Output Excel file (.xlsx). Default: <input_stem>_team_summary.xlsx",
    )
    parser.add_argument(
        "--sheet-pattern",
        default=r".*",
        help=(
            "Regex for selecting workbook pages/sheets before uniformilize phase. "
            "Example: '^Q(1[0-6]|[1-9])$' for Q1..Q16"
        ),
    )
    parser.add_argument(
        "--range-query",
        default="",
        help=(
            "Natural-language range/task query for AI sheet inclusion decisions. "
            "If empty, sheet-pattern text is used."
        ),
    )
    parser.add_argument(
        "--use-ai",
        action="store_true",
        help="Enable AI-assisted uniformilize phase for sheet/page and patch normalization.",
    )
    parser.add_argument(
        "--ai-model",
        default="gpt-4o",
        help="AI model name used in uniformilize phase (default: gpt-4o).",
    )
    parser.add_argument(
        "--openai-api-key",
        default=None,
        help="Optional OpenAI API key. If omitted, OPENAI_API_KEY env var is used.",
    )
    return parser.parse_args(argv)


def main(argv: Optional[Iterable[str]] = None) -> int:
    args = parse_args(argv)
    output = args.output
    if output is None:
        output = args.input.with_name(f"{args.input.stem}_team_summary.xlsx")

    try:
        team_count = convert_excel(
            input_path=args.input,
            output_path=output,
            sheet_pattern=args.sheet_pattern,
            use_ai=args.use_ai,
            ai_model=args.ai_model,
            range_query=args.range_query,
            openai_api_key=args.openai_api_key,
        )
    except FormatError as error:
        print("FORMAT ERROR")
        if error.sheet_name:
            print(f"- sheet: {error.sheet_name}")
        print(f"- detail: {error}")
        return 2
    except Exception as error:  # pragma: no cover
        print(f"ERROR: {error}")
        return 1

    print(f"Converted {team_count} teams -> {output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

from __future__ import annotations

import os
import re
import html
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple
import subprocess

from flask import Flask, redirect, render_template_string, request, session, url_for, send_file, Response, send_from_directory
from datetime import datetime
from zoneinfo import ZoneInfo
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import io
from localization import get_language, translate as t, validate_workbook_pair, SUPPORTED_LANGUAGES

# ----------------------------
# Secure configuration
# ----------------------------

# 1) Read SECRET_KEY from environment (set in WSGI)
SECRET_KEY = os.environ.get("FLASK_SECRET_KEY", "dev-unsafe-key-change-this")
# 2) Create Flask app and set the key
app = Flask(__name__)
app.config["SECRET_KEY"] = SECRET_KEY

# 3 Secure cookie settings
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=True,  # requires HTTPS
    DEBUG=False,
)

# 4) Security headers (applied to every response)
@app.after_request
def add_security_headers(response):
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer-when-downgrade"
    response.headers["Strict-Transport-Security"] = "max-age=31536000; includeSubDomains"
    return response


# 5) Project paths
APP_DIR = Path(__file__).resolve().parent
PROJECT_DIR = APP_DIR.parent
WORKBOOK_PATH = APP_DIR / "Questionnaire.xlsx"
FRENCH_WORKBOOK_PATH = APP_DIR / "Questionnaire_FR.xlsx"

CONTENT_DIR = APP_DIR / "content"
INTRO_MARKDOWN_PATH = CONTENT_DIR / "intro.md"
if not INTRO_MARKDOWN_PATH.exists():
    INTRO_MARKDOWN_PATH = APP_DIR / "intro.md"

INTRO_ASSETS_DIR = CONTENT_DIR / "intro_assets"
if not INTRO_ASSETS_DIR.exists():
    INTRO_ASSETS_DIR = APP_DIR

PREFERRED_OUTPUTS_DIR = PROJECT_DIR / "user_outputs"
USER_OUTPUTS_DIR = PREFERRED_OUTPUTS_DIR if PREFERRED_OUTPUTS_DIR.exists() else APP_DIR
# Feature flags
# Keep report KG code in place, but disable it silently in the UI/runtime for now.
ENABLE_REPORT_KG = False
ZURICH_TZ = ZoneInfo("Europe/Zurich")


def current_zurich_datetime() -> datetime:
    return datetime.now(ZURICH_TZ)


def zurich_timezone_label(dt: Optional[datetime] = None) -> str:
    current = dt or current_zurich_datetime()
    offset = current.utcoffset()
    total_hours = 0
    if offset is not None:
        total_hours = int(offset.total_seconds() // 3600)
    sign = "+" if total_hours >= 0 else "-"
    return t("UTC/GMT {sign}{hours} hours (like Zurich)", sign=sign, hours=abs(total_hours))


def format_zurich_timestamp(dt: Optional[datetime] = None) -> str:
    current = dt or current_zurich_datetime()
    return f"{current.strftime('%Y-%m-%d %H:%M')} ({zurich_timezone_label(current)})"


def format_zurich_timestamp_compact(dt: Optional[datetime] = None) -> str:
    current = dt or current_zurich_datetime()
    return current.strftime("%Y-%m-%d %H:%M")


def compact_saved_label(value: Optional[str]) -> Optional[str]:
    if not value:
        return value
    text = str(value).strip()
    match = re.match(r"^(\d{4}-\d{2}-\d{2} \d{2}:\d{2})", text)
    if match:
        return match.group(1)
    return text

@dataclass
class AnswerOption:
    answer_id: str
    text: str
    next_qid: Optional[str]
    parameter: Optional[str]
    preset: Optional[str]
    exclude_presets: set[str] = field(default_factory=set)
    data_points: List[Tuple[Optional[str], Optional[str]]] = field(default_factory=list)
    displayed_parameters: List[str] = field(default_factory=list)
    warning_message: Optional[str] = None
    message_for_text: Optional[str] = None
    canonical_text: Optional[str] = None

    def stored_text(self) -> str:
        """English fallback for parameter values, independent of display language."""
        return self.text if self.canonical_text is None else self.canonical_text


@dataclass
class QuestionNode:
    question_id: str
    text: str
    type_of_answer: str
    aggregate_range: Optional[str] = None
    message_for_text: Optional[str] = None
    info_box: Optional[str] = None
    displayed_topic: Optional[str] = None
    info_on_displayed_topic: Optional[str] = None
    displayed_parameters: List[str] = field(default_factory=list)
    report_kg_terms: List[str] = field(default_factory=list)
    answers: List[AnswerOption] = field(default_factory=list)
    exclude_presets: set[str] = field(default_factory=set)
    order_index: int = 0

    def default_next_qid(self) -> Optional[str]:
        for option in self.answers:
            if option.next_qid:
                return option.next_qid
        return None


def normalize_qid(value: Optional[str]) -> Optional[str]:
    if not value:
        return None
    text = str(value).strip()
    if not text or text.lower() == "none":
        return None
    return text


def parse_preset_list(value: Optional[str]) -> set[str]:
    if not value:
        return set()
    presets: set[str] = set()
    for raw in str(value).split(","):
        token = raw.strip()
        if not token:
            continue
        if token.startswith("[") and token.endswith("]"):
            inner = token[1:-1]
            for part in inner.split("-"):
                if part.strip():
                    presets.add(part.strip())
        else:
            presets.add(token)
    return presets


def parse_displayed_parameters(value: Optional[str]) -> List[str]:
    if not value:
        return []
    params: List[str] = []
    for part in str(value).split(","):
        cleaned = part.strip().replace("\n", " ").strip()
        if cleaned and cleaned not in params:
            params.append(cleaned)
    return params


def normalize_topic_key(value: Optional[str]) -> str:
    if not value:
        return ""
    text = str(value).replace("\u00a0", " ")
    return re.sub(r"\s+", " ", text).strip().lower()


def parse_report_terms(value: Optional[str]) -> List[str]:
    if not value:
        return []
    terms: List[str] = []
    for part in re.split(r"\s*-\s*|[,\n;]", str(value)):
        cleaned = part.strip()
        if cleaned and cleaned not in terms:
            terms.append(cleaned)
    return terms


def _slugify_label(text: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", str(text).strip())
    cleaned = re.sub(r"_+", "_", cleaned).strip("_")
    if not cleaned:
        cleaned = "node"
    if cleaned[0].isdigit():
        cleaned = f"n_{cleaned}"
    return cleaned


def normalize_kg_key(value: Optional[str]) -> str:
    if not value:
        return ""
    return re.sub(r"[^A-Za-z0-9]+", "", str(value)).lower()


@dataclass
class ReportKGData:
    label_by_id: Dict[str, str]
    id_by_norm_label: Dict[str, str]
    raw_lines: List[str]
    root_id: str


def _unescape_label(text: str) -> str:
    return text.replace('\\"', '"').replace("\\\\", "\\")


def load_report_kg_data(path: Path) -> Optional[ReportKGData]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    if "Report_Knowledge_Graph" not in workbook.sheetnames:
        workbook.close()
        return None
    sheet = workbook["Report_Knowledge_Graph"]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
    def cell(row: Sequence[Optional[str]], idx: int) -> Optional[str]:
        if idx < 0 or idx >= len(row):
            return None
        value = row[idx]
        if value is None:
            return None
        text = str(value).strip()
        return text or None

    label_to_id: Dict[str, str] = {}
    id_by_norm_label: Dict[str, str] = {}
    label_by_id: Dict[str, str] = {}
    node_ids: set[str] = set()

    def get_node_id(label: str) -> str:
        if label in label_to_id:
            return label_to_id[label]
        base = _slugify_label(label)
        node_id = base
        i = 2
        while node_id in node_ids:
            node_id = f"{base}_{i}"
            i += 1
        label_to_id[label] = node_id
        node_ids.add(node_id)
        label_by_id[node_id] = label
        norm = normalize_kg_key(label)
        if norm and norm not in id_by_norm_label:
            id_by_norm_label[norm] = node_id
        return node_id

    edges: set[Tuple[str, str, str]] = set()
    root_label = str(header_row[0]).strip() if header_row and header_row[0] else "Report"
    root_pred = str(header_row[1]).strip() if header_row and len(header_row) > 1 and header_row[1] else "hasTypeOfReport"
    root_id = get_node_id(root_label)
    report_type_header = str(header_row[2]).strip() if header_row and len(header_row) > 2 and header_row[2] else ""
    if report_type_header:
        edges.add((root_id, root_pred, get_node_id(report_type_header)))

    report_type_idx = 2
    max_cols = max(len(header_row), sheet.max_column)
    node_indices: List[int] = []
    pred_indices: List[int] = []
    idx = report_type_idx
    while idx < max_cols:
        node_indices.append(idx)
        if idx + 1 < max_cols:
            pred_indices.append(idx + 1)
        idx += 2

    default_nodes: Dict[int, str] = {}
    if len(header_row) > 2 and header_row[2]:
        default_nodes[0] = str(header_row[2]).strip()
    if len(header_row) > 4 and header_row[4]:
        default_nodes[1] = str(header_row[4]).strip()

    default_preds: Dict[int, str] = {}
    if len(header_row) > 3 and header_row[3] and str(header_row[3]).strip().lower() != "unnamed: 3":
        default_preds[0] = str(header_row[3]).strip()
    if len(header_row) > 5 and header_row[5] and str(header_row[5]).strip().lower() != "unnamed: 5":
        default_preds[1] = str(header_row[5]).strip()

    current_nodes: List[Optional[str]] = [None] * len(node_indices)
    current_preds: List[Optional[str]] = [None] * len(pred_indices)

    if 0 in default_nodes:
        current_nodes[0] = default_nodes[0]
        edges.add((root_id, root_pred, get_node_id(default_nodes[0])))

    for row in sheet.iter_rows(min_row=2, values_only=True):
        if not any(row):
            continue
        node0 = cell(row, node_indices[0]) if node_indices else None
        if node0:
            current_nodes = [node0] + [None] * (len(node_indices) - 1)
            current_preds = [None] * len(pred_indices)
            edges.add((root_id, root_pred, get_node_id(node0)))

        # Apply predicate defaults before processing deeper nodes
        for level in range(len(pred_indices)):
            pred_val = cell(row, pred_indices[level])
            if pred_val:
                current_preds[level] = pred_val
            elif level in default_preds and not current_preds[level]:
                current_preds[level] = default_preds[level]

        # Ensure default node at level 1 (e.g., GeneralAspects) if needed
        if len(node_indices) > 1 and current_nodes[0] and not current_nodes[1]:
            if 1 in default_nodes:
                current_nodes[1] = default_nodes[1]
                pred = current_preds[0] or "has"
                edges.add((get_node_id(current_nodes[0]), pred, get_node_id(current_nodes[1])))

        for level in range(len(pred_indices)):
            node_val = cell(row, node_indices[level + 1]) if level + 1 < len(node_indices) else None
            if node_val:
                parent = current_nodes[level]
                if parent:
                    pred = current_preds[level] or "has"
                    edges.add((get_node_id(parent), pred, get_node_id(node_val)))
                current_nodes[level + 1] = node_val
                for j in range(level + 2, len(current_nodes)):
                    current_nodes[j] = None
                for j in range(level + 1, len(current_preds)):
                    if j not in default_preds:
                        current_preds[j] = None

    workbook.close()

    lines: List[str] = []
    lines.append("digraph ExcelKG {")
    lines.append("  rankdir=LR;")
    lines.append(
        '  graph [splines=true, overlap=false, nodesep=0.4, ranksep=0.6, bgcolor="white"];'
    )
    lines.append('  node [shape=ellipse, fontname="Helvetica", fontsize=10];')
    lines.append(
        '  edge [color="#666666", arrowsize=0.6, fontname="Helvetica", fontsize=9];'
    )
    for node_id, label in sorted(label_by_id.items(), key=lambda x: x[0]):
        lines.append(f'  {node_id} [id="{_escape_label(node_id)}", label="{_escape_label(label)}"];')
    for source, pred, target in sorted(edges):
        lines.append(f'  {source} -> {target} [label="{_escape_label(pred)}"];')
    lines.append("}")

    return ReportKGData(
        label_by_id=label_by_id,
        id_by_norm_label=id_by_norm_label,
        raw_lines=lines,
        root_id=root_id,
    )


def build_report_kg_dot(data: ReportKGData, highlight_terms: set[str]) -> str:
    highlight_ids = {
        data.id_by_norm_label[term]
        for term in highlight_terms
        if term in data.id_by_norm_label
    }
    rendered: List[str] = []
    for line in data.raw_lines:
        node_match = re.match(r"(\s*)([A-Za-z0-9_]+)\s*\[(.*)\];\s*$", line)
        if not node_match:
            rendered.append(line)
            continue
        indent, node_id, attrs = node_match.groups()
        label_match = re.search(r'label=\"(.*?)\"', attrs)
        if not label_match:
            rendered.append(line)
            continue
        label = _unescape_label(label_match.group(1))
        if node_id in highlight_ids:
            rendered.append(
                f'{indent}{node_id} [id="{_escape_label(node_id)}", label="{_escape_label(label)}", style="filled", fillcolor="#dbe9ff", color="#1c83ff", penwidth=2, tooltip="{_escape_label(label)}"];'
            )
        else:
            rendered.append(
                f'{indent}{node_id} [id="{_escape_label(node_id)}", label="{_escape_label(label)}"];'
            )
    return "\n".join(rendered)


TEXT_MARKERS = {"[text]", "text", ""}


def option_requires_text(opt: AnswerOption) -> bool:
    presets_to_check: List[Optional[str]] = []
    if opt.parameter is not None:
        presets_to_check.append(opt.preset)
    presets_to_check.extend(preset for _, preset in opt.data_points if preset is not None)
    for preset in presets_to_check:
        clean = (preset or "").strip().lower()
        if clean in TEXT_MARKERS:
            return True
    return False


def normalize_preset_text(value: Optional[str]) -> str:
    if value is None:
        return ""
    cleaned = str(value).strip()
    if cleaned in {"-", "—"}:
        return ""
    return cleaned


def extract_free_text(entries: List[Tuple[str, str]], opt: Optional[AnswerOption]) -> str:
    if not opt or not entries:
        return ""
    entry_map = {param: val for param, val in entries}
    text_params: List[str] = []
    if opt.parameter and (opt.preset or "").strip().lower() in TEXT_MARKERS:
        text_params.append(opt.parameter)
    for param, preset in opt.data_points:
        if not param:
            continue
        if (preset or "").strip().lower() in TEXT_MARKERS:
            text_params.append(param)
    for param in text_params:
        if param in entry_map:
            return entry_map[param]
    if option_requires_text(opt):
        return entries[-1][1]
    return ""


def build_question_answer_rows(
    history: List[Tuple[str, str, List[Tuple[str, str]]]],
    selection_map: Dict[str, str],
) -> List[Tuple[str, str]]:
    questions = get_questions()
    rows: List[Tuple[str, str]] = []
    seen: set[str] = set()
    for qid, answer_id, entries in history:
        qnode = questions.get(qid)
        if not qnode:
            continue
        opt = next((o for o in qnode.answers if o.answer_id == answer_id), None)
        question_text = substitute_placeholders(qnode.text, selection_map).strip()
        if qid not in seen:
            rows.append((question_text, ""))
            seen.add(qid)
        free_text = extract_free_text(entries, opt)
        if (qnode.type_of_answer or "").lower() == "text":
            answer_text = free_text
        else:
            answer_text = opt.text if opt else ""
            if free_text:
                answer_text = f"{answer_text} | {free_text}"
        rows.append(("", answer_text))
    return rows


OUTPUT_NAVY = "0F2E5B"
OUTPUT_BLUE = "2F6DB3"
OUTPUT_BLUE_DARK = "1D4E89"
OUTPUT_PALE_BLUE = "EAF3FF"
OUTPUT_SOFT_BG = "F6F9FC"
OUTPUT_YELLOW = "FFF2B3"
OUTPUT_TEXT = "0B142A"
OUTPUT_MUTED = "516079"
OUTPUT_BORDER = "D9E4F2"
OUTPUT_WHITE = "FFFFFF"

THIN_SIDE = Side(style="thin", color=OUTPUT_BORDER)
SOFT_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def _sheet_title_block(ws, title: str, subtitle: str, end_col: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
    title_cell = ws.cell(1, 1)
    title_cell.value = title
    title_cell.fill = PatternFill("solid", fgColor=OUTPUT_NAVY)
    title_cell.font = Font(name="Aptos", size=17, bold=True, color=OUTPUT_WHITE)
    title_cell.alignment = Alignment(horizontal="left", vertical="center")

    subtitle_cell = ws.cell(2, 1)
    subtitle_cell.value = subtitle
    subtitle_cell.fill = PatternFill("solid", fgColor=OUTPUT_PALE_BLUE)
    subtitle_cell.font = Font(name="Aptos", size=10, italic=True, color=OUTPUT_MUTED)
    subtitle_cell.alignment = Alignment(horizontal="left", vertical="center")

    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 21


def _style_label_value_row(label_cell, value_cell) -> None:
    label_cell.fill = PatternFill("solid", fgColor=OUTPUT_YELLOW)
    label_cell.font = Font(name="Aptos", size=10, bold=True, color=OUTPUT_TEXT)
    label_cell.alignment = Alignment(horizontal="left", vertical="center")
    label_cell.border = SOFT_BORDER

    value_cell.fill = PatternFill("solid", fgColor=OUTPUT_WHITE)
    value_cell.font = Font(name="Aptos", size=10, color=OUTPUT_TEXT)
    value_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    value_cell.border = SOFT_BORDER


def _style_table_header(ws, row_idx: int, labels: Sequence[str], fill: str = OUTPUT_BLUE_DARK) -> None:
    for col_idx, label in enumerate(labels, start=1):
        cell = ws.cell(row_idx, col_idx)
        cell.value = label
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.font = Font(name="Aptos", size=10, bold=True, color=OUTPUT_WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = SOFT_BORDER
    ws.row_dimensions[row_idx].height = 22


def _style_wrapped_row(cell, fill: str = OUTPUT_WHITE, bold: bool = False, muted: bool = False) -> None:
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.font = Font(
        name="Aptos",
        size=10.5,
        bold=bold,
        color=OUTPUT_MUTED if muted else OUTPUT_TEXT,
    )
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    cell.border = SOFT_BORDER


def _estimate_row_height(values: Sequence[Optional[str]], chars_per_line: int = 55, base: int = 18) -> int:
    max_lines = 1
    for value in values:
        if not value:
            continue
        text = str(value)
        line_count = 0
        for part in text.splitlines() or [""]:
            part_len = max(len(part), 1)
            line_count += max(1, (part_len // chars_per_line) + (1 if part_len % chars_per_line else 0))
        max_lines = max(max_lines, line_count)
    return max(base, min(120, max_lines * 15))


def _text_parameter_names(opt: Optional[AnswerOption]) -> set[str]:
    if not opt:
        return set()
    params: set[str] = set()
    if opt.parameter and (opt.preset or "").strip().lower() in TEXT_MARKERS:
        params.add(opt.parameter)
    for param, preset in opt.data_points:
        if param and (preset or "").strip().lower() in TEXT_MARKERS:
            params.add(param)
    return params


def build_review_rows(
    history: List[Tuple[str, str, List[Tuple[str, str]]]],
    selection_map: Dict[str, str],
) -> List[Dict[str, object]]:
    questions = get_questions()
    rows: List[Dict[str, object]] = []
    question_rows: Dict[str, Dict[str, object]] = {}

    for qid, answer_id, entries in history:
        qnode = questions.get(qid)
        if not qnode:
            continue
        opt = next((o for o in qnode.answers if o.answer_id == answer_id), None)
        question_key = qid
        if question_key not in question_rows:
            question_text = substitute_placeholders(qnode.text, selection_map).strip()
            record = {
                "question": question_text,
                "answers": [],
                "notes": [],
            }
            question_rows[question_key] = record
            rows.append(record)
        else:
            record = question_rows[question_key]

        free_text = extract_free_text(entries, opt).strip()
        if (qnode.type_of_answer or "").lower() == "text":
            if free_text:
                record["answers"].append(free_text)
        else:
            answer_text = opt.text.strip() if opt else ""
            if answer_text:
                record["answers"].append(answer_text)
            if free_text:
                record["notes"].append(free_text)

    for item in rows:
        unique_answers = []
        seen_answers = set()
        for answer in item["answers"]:
            if answer and answer not in seen_answers:
                unique_answers.append(answer)
                seen_answers.add(answer)
        item["answers"] = unique_answers

        unique_notes = []
        seen_notes = set()
        for note in item["notes"]:
            if note and note not in seen_notes:
                unique_notes.append(note)
                seen_notes.add(note)
        item["notes"] = unique_notes
    return rows


def build_structured_parameter_rows(
    history: List[Tuple[str, str, List[Tuple[str, str]]]],
    selection_map: Dict[str, str],
) -> List[Dict[str, str]]:
    questions = get_questions()
    rows: List[Dict[str, str]] = []
    for qid, answer_id, entries in history:
        qnode = questions.get(qid)
        if not qnode:
            continue
        opt = next((o for o in qnode.answers if o.answer_id == answer_id), None)
        topic = qnode.displayed_topic or "Questionnaire"
        source_question = f"{qid} - {substitute_placeholders(qnode.text, selection_map).strip()}"
        text_params = _text_parameter_names(opt)

        for parameter, value in entries:
            if not parameter:
                continue
            clean_value = (value or "").strip()
            if not clean_value:
                continue

            value_type = "Structured preset"
            comment = ""
            if (qnode.type_of_answer or "").lower() == "text" or parameter in text_params:
                value_type = "Free text"
                if opt and (qnode.type_of_answer or "").lower() != "text":
                    comment = t("Entered after selecting: {answer}", answer=opt.text)
            elif opt and clean_value == opt.stored_text().strip():
                value_type = "Selected answer"
            elif opt:
                comment = t("Selected answer: {answer}", answer=opt.text)

            rows.append(
                {
                    "parameter": parameter,
                    "value": clean_value,
                    "source_question": source_question,
                    "value_type": value_type,
                    "comment": comment,
                }
            )
    return rows


def populate_review_sheet(
    ws,
    history: List[Tuple[str, str, List[Tuple[str, str]]]],
    selection_map: Dict[str, str],
    exported_at: str,
) -> None:
    ws.title = t("Questionnaire review")
    ws.sheet_view.showGridLines = False
    _sheet_title_block(
        ws,
        t("ELSC Questionnaire Results"),
        t("Readable review export · Generated on {exported_at}", exported_at=exported_at),
        3,
    )

    snapshot = [
        ("Commissioner", selection_map.get("Commissioner") or selection_map.get("LCACommissioner") or "—"),
        ("Assessment standard", selection_map.get("Assessment standard") or selection_map.get("Assessment standard (AS)") or "—"),
        ("Object of analysis", selection_map.get("Object of analysis") or "—"),
        ("Type of report", selection_map.get("Type of report") or "—"),
        ("Audience", selection_map.get("Audience") or "—"),
        ("Exported", exported_at),
    ]
    snapshot = [(t(label), display_value(label, value)) for label, value in snapshot]

    ws.cell(4, 1, t("Study snapshot"))
    ws.cell(4, 1).font = Font(name="Aptos", size=11, bold=True, color=OUTPUT_TEXT)
    row_idx = 5
    for left, right in zip(snapshot[0::2], snapshot[1::2]):
        ws.cell(row_idx, 1, left[0])
        ws.cell(row_idx, 2, left[1])
        _style_label_value_row(ws.cell(row_idx, 1), ws.cell(row_idx, 2))
        ws.cell(row_idx, 3, right[0])
        ws.cell(row_idx, 4, right[1])
        _style_label_value_row(ws.cell(row_idx, 3), ws.cell(row_idx, 4))
        row_idx += 1

    row_idx += 1
    _style_table_header(ws, row_idx, [t("Question"), t("Answer"), t("Additional note")], fill=OUTPUT_BLUE_DARK)
    row_idx += 1
    for item in build_review_rows(history, selection_map):
        question_text = item["question"]
        answer_text = "\n".join(item["answers"]) if item["answers"] else "—"
        note_text = "\n".join(item["notes"]) if item["notes"] else ""

        ws.cell(row_idx, 1, question_text)
        ws.cell(row_idx, 2, answer_text)
        ws.cell(row_idx, 3, note_text)
        _style_wrapped_row(ws.cell(row_idx, 1), fill=OUTPUT_SOFT_BG, bold=True)
        _style_wrapped_row(ws.cell(row_idx, 2), fill=OUTPUT_WHITE)
        _style_wrapped_row(ws.cell(row_idx, 3), fill=OUTPUT_SOFT_BG, muted=not bool(note_text))
        ws.row_dimensions[row_idx].height = _estimate_row_height([question_text, answer_text, note_text], chars_per_line=48)
        row_idx += 1

    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 42
    ws.column_dimensions["C"].width = 34
    ws.column_dimensions["D"].width = 28
    ws.freeze_panes = "A5"


def populate_parameter_sheet(
    ws,
    history: List[Tuple[str, str, List[Tuple[str, str]]]],
    selection_map: Dict[str, str],
    exported_at: str,
) -> None:
    ws.title = t("Structured parameters")
    ws.sheet_view.showGridLines = False
    _sheet_title_block(
        ws,
        t("ELSC Structured Parameters"),
        t("Structured summary for later review and reuse · Generated on {exported_at}", exported_at=exported_at),
        5,
    )

    ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=5)
    expl = ws.cell(4, 1)
    expl.value = t("This sheet summarizes the structured parameters captured from the questionnaire together with their source question and value type.")
    expl.fill = PatternFill("solid", fgColor=OUTPUT_PALE_BLUE)
    expl.font = Font(name="Aptos", size=10, color=OUTPUT_TEXT)
    expl.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    expl.border = SOFT_BORDER
    ws.row_dimensions[4].height = 32

    header_row = 6
    _style_table_header(
        ws,
        header_row,
        [t(label) for label in ["Parameter", "Selected value", "Source question", "Value type", "Comment"]],
    )

    row_idx = header_row + 1
    for row in build_structured_parameter_rows(history, selection_map):
        values = [
            row["parameter"],
            row["value"],
            row["source_question"],
            row["value_type"],
            row["comment"],
        ]
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row_idx, col_idx, value)
            fill = OUTPUT_SOFT_BG if col_idx in {1, 4} else OUTPUT_WHITE
            _style_wrapped_row(cell, fill=fill)
        ws.row_dimensions[row_idx].height = _estimate_row_height(values, chars_per_line=36)
        row_idx += 1

    for col, width in zip(["A", "B", "C", "D", "E"], [28, 32, 54, 18, 28]):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A7"
    ws.auto_filter.ref = f"A6:E{max(6, row_idx - 1)}"


def build_export_workbook(
    history: List[Tuple[str, str, List[Tuple[str, str]]]],
    selection_map: Dict[str, str],
    exported_at: str,
) -> Workbook:
    workbook = Workbook()
    sheet = workbook.active
    populate_review_sheet(sheet, history, selection_map, exported_at)
    param_sheet = workbook.create_sheet("Selections")
    populate_parameter_sheet(param_sheet, history, selection_map, exported_at)
    return workbook


def slugify_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", value).strip("_")
    return cleaned or "Commissioner"


def substitute_placeholders(text: Optional[str], selection_map: Dict[str, str]) -> str:
    if not text:
        return ""
    def repl(match: re.Match[str]) -> str:
        key = match.group(1)
        value = selection_map.get(key)
        return display_value(key, value) if value is not None else match.group(0)
    return re.sub(r"\[([^\[\]]+)\]", repl, text)


def format_rich_text(text: Optional[str]) -> str:
    if not text:
        return ""
    value = str(text)
    value = re.sub(r"\*([^*]+)\*", r"<strong>\1</strong>", value)
    value = re.sub(r"_([^_]+)_", r"<em>\1</em>", value)
    return value


def intro_markdown_path() -> Path:
    if get_language() == "fr":
        return APP_DIR / "intro_FR.md"
    return INTRO_MARKDOWN_PATH


def intro_page_available() -> bool:
    if not intro_markdown_path().exists():
        return False
    try:
        return bool(intro_markdown_path().read_text(encoding="utf-8").strip())
    except OSError:
        return False


def _intro_inline_html(text: str) -> str:
    value = html.escape(text)
    value = re.sub(
        r"\[([^\]]+)\]\(([^)]+)\)",
        lambda m: (
            f'<a href="{html.escape(m.group(2), quote=True)}" target="_blank" rel="noopener noreferrer">'
            f"{m.group(1)}</a>"
        ),
        value,
    )
    value = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", value)
    value = re.sub(r"\*([^*\n]+)\*", r"<em>\1</em>", value)
    value = re.sub(r"_([^_\n]+)_", r"<em>\1</em>", value)
    value = re.sub(r"`([^`\n]+)`", r"<code>\1</code>", value)
    return value


def _intro_asset_url(src: str) -> str:
    cleaned = src.strip()
    if cleaned.startswith(("http://", "https://", "/")):
        return cleaned
    return url_for("intro_asset", filename=cleaned)


def load_intro_content() -> Dict[str, object]:
    default = {"title": "ELSC", "blocks": []}
    if not intro_page_available():
        return default

    lines = intro_markdown_path().read_text(encoding="utf-8").splitlines()
    title = "ELSC"
    blocks: List[Dict[str, str]] = []
    paragraph: List[str] = []
    bullets: List[str] = []
    quotes: List[str] = []
    title_consumed = False

    def flush_paragraph() -> None:
        nonlocal paragraph
        if paragraph:
            blocks.append({"kind": "paragraph", "html": _intro_inline_html(" ".join(paragraph))})
            paragraph = []

    def flush_bullets() -> None:
        nonlocal bullets
        if bullets:
            items = "".join(f"<li>{_intro_inline_html(item)}</li>" for item in bullets)
            blocks.append({"kind": "list", "html": f"<ul>{items}</ul>"})
            bullets = []

    def flush_quotes() -> None:
        nonlocal quotes
        if quotes:
            blocks.append({"kind": "quote", "html": _intro_inline_html(" ".join(quotes))})
            quotes = []

    def flush_all() -> None:
        flush_paragraph()
        flush_bullets()
        flush_quotes()

    for raw_line in lines:
        line = raw_line.rstrip()
        stripped = line.strip()
        image_match = re.fullmatch(r"!\[(.*?)\]\(([^)]+)\)", stripped)

        if not stripped:
            flush_all()
            continue
        if stripped == "---":
            flush_all()
            blocks.append({"kind": "divider", "html": ""})
            continue
        if image_match:
            flush_all()
            alt_text = image_match.group(1).strip()
            src = image_match.group(2).strip()
            blocks.append(
                {
                    "kind": "image",
                    "src": _intro_asset_url(src),
                    "alt": alt_text or t("Intro figure"),
                    "caption": alt_text,
                }
            )
            continue
        if stripped.startswith("# "):
            flush_all()
            heading_text = stripped[2:].strip()
            if not title_consumed:
                title = heading_text or title
                title_consumed = True
            else:
                blocks.append({"kind": "heading", "level": "1", "html": _intro_inline_html(heading_text)})
            continue
        if stripped.startswith("## "):
            flush_all()
            blocks.append({"kind": "heading", "level": "2", "html": _intro_inline_html(stripped[3:].strip())})
            continue
        if stripped.startswith("### "):
            flush_all()
            blocks.append({"kind": "heading", "level": "3", "html": _intro_inline_html(stripped[4:].strip())})
            continue
        if stripped.startswith("- "):
            flush_paragraph()
            flush_quotes()
            bullets.append(stripped[2:].strip())
            continue
        if stripped.startswith("> "):
            flush_paragraph()
            flush_bullets()
            quotes.append(stripped[2:].strip())
            continue
        paragraph.append(stripped)

    flush_all()
    return {"title": title, "blocks": blocks}


def group_intro_sections(blocks: Sequence[Dict[str, str]]) -> List[Dict[str, object]]:
    sections: List[Dict[str, object]] = []
    current_heading: Optional[str] = None
    current_blocks: List[Dict[str, str]] = []

    def flush_section() -> None:
        nonlocal current_heading, current_blocks
        if current_heading or current_blocks:
            sections.append({"kind": "section", "heading": current_heading, "blocks": list(current_blocks)})
        current_heading = None
        current_blocks = []

    for block in blocks:
        if block["kind"] == "divider":
            flush_section()
            sections.append({"kind": "divider"})
            continue
        if block["kind"] == "heading" and block.get("level") == "2":
            flush_section()
            current_heading = block.get("html", "")
            continue
        current_blocks.append(block)

    flush_section()
    return sections


def _sanitize_id(value: str) -> str:
    return "".join(ch if ch.isalnum() else "_" for ch in value)


def _escape_label(text: Optional[str]) -> str:
    if not text:
        return ""
    return str(text).replace("\\", "\\\\").replace('"', '\\"')


def compute_question_depths(start_qid: str, questions: Dict[str, QuestionNode]) -> Dict[str, int]:
    depths: Dict[str, int] = {}
    queue: List[Tuple[str, int]] = [(start_qid, 0)]
    while queue:
        qid, depth = queue.pop(0)
        if qid in depths:
            continue
        depths[qid] = depth
        question = questions.get(qid)
        if not question:
            continue
        for option in question.answers:
            if option.next_qid and option.next_qid not in depths:
                queue.append((option.next_qid, depth + 1))
    return depths


def compute_reachable_questions(start_qid: str, presets: set[str]) -> set[str]:
    visited: set[str] = set()
    queue: List[str] = [start_qid]
    while queue:
        qid = queue.pop(0)
        if qid in visited:
            continue
        q = questions.get(qid)
        if not q:
            continue
        if q.exclude_presets & presets:
            continue
        visited.add(qid)
        default_next = q.default_next_qid()
        if default_next:
            queue.append(default_next)
        for opt in q.answers:
            if opt.exclude_presets & presets:
                continue
            if opt.next_qid:
                queue.append(opt.next_qid)
    return visited


def compute_path_length(start_qid: str, chosen_answers: Dict[str, str], presets: set[str]) -> int:
    count = 0
    visited: set[str] = set()
    current = start_qid
    while current and current not in visited:
        visited.add(current)
        q = questions.get(current)
        if not q:
            break
        if q.exclude_presets & presets:
            current = q.default_next_qid()
            continue
        count += 1
        next_qid: Optional[str] = None
        sel_answer = chosen_answers.get(current)
        if sel_answer:
            opt = next((o for o in q.answers if o.answer_id == sel_answer), None)
            if opt:
                next_qid = opt.next_qid or q.default_next_qid()
        if not next_qid:
            next_qid = q.default_next_qid()
        current = next_qid
    return max(count, 1)


def compute_active_path(start_qid: str, chosen_answers: Dict[str, str], presets: set[str]) -> List[str]:
    path: List[str] = []
    visited: set[str] = set()
    current = start_qid
    while current and current not in visited:
        visited.add(current)
        q = questions.get(current)
        if not q:
            break
        if q.exclude_presets & presets:
            current = q.default_next_qid()
            continue
        path.append(current)
        next_qid: Optional[str] = None
        sel_answer = chosen_answers.get(current)
        if sel_answer:
            opt = next((o for o in q.answers if o.answer_id == sel_answer), None)
            if opt:
                next_qid = opt.next_qid or q.default_next_qid()
        else:
            next_ids = {opt.next_qid for opt in q.answers if opt.next_qid}
            if len(next_ids) > 1:
                break
        if not next_qid:
            next_qid = q.default_next_qid()
        current = next_qid
    return path


def build_decision_tree_dot(
    questions: Dict[str, QuestionNode],
    history: List[Tuple[str, str, List[Tuple[str, str]]]],
    current_qid: Optional[str],
    question_depths: Dict[str, int],
) -> str:
    question_fill = "#e6edfa"
    question_fill_active = "#7896d9"
    answer_fill = "#e8f2ff"
    answer_fill_active = "#9cc3ff"
    question_border = "#325184"
    answer_border = "#2f6db3"
    edge_default = "#9fb3d1"
    edge_active = "#1f6db7"
    param_fill = "#fde8e8"
    param_fill_active = "#f8b4b4"
    param_edge = "#c0392b"

    highlighted_questions: set[str] = set()
    highlighted_answers: set[str] = set()
    q_to_a_path: set[Tuple[str, str]] = set()
    a_to_q_path: set[Tuple[str, str]] = set()
    parameter_nodes: List[Tuple[str, str]] = []
    parameter_edges: List[Tuple[str, str]] = []

    for qid, answer_id, _ in history:
        highlighted_questions.add(qid)
        question = questions.get(qid)
        if question:
            option = next((opt for opt in question.answers if opt.answer_id == answer_id), None)
            if option:
                highlighted_answers.add(answer_id)
                q_to_a_path.add((qid, answer_id))
                if option.next_qid:
                    highlighted_questions.add(option.next_qid)
                    a_to_q_path.add((answer_id, option.next_qid))

    if current_qid:
        highlighted_questions.add(current_qid)

    visible_questions = set(questions.keys())

    lines = [
        "digraph DecisionTree {",
        '  rankdir=LR;',
        '  splines=true;',
        '  graph [fontname="Helvetica"];',
        '  node [fontname="Helvetica"];',
        '  edge [fontname="Helvetica"];',
    ]

    for question in questions.values():
        if question.question_id not in visible_questions:
            continue
        q_node_id = f'Q_{_sanitize_id(question.question_id)}'
        is_active_q = question.question_id in highlighted_questions
        fill = question_fill_active if is_active_q else question_fill
        lines.append(
            f'  {q_node_id} [id="{q_node_id}", shape=rectangle, style=filled, fillcolor="{fill}", color="{question_border}", penwidth=1.6, label="{_escape_label(f"{question.question_id}: {question.text}")}"];'
        )
        for option in question.answers:
            a_node_id = f'A_{_sanitize_id(option.answer_id)}'
            is_active_a = option.answer_id in highlighted_answers
            answer_fill = answer_fill_active if is_active_a else answer_fill
            label = f"{option.answer_id}: {option.text}"
            lines.append(
                f'  {a_node_id} [id="{a_node_id}", shape=diamond, style=filled, fillcolor="{answer_fill}", color="{answer_border}", penwidth=1.6, label="{_escape_label(label)}"];'
            )
            edge_is_active = (question.question_id, option.answer_id) in q_to_a_path
            edge_color = edge_active if edge_is_active else edge_default
            lines.append(
                f'  {q_node_id} -> {a_node_id} [color="{edge_color}", penwidth={2.4 if edge_is_active else 1.2}];'
            )
            if option.next_qid and option.next_qid in visible_questions:
                next_node_id = f'Q_{_sanitize_id(option.next_qid)}'
                edge_is_active = (option.answer_id, option.next_qid) in a_to_q_path
                edge_color = edge_active if edge_is_active else edge_default
                lines.append(
                    f'  {a_node_id} -> {next_node_id} [color="{edge_color}", penwidth={2.4 if edge_is_active else 1.2}, arrowhead=normal];'
                )
            if option.answer_id in highlighted_answers:
                for param, preset in option.data_points:
                    if not param or not preset:
                        continue
                    param_id = f'P_{_sanitize_id(option.answer_id)}_{_sanitize_id(param)}'
                    label = f"{param}: {display_value(param, preset)}"
                    parameter_nodes.append((param_id, label))
                    parameter_edges.append((a_node_id, param_id))

    for node_id, label in parameter_nodes:
        lines.append(
            f'  {node_id} [shape=box, style="filled,dashed", fillcolor="{param_fill_active}", color="{param_edge}", penwidth=1.2, label="{_escape_label(label)}"];'
        )
    for answer_node, param_node in parameter_edges:
        lines.append(
            f'  {answer_node} -> {param_node} [style=dashed, color="{param_edge}", arrowhead=none, penwidth=1.2];'
        )

    lines.append("}")
    return "\n".join(lines)


def render_dot_to_svg(dot_source: str) -> Optional[str]:
    try:
        proc = subprocess.run(
            ["dot", "-Tsvg"],
            input=dot_source.encode("utf-8"),
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            check=True,
        )
        return proc.stdout.decode("utf-8")
    except Exception as exc:
        print("Failed to render DOT:", exc)
        return None


def load_questionnaire(path: Path) -> Tuple[str, Dict[str, QuestionNode], List[str]]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    sheet = workbook["Initial_set_of_questions"]

    headers = [cell for cell in next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))]
    header_index = {name: idx for idx, name in enumerate(headers)}

    def get(row: Sequence[str | None], column: str) -> Optional[str]:
        idx = header_index.get(column)
        if idx is None:
            return None
        value = row[idx]
        if value is None:
            return None
        text = str(value).strip()
        return text or None

    questions: Dict[str, QuestionNode] = {}
    current_question: QuestionNode | None = None
    start_qid: Optional[str] = None
    last_option: AnswerOption | None = None
    question_order: List[str] = []

    for row in sheet.iter_rows(min_row=2, values_only=True):
        if not any(row):
            continue

        qid = get(row, "Q_ID")
        question_text = get(row, "Question")
        message_for_text = get(row, "Message_for_Text")
        info_box = get(row, "Information_on_questionnaire")
        displayed_topic = get(row, "Displayed_Topic")
        info_on_displayed_topic = get(row, "Information_on_Displayed_Topic")
        displayed_parameters = parse_displayed_parameters(get(row, "Displayed_Parameters"))
        report_terms = parse_report_terms(get(row, "Report_Knowledge_Graph"))
        answer_id = get(row, "A_ID")
        answer_text = get(row, "Possible_answer")
        next_qid = normalize_qid(get(row, "Next Q_ID"))
        type_of_answer_raw = get(row, "Type_of_answer")
        raw_lower = (type_of_answer_raw or "Single").strip().lower()
        if raw_lower.startswith("menu"):
            normalized_type = "menu"
        elif raw_lower.startswith("multiple") and "text" in raw_lower:
            normalized_type = "multiple_text"
        elif raw_lower.startswith("single") and "text" in raw_lower:
            normalized_type = "single_text"
        else:
            normalized_type = raw_lower
        type_of_answer = normalized_type
        parameter_name = get(row, "Parameters")
        preset_value = get(row, "Default_modelling_presets")
        exclude_answer = parse_preset_list(get(row, "Exclude_Answer_if_Default_modelling_presets"))
        exclude_question = parse_preset_list(get(row, "Exclude_Question_if_Default_modelling_presets"))
        warning_text = get(row, "Warning_message_Answer_if_Default_modelling_presets")

        if qid:
            question_order.append(qid)
            order_index = len(question_order) - 1
            question_displayed = displayed_parameters if not answer_id else []
            current_question = QuestionNode(
                question_id=qid,
                text=question_text or qid,
                type_of_answer=type_of_answer,
                aggregate_range=type_of_answer_raw if raw_lower.startswith("aggregate") else None,
                message_for_text=message_for_text,
                info_box=info_box,
                displayed_topic=displayed_topic,
                info_on_displayed_topic=info_on_displayed_topic,
                displayed_parameters=question_displayed,
                report_kg_terms=report_terms,
                exclude_presets=exclude_question,
                order_index=order_index,
            )
            questions[qid] = current_question
            if start_qid is None:
                start_qid = qid
            last_option = None
        elif current_question and type_of_answer_raw:
            if raw_lower.startswith("aggregate"):
                current_question.aggregate_range = type_of_answer_raw
            else:
                current_question.type_of_answer = normalized_type
            if info_box:
                current_question.info_box = info_box
            if displayed_topic:
                current_question.displayed_topic = displayed_topic
            if info_on_displayed_topic:
                current_question.info_on_displayed_topic = info_on_displayed_topic
            if report_terms:
                for term in report_terms:
                    if term not in current_question.report_kg_terms:
                        current_question.report_kg_terms.append(term)
        elif current_question:
            if info_box:
                current_question.info_box = info_box
            if displayed_topic:
                current_question.displayed_topic = displayed_topic
            if info_on_displayed_topic:
                current_question.info_on_displayed_topic = info_on_displayed_topic
            if report_terms:
                for term in report_terms:
                    if term not in current_question.report_kg_terms:
                        current_question.report_kg_terms.append(term)

        if current_question is None:
            continue

        if answer_id and answer_text:
            option = AnswerOption(
                answer_id=answer_id,
                text=answer_text,
                next_qid=next_qid or current_question.default_next_qid(),
                parameter=parameter_name,
                preset=preset_value,
                exclude_presets=exclude_answer,
                warning_message=warning_text,
                message_for_text=message_for_text,
                displayed_parameters=list(displayed_parameters) if displayed_parameters else [],
            )
            current_question.answers.append(option)
            last_option = option
        else:
            option = last_option

        if displayed_parameters:
            if option:
                for param in displayed_parameters:
                    if param not in option.displayed_parameters:
                        option.displayed_parameters.append(param)
            else:
                for param in displayed_parameters:
                    if param not in current_question.displayed_parameters:
                        current_question.displayed_parameters.append(param)

        if option and warning_text:
            option.warning_message = warning_text
        if option and message_for_text:
            option.message_for_text = message_for_text

        if option and parameter_name:
            option.data_points.append((parameter_name, preset_value))
            if option.parameter is None:
                option.parameter = parameter_name
            if option.preset is None:
                option.preset = preset_value

        if exclude_question:
            current_question.exclude_presets.update(exclude_question)
    workbook.close()

    if not start_qid or start_qid not in questions:
        raise ValueError("Unable to determine starting question.")
    return start_qid, questions, question_order


def load_parameter_targets(path: Path) -> List[str]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    sheet = workbook["Initial_set_of_questions"]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
    header_index = {name: idx for idx, name in enumerate(header_row)}
    col = header_index.get("Displayed_Parameters")
    if col is None:
        workbook.close()
        return []
    ordered: List[str] = []
    seen: set[str] = set()
    for row in sheet.iter_rows(min_row=2, values_only=True):
        value = row[col]
        if not value:
            continue
        for part in str(value).split(","):
            stripped = part.strip()
            if not stripped:
                continue
            cleaned = stripped.replace("\n", " ").strip()
            if cleaned and cleaned not in seen:
                seen.add(cleaned)
                ordered.append(cleaned)
    workbook.close()
    return ordered


start_qid, questions, question_order = load_questionnaire(WORKBOOK_PATH)
question_depths = compute_question_depths(start_qid, questions)
parameter_targets = load_parameter_targets(WORKBOOK_PATH)
report_kg_data = load_report_kg_data(WORKBOOK_PATH) if ENABLE_REPORT_KG else None

# The English file owns the logic. Validate all non-display fields before enabling FR.
validate_workbook_pair(WORKBOOK_PATH, FRENCH_WORKBOOK_PATH)
fr_start_qid, french_questions, fr_order = load_questionnaire(FRENCH_WORKBOOK_PATH)
if fr_start_qid != start_qid or fr_order != question_order:
    raise ValueError("EN/FR questionnaire order or starting question differs.")
display_values_fr: Dict[Tuple[str, str], str] = {}
controlled_values: set[Tuple[str, str]] = set()
for qid, french_question in french_questions.items():
    canonical_question = questions[qid]
    for option, canonical in zip(french_question.answers, canonical_question.answers):
        option.canonical_text = canonical.text
        if canonical.parameter and canonical.preset and canonical.preset.strip().lower() not in TEXT_MARKERS:
            # A preset's short display label follows its option, never user-entered text.
            display_values_fr[(canonical.parameter, canonical.preset)] = option.text.split("\n", 1)[0].strip()
        for parameter, preset in canonical.data_points:
            if parameter and preset and preset.strip().lower() not in TEXT_MARKERS:
                controlled_values.add((parameter, preset))
                if preset == canonical.text or preset == canonical.preset:
                    display_values_fr.setdefault((parameter, preset), option.text.split("\n", 1)[0].strip())


def get_questions() -> Dict[str, QuestionNode]:
    return french_questions if get_language() == "fr" else questions


def display_value(parameter: str, value: str) -> str:
    if get_language() == "fr":
        # A free-text answer can happen to match a controlled value. Keep it literal.
        for qid, answer_id, entries in reversed(session.get("history", [])):
            if any(param == parameter and val == value for param, val in entries):
                qnode = questions.get(qid)
                option = next((opt for opt in qnode.answers if opt.answer_id == answer_id), None) if qnode else None
                if option:
                    points = option.data_points or [(option.parameter, option.preset)]
                    if (qnode.type_of_answer or "").lower() == "text" or any(param == parameter and (preset or "").strip().lower() in TEXT_MARKERS for param, preset in points):
                        return value
                break
        translated = display_values_fr.get((parameter, value))
        if translated is not None:
            return translated
        if (parameter, value) in controlled_values:
            return t(value)
    return value


@app.context_processor
def language_context():
    return {"t": t, "language": get_language(), "display_value": display_value}


@app.route("/language", methods=["POST"])
def set_language():
    language = request.form.get("language")
    if language not in SUPPORTED_LANGUAGES:
        return Response(t("Invalid language."), status=400)
    session["language"] = language
    # Fixed destinations avoid redirects to arbitrary user-supplied URLs.
    destination = "intro" if request.form.get("page") == "intro" else "questionnaire"
    return redirect(url_for(destination))

def reset_session() -> None:
    intro_seen = session.get("intro_seen", False)
    language = get_language()
    session.clear()
    session["language"] = language
    session["current_qid"] = start_qid
    session["history"] = []
    session["nav_index"] = -1
    session["answers_log"] = []
    session["presets"] = []
    session["show_tree"] = False
    session["show_params"] = False
    session["show_report"] = False
    session["is_admin"] = False
    session["intro_seen"] = intro_seen
    session["saved_results_path"] = None
    session["saved_results_name"] = None
    session["last_report_term"] = None


def get_current_question():
    questions = get_questions()
    qid = session.get("current_qid")
    is_admin = bool(session.get("is_admin", False))
    while qid:
        question = questions.get(qid)
        if question is None:
            return None
        selected_presets = set(session.get("presets", []))
        if not is_admin and question.exclude_presets & selected_presets:
            qid = question.default_next_qid()
            session["current_qid"] = qid
            continue
        available = [
            opt
            for opt in question.answers
            if not (opt.exclude_presets & selected_presets)
        ]
        if available or is_admin:
            return question
        qid = question.default_next_qid()
        session["current_qid"] = qid
    return None


def parse_aggregated_range(type_text: str) -> Optional[Tuple[str, str]]:
    if not type_text:
        return None
    lower = type_text.lower().strip()
    if not lower.startswith("aggregated") and not lower.startswith("aggregate"):
        return None
    clean = type_text.replace("}", "]")
    if "[" not in clean or "]" not in clean:
        return None
    inner = clean[clean.find("[")+1:clean.rfind("]")]
    if "-" not in inner:
        return None, inner.strip()
    start, end = inner.split("-", 1)
    return start.strip(), end.strip()


def collect_aggregated_chain(start_question: QuestionNode, stop_at_menu: bool = True) -> List[QuestionNode]:
    questions = get_questions()
    parsed = parse_aggregated_range(start_question.aggregate_range or start_question.type_of_answer)
    if not parsed:
        return [start_question]
    _, end_qid = parsed
    chain: List[QuestionNode] = []
    seen: set[str] = set()
    queue: list[str] = [start_question.question_id]
    selected_presets = set(session.get("presets", []))
    is_admin = bool(session.get("is_admin", False))
    while queue:
        current_qid = queue.pop(0)
        if current_qid in seen:
            continue
        seen.add(current_qid)
        q = questions.get(current_qid)
        if not q:
            continue
        if not is_admin and q.exclude_presets & selected_presets:
            continue
        chain.append(q)
        # Stop expanding if we reached the aggregated end or if we intentionally stop at the first menu
        if current_qid == end_qid:
            continue
        if stop_at_menu and (q.type_of_answer or "").startswith("menu"):
            continue
        next_ids: set[str] = set()
        default_next = q.default_next_qid()
        if default_next:
            next_ids.add(default_next)
        for opt in q.answers:
            if opt.next_qid:
                next_ids.add(opt.next_qid)
        ordered_next: list[str] = []
        if default_next:
            ordered_next.append(default_next)
        for nid in sorted(next_ids):
            if nid not in ordered_next:
                ordered_next.append(nid)
        queue.extend(ordered_next)
    # If the aggregate end is known but not reached (e.g., missing default), force-include it
    if end_qid and end_qid not in seen and end_qid in questions:
        chain.append(questions[end_qid])
    return chain


@app.route("/", methods=["GET", "POST"])
def questionnaire():
    questions = get_questions()
    if request.method == "GET" and intro_page_available() and not session.get("intro_seen", False):
        return redirect(url_for("intro"))
    if "current_qid" not in session:
        reset_session()
    if "show_tree" not in session:
        session["show_tree"] = False
    if "show_params" not in session:
        session["show_params"] = False
    if "show_report" not in session:
        session["show_report"] = False
    if not ENABLE_REPORT_KG:
        session["show_report"] = False

    if request.method == "POST":
        action = request.form.get("action")
        if action == "reset":
            reset_session()
            return redirect(url_for("questionnaire", reset="1"))
        if action == "jump_topic":
            topic_key = normalize_topic_key(request.form.get("topic_key"))
            if topic_key:
                target_qid = next(
                    (
                        qid
                        for qid in question_order
                        if normalize_topic_key(questions[qid].displayed_topic) == topic_key
                    ),
                    None,
                )
                if target_qid:
                    history = session.get("history", [])
                    chosen_map = {qid: ans for qid, ans, _ in history}
                    presets = set(session.get("presets", []))
                    active_path = set(compute_active_path(start_qid, chosen_map, presets))
                    if target_qid in active_path:
                        session["current_qid"] = target_qid
                        for idx, entry in enumerate(history):
                            if entry[0] == target_qid:
                                session["nav_index"] = idx
                                break
                    else:
                        session["error"] = t("Complete earlier steps to unlock this topic.")
            return redirect(url_for("questionnaire"))
        if action == "toggle_tree":
            session["show_tree"] = not session.get("show_tree", False)
            return redirect(url_for("questionnaire"))
        if action == "toggle_report":
            if ENABLE_REPORT_KG:
                session["show_report"] = not session.get("show_report", False)
            else:
                session["show_report"] = False
            return redirect(url_for("questionnaire"))
        if action == "toggle_params":
            session["show_params"] = not session.get("show_params", False)
            return redirect(url_for("questionnaire"))
        if action == "admin_jump":
            if not session.get("is_admin", False):
                session["error"] = t("Admin navigation is not available for this user.")
                return redirect(url_for("questionnaire"))
            target_qid = normalize_qid(request.form.get("admin_qid"))
            if target_qid in questions:
                session["current_qid"] = target_qid
                session["nav_index"] = len(session.get("history", [])) - 1
            else:
                session["error"] = t("Admin target question not found.")
            return redirect(url_for("questionnaire"))

        if action == "back":
            current_qid = session.get("current_qid", start_qid)
            if current_qid == start_qid and intro_page_available():
                session["current_qid"] = start_qid
                session["nav_index"] = -1
                return redirect(url_for("intro"))
            history = session.get("history", [])
            if history:
                nav_index = session.get("nav_index", len(history) - 1)
                if nav_index is None or nav_index >= len(history):
                    nav_index = len(history) - 1
                elif 0 <= nav_index < len(history) and history[nav_index][0] == current_qid:
                    nav_index -= 1
                if nav_index < 0:
                    session["current_qid"] = start_qid
                    session["nav_index"] = -1
                    if intro_page_available():
                        return redirect(url_for("intro"))
                else:
                    session["current_qid"] = history[nav_index][0]
                    session["nav_index"] = nav_index
            elif get_current_question() and get_current_question().question_id == start_qid and intro_page_available():
                return redirect(url_for("intro"))
            return redirect(url_for("questionnaire"))

        if action in {"save_results", "download"}:
            answers_log = session.get("answers_log", [])
            if not answers_log:
                session["error"] = t("No selections to save.")
                return redirect(url_for("questionnaire"))
            export_dt = current_zurich_datetime()
            timestamp = export_dt.strftime("%Y%m%d_%H%M%S")
            exported_at = format_zurich_timestamp(export_dt)
            selection_map = {param: value for param, value in answers_log}
            commissioner = selection_map.get("Commissioner") or selection_map.get("LCACommissioner") or "Commissioner"
            commissioner_slug = slugify_filename(str(commissioner))
            filename = f"{commissioner_slug}_{timestamp}.xlsx"
            workbook = build_export_workbook(
                session.get("history", []),
                selection_map,
                exported_at,
            )

            if action == "save_results":
                save_path = USER_OUTPUTS_DIR / filename
                workbook.save(save_path)
                session["saved_results_path"] = str(save_path)
                session["saved_results_name"] = filename
                session["message"] = t("Thank you! Your answers have been saved on the server as {filename}.", filename=filename)
                return redirect(url_for("questionnaire"))
            export_stream = io.BytesIO()
            workbook.save(export_stream)
            export_stream.seek(0)
            return send_file(
                export_stream,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                as_attachment=True,
                download_name=filename,
            )

        question = get_current_question()
        if question is None:
            session["error"] = t("Question not found.")
            return redirect(url_for("questionnaire"))

        answers_log = session.get("answers_log", [])
        selection_map = {param: value for param, value in answers_log}
        presets = session.get("presets", [])
        history = session.get("history", [])
        last_report_term = None
        nav_index = session.get("nav_index", len(history) - 1)
        if nav_index is not None and nav_index < len(history) - 1:
            trim = history[nav_index + 1 :]
            for _, _, entries in trim:
                for param, value in entries:
                    try:
                        answers_log.remove((param, value))
                    except ValueError:
                        pass
                    if value in presets:
                        presets.remove(value)
            history = history[: nav_index + 1]
            session["history"] = history
            session["answers_log"] = answers_log
            session["presets"] = presets
            session["chain_stack"] = []

        chain_full = collect_aggregated_chain(question, stop_at_menu=False)
        menu_q = next((q for q in chain_full if (q.type_of_answer or "").startswith("menu")), None)
        branch_map: Dict[str, List[str]] = {}
        if menu_q:
            parsed = parse_aggregated_range(question.aggregate_range or question.type_of_answer)
            end_qid = parsed[1] if parsed else None
            for opt in menu_q.answers:
                path_list: List[str] = []
                next_id = opt.next_qid
                visited: set[str] = set()
                while next_id and next_id not in visited:
                    visited.add(next_id)
                    qn = questions.get(next_id)
                    if not qn:
                        break
                    path_list.append(qn.question_id)
                    if end_qid and next_id == end_qid:
                        break
                    next_id = qn.default_next_qid()
                branch_map[opt.answer_id] = path_list

        selected_branch_ids: set[str] = set()
        questions_to_process = chain_full
        next_qid_after_chain: Optional[str] = None

        def remove_prior_entries(qid: str) -> None:
            nonlocal history, answers_log, presets
            updated_history = []
            for entry in history:
                if entry[0] != qid:
                    updated_history.append(entry)
                    continue
                _, _, entries = entry
                for param, value in entries:
                    try:
                        answers_log.remove((param, value))
                    except ValueError:
                        pass
                    if value in presets:
                        presets.remove(value)
            history = updated_history

        # If there is a menu, validate the selection first and limit processing set
        before_menu_ids: set[str] = set()
        if menu_q:
            menu_index = chain_full.index(menu_q)
            before_menu_ids = {q.question_id for q in chain_full[:menu_index]}
            selected_menu = request.form.get(f"answer_{menu_q.question_id}")
            if not selected_menu:
                session["error"] = t("Please select an option.")
                return redirect(url_for("questionnaire"))
            selected_branch_ids = set(branch_map.get(selected_menu, []))

        for q in questions_to_process:
            q_type = (q.type_of_answer or "Single").strip().lower()

            # skip questions not in selected branch (but keep before-menu and menu itself)
            if menu_q and q.question_id not in before_menu_ids and q.question_id != menu_q.question_id:
                if selected_branch_ids and q.question_id not in selected_branch_ids:
                    continue

            if q_type.startswith("menu"):
                selected = request.form.get(f"answer_{q.question_id}")
                if not selected:
                    session["error"] = t("Please select an option.")
                    return redirect(url_for("questionnaire"))
                remove_prior_entries(q.question_id)
                if menu_q and q.question_id == menu_q.question_id:
                    selected_branch_ids = set(branch_map.get(selected, []))
                opt = next((o for o in q.answers if o.answer_id == selected), None)
                if opt:
                    fallback_points = opt.data_points or (
                        [] if not opt.parameter else [(opt.parameter, opt.preset)]
                    )
                    selection_values = [
                        (param, (preset or opt.stored_text()))
                        for param, preset in fallback_points
                        if param
                    ]
                    if not selection_values and opt.parameter:
                        selection_values = [(opt.parameter, opt.preset or opt.stored_text())]
                    entries: List[Tuple[str, str]] = []
                    for parameter, value in selection_values:
                        entries.append((parameter, value))
                        answers_log.append((parameter, value))
                        if value:
                            presets.append(value)
                    history.append((q.question_id, opt.answer_id, entries))
                    if q.report_kg_terms:
                        last_report_term = normalize_kg_key(q.report_kg_terms[-1])
                    next_qid_after_chain = opt.next_qid
                continue

            # skip branches not selected
            if menu_q and q.question_id != menu_q.question_id and selected_branch_ids and q.question_id not in selected_branch_ids:
                continue

            if q_type == "text":
                opt = q.answers[0] if q.answers else None
                if not opt:
                    continue
                user_text = (request.form.get(f"text_{q.question_id}") or "").strip()
                if not user_text:
                    session["error"] = t("Please enter a value for this option.")
                    return redirect(url_for("questionnaire"))
                remove_prior_entries(q.question_id)
                fallback_points = opt.data_points or (
                    [] if not opt.parameter else [(opt.parameter, opt.preset)]
                )
                selection_values = []
                for param, preset in fallback_points:
                    if not param:
                        continue
                    preset_text = normalize_preset_text(preset)
                    value = user_text if preset_text.lower() in {"[text]", "text", ""} else preset_text
                    selection_values.append((param, value))
                if not selection_values and opt.parameter:
                    selection_values = [(opt.parameter, user_text)]
                entries: List[Tuple[str, str]] = []
                for parameter, value in selection_values:
                    entries.append((parameter, value))
                    answers_log.append((parameter, value))
                    if value:
                        presets.append(value)
                history.append((q.question_id, opt.answer_id, entries))
                if q.report_kg_terms:
                    last_report_term = normalize_kg_key(q.report_kg_terms[-1])
                next_qid_after_chain = opt.next_qid
                continue

            if q_type in {"multiple", "multiple_text"}:
                selected_ids = request.form.getlist(f"answer_{q.question_id}")
                if not selected_ids:
                    session["error"] = t("Please select at least one option.")
                    return redirect(url_for("questionnaire"))
                remove_prior_entries(q.question_id)
                selected_options = [opt for opt in q.answers if opt.answer_id in selected_ids]
                last_next = None
                for opt in selected_options:
                    user_text = ""
                    needs_text = option_requires_text(opt) or q_type == "multiple_text"
                    if needs_text:
                        user_text = (request.form.get(f"freeform_{opt.answer_id}") or "").strip()
                        if not user_text:
                            session["error"] = t("Please enter a value for this option.")
                            return redirect(url_for("questionnaire"))
                    fallback_points = opt.data_points or (
                        [] if not opt.parameter else [(opt.parameter, opt.preset)]
                    )
                    selection_values = []
                    for param, preset in fallback_points:
                        if not param:
                            continue
                        preset_text = normalize_preset_text(preset) or opt.stored_text()
                        if needs_text:
                            if preset_text.lower() in TEXT_MARKERS:
                                value = user_text
                            else:
                                value = preset_text
                        else:
                            value = preset_text
                        selection_values.append((param, value))
                    if not selection_values and opt.parameter:
                        base = normalize_preset_text(opt.preset) or opt.stored_text()
                        selection_values = [(opt.parameter, user_text or base)]
                    entries: List[Tuple[str, str]] = []
                    for parameter, value in selection_values:
                        entries.append((parameter, value))
                        answers_log.append((parameter, value))
                        if value:
                            presets.append(value)
                    history.append((q.question_id, opt.answer_id, entries))
                    last_next = opt.next_qid
                if q.report_kg_terms:
                    last_report_term = normalize_kg_key(q.report_kg_terms[-1])
                next_qid_after_chain = last_next
                continue

            # single choice default
            answer_id = request.form.get(f"answer_{q.question_id}")
            if not answer_id:
                session["error"] = t("Please select an option.")
                return redirect(url_for("questionnaire"))
            opt = next((opt for opt in q.answers if opt.answer_id == answer_id), None)
            if opt is None:
                session["error"] = t("Invalid selection.")
                return redirect(url_for("questionnaire"))
            remove_prior_entries(q.question_id)
            user_text = ""
            needs_text = option_requires_text(opt)
            if needs_text:
                user_text = (request.form.get(f"freeform_{opt.answer_id}") or "").strip()
                if not user_text:
                    session["error"] = t("Please enter a value for this option.")
                    return redirect(url_for("questionnaire"))
            fallback_points = opt.data_points or (
                [] if not opt.parameter else [(opt.parameter, opt.preset)]
            )
            selection_values = []
            for param, preset in fallback_points:
                if not param:
                    continue
                preset_text = normalize_preset_text(preset) or opt.stored_text()
                if needs_text:
                    if preset_text.lower() in TEXT_MARKERS:
                        value = user_text
                    else:
                        value = preset_text
                else:
                    value = preset_text
                selection_values.append((param, value))
            if not selection_values and opt.parameter:
                base = normalize_preset_text(opt.preset) or opt.stored_text()
                selection_values = [(opt.parameter, user_text or base)]
            entries: List[Tuple[str, str]] = []
            for parameter, value in selection_values:
                entries.append((parameter, value))
                answers_log.append((parameter, value))
                if value:
                    presets.append(value)
            history.append((q.question_id, opt.answer_id, entries))
            if q.report_kg_terms:
                last_report_term = normalize_kg_key(q.report_kg_terms[-1])
            next_qid_after_chain = opt.next_qid

        session["answers_log"] = answers_log
        session["presets"] = presets
        session["history"] = history
        session["nav_index"] = len(history) - 1
        if last_report_term:
            session["last_report_term"] = last_report_term
        if len(chain_full) > 1:
            chain_stack = session.get("chain_stack", [])
            chain_stack.append(
                {
                    "start": question.question_id,
                    "members": [qn.question_id for qn in chain_full],
                }
            )
            session["chain_stack"] = chain_stack
        session["current_qid"] = next_qid_after_chain
        session["last_saved"] = format_zurich_timestamp_compact()
        return redirect(url_for("questionnaire"))

    question = get_current_question()
    selections = session.get("answers_log", [])
    history = session.get("history", [])
    selected_presets = set(session.get("presets", []))
    answered_qids = {entry[0] for entry in history}
    display_qids = set(answered_qids)
    chosen_map = {qid: ans for qid, ans, _ in history}
    active_path = compute_active_path(start_qid, chosen_map, selected_presets)
    active_path_set = set(active_path)
    if question:
        display_qids.add(question.question_id)
    topic_targets: List[str] = []
    topic_seen: set[str] = set()
    required_qids_by_topic: Dict[str, set[str]] = {}
    for q in questions.values():
        if q.exclude_presets & selected_presets:
            continue
        if q.displayed_topic:
            if q.displayed_topic not in topic_seen:
                topic_seen.add(q.displayed_topic)
                topic_targets.append(q.displayed_topic)
            topic_qids = required_qids_by_topic.setdefault(q.displayed_topic, set())
            if q.aggregate_range or (q.type_of_answer or "").lower().startswith("aggregate"):
                for member in collect_aggregated_chain(q, stop_at_menu=False):
                    topic_qids.add(member.question_id)
            else:
                topic_qids.add(q.question_id)
    completed_displayed_params: set[str] = set()
    for qid, answer_id, _ in history:
        q = questions.get(qid)
        if not q:
            continue
        opt = next((o for o in q.answers if o.answer_id == answer_id), None)
        params: List[str] = []
        if q.displayed_parameters:
            params.extend(q.displayed_parameters)
        if opt and opt.displayed_parameters:
            params.extend(opt.displayed_parameters)
        for param in params:
            completed_displayed_params.add(param)
    completed_topics = {
        topic
        for topic, qids in required_qids_by_topic.items()
        if qids and qids.intersection(answered_qids)
    }
    unlocked_topics = {
        topic
        for topic, qids in required_qids_by_topic.items()
        if qids and qids.intersection(active_path_set)
    }
    path_len = compute_path_length(start_qid, chosen_map, selected_presets)
    if not history and question:
        progress_pct = 0
    else:
        progress_pct = round(min(100, max(0, len(display_qids) / path_len * 100)))
    if not question:
        progress_pct = 100
    error = session.pop("error", "")
    message = session.pop("message", "")
    last_saved = compact_saved_label(session.get("last_saved"))
    if last_saved != session.get("last_saved"):
        session["last_saved"] = last_saved
    show_feedback_hint = bool(session.pop("show_feedback_hint", False))
    target_answer_id = history[-1][1] if history else None
    if target_answer_id:
        current_node_id = f'A_{_sanitize_id(target_answer_id)}'
    else:
        fallback_qid = question.question_id if question else start_qid
        current_node_id = f'Q_{_sanitize_id(fallback_qid)}' if fallback_qid else ""

    disabled_map: Dict[str, bool] = {}
    warning_map: Dict[str, str] = {}
    can_back_to_intro = bool(question and question.question_id == start_qid and intro_page_available())
    if question:
        selected_presets = set(session.get("presets", []))
        disabled_map = {
            opt.answer_id: bool(opt.exclude_presets & selected_presets)
            for opt in question.answers
        }
        warning_map = {
            opt.answer_id: (getattr(opt, "warning_message", None) or t("not available"))
            for opt in question.answers
        }
    text_required_ids = {
        opt.answer_id
        for qnode in questions.values()
        for opt in qnode.answers
        if option_requires_text(opt)
    }
    selection_map: Dict[str, str] = {}
    for param, val in selections:
        selection_map[param] = val
    qa_summary: List[Dict[str, object]] = []
    summary_map: Dict[str, Dict[str, object]] = {}
    for qid, answer_id, entries in history:
        qnode = questions.get(qid)
        if not qnode:
            continue
        opt = next((o for o in qnode.answers if o.answer_id == answer_id), None)
        question_html = format_rich_text(substitute_placeholders(qnode.text, selection_map)).replace("\n", "<br>")
        item = summary_map.get(qid)
        if not item:
            item = {"question": question_html, "answers": []}
            summary_map[qid] = item
            qa_summary.append(item)
        free_text = extract_free_text(entries, opt)
        safe_free = html.escape(free_text).replace("\n", "<br>")
        answer_html = ""
        if (qnode.type_of_answer or "").lower() == "text":
            answer_html = safe_free
        else:
            opt_text = opt.text if opt else ""
            answer_html = opt_text.replace("\n", "<br>")
            if free_text:
                answer_html = f"{answer_html}<div class=\"qa-free\">{safe_free}</div>"
        item["answers"].append(answer_html)

    dot_graph = build_decision_tree_dot(
        questions,
        history,
        question.question_id if question else None,
        question_depths,
    )
    decision_tree_svg = render_dot_to_svg(dot_graph)
    report_graph_svg = None
    report_target_id = ""
    if report_kg_data:
        report_terms: List[str] = []
        for qid, _, _ in history:
            node = questions.get(qid)
            if node:
                report_terms.extend(node.report_kg_terms)
        report_highlight_terms = {
            normalize_kg_key(term)
            for term in report_terms
            if normalize_kg_key(term)
        }
        report_dot = build_report_kg_dot(report_kg_data, report_highlight_terms)
        report_graph_svg = render_dot_to_svg(report_dot)
        last_term = normalize_kg_key(session.get("last_report_term", ""))
        if last_term:
            report_target_id = report_kg_data.id_by_norm_label.get(last_term, "")
        if not report_target_id:
            report_target_id = report_kg_data.root_id
    show_tree = session.get("show_tree", False)
    show_params = session.get("show_params", False)
    questions_chain_full: List[QuestionNode] = []
    branch_map: Dict[str, List[str]] = {}
    menu_qid: Optional[str] = None
    if question:
        # full chain to end for aggregated, do not stop at menu
        questions_chain_full = collect_aggregated_chain(question, stop_at_menu=False)
        # build branch map for first menu question in chain
        menu_q = next((q for q in questions_chain_full if (q.type_of_answer or "").startswith("menu")), None)
        if menu_q:
            menu_qid = menu_q.question_id
            parsed = parse_aggregated_range(question.aggregate_range or question.type_of_answer)
            end_qid = parsed[1] if parsed else None
            for opt in menu_q.answers:
                path: List[str] = []
                next_id = opt.next_qid
                visited: set[str] = set()
                while next_id and next_id not in visited:
                    visited.add(next_id)
                    qn = questions.get(next_id)
                    if not qn:
                        break
                    path.append(qn.question_id)
                    if end_qid and next_id == end_qid:
                        break
                    next_id = qn.default_next_qid()
                branch_map[opt.answer_id] = path
    is_admin = bool(session.get("is_admin", False))
    admin_question_nav: List[Dict[str, object]] = []
    if is_admin:
        current_question_id = question.question_id if question else ""
        for qid in question_order:
            qnode = questions.get(qid)
            if not qnode:
                continue
            preview = re.sub(r"\s+", " ", qnode.text or "").strip()
            if len(preview) > 120:
                preview = preview[:117].rstrip() + "..."
            admin_question_nav.append(
                {
                    "qid": qid,
                    "topic": qnode.displayed_topic or t("No displayed topic"),
                    "preview": preview,
                    "current": qid == current_question_id,
                    "answered": qid in answered_qids,
                    "excluded": bool(qnode.exclude_presets & selected_presets),
                }
            )

    template = """
    <!doctype html>
    <html lang="{{ language }}">
      <head>
        <meta charset="utf-8">
        <title>{{ t('Questionnaire') }}</title>
        <link rel="preconnect" href="https://fonts.googleapis.com">
        <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
        <link href="https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;600;700&family=Manrope:wght@400;500;600&display=swap" rel="stylesheet">
        <style>
          .language-switch { display:flex; gap:6px; margin:0; align-items:center; flex-wrap:wrap; }
          .language-switch button { cursor:pointer; padding:8px 12px; border:1px solid #b6c8df; border-radius:10px; background:#fff; color:#0f2e5b; font:inherit; font-weight:700; }
          .language-switch button[aria-pressed="true"] { background:#0f2e5b; color:#fff; }
          .hero-actions-top { gap:12px; flex-wrap:wrap; }
          .language-switch button:focus-visible { outline:3px solid #1c83ff; outline-offset:2px; }
          
          :root {
            --bg-sky: #0f2e5b;
            --bg-deep: #050e3c;
            --bg-ink: #0b163b;
            --card-bg: rgba(255, 255, 255, 0.94);
            --card-soft: #f4f7fb;
            --text-primary: #0b142a;
            --text-muted: #5a6a85;
            --accent-blue: #2f6db3;
            --accent-blue-strong: #1c83ff;
            --accent-red: #e14242;
            --accent-cyan: #6cb4ee;
            --accent-gold: #f4b400;
            --shadow-deep: 0 30px 70px rgba(9, 18, 43, 0.28);
            --shadow-soft: 0 18px 40px rgba(12, 22, 50, 0.14);
            --font-display: "Space Grotesk", sans-serif;
            --font-sans: "Manrope", sans-serif;
          }
          * { box-sizing: border-box; }
          html { font-size: 145%; }
          body {
            font-family: var(--font-sans);
            font-size: 1.25rem;
            margin: 0;
            padding: 4px 6px;
            background: linear-gradient(180deg, var(--bg-sky) 0%, var(--bg-ink) 45%, var(--bg-deep) 100%);
            min-height: 100vh;
            height: 100vh;
            display: flex;
            flex-direction: column;
            color: var(--text-primary);
            overflow: hidden;
          }
          body::before,
          body::after {
            content: "";
            position: fixed;
            width: 520px;
            height: 520px;
            border-radius: 50%;
            filter: blur(0);
            opacity: 0.25;
            pointer-events: none;
            z-index: 0;
          }
          body::before {
            top: -180px;
            right: -140px;
            background: radial-gradient(circle, rgba(108, 180, 238, 0.6), transparent 70%);
          }
          body::after {
            bottom: -220px;
            left: -180px;
            background: radial-gradient(circle, rgba(47, 109, 179, 0.45), transparent 70%);
          }
          body.large-text {
            font-size: 1.4rem;
          }
          body.reduce-motion *, body.reduce-motion *::before, body.reduce-motion *::after {
            animation: none !important;
            transition: none !important;
          }
          @media (prefers-reduced-motion: reduce) {
            * { animation: none !important; transition: none !important; }
          }
          @media (max-width: 900px) {
            .page-header {
              flex-direction: column;
              align-items: flex-start;
            }
            .header-meta {
              width: 100%;
            }
            .feedback-reminder {
              left: auto;
              right: 0;
            }
            .feedback-reminder::before {
              left: auto;
              right: 28px;
            }
            .buttons {
              flex-wrap: wrap;
            }
          }
          .container {
            display: grid;
            grid-template-columns: minmax(0, 2.2fr) minmax(320px, 1fr);
            align-items: stretch;
            gap: 22px;
            max-width: 2300px;
            margin: 0 auto;
            width: 100%;
            flex: 1;
            min-height: 0;
          }
          .container.admin-container {
            grid-template-columns: minmax(280px, 0.75fr) minmax(0, 2.2fr) minmax(320px, 1fr);
          }
          @media (max-width: 1200px) {
            .container {
              grid-template-columns: 1fr;
            }
            .container.admin-container {
              grid-template-columns: 1fr;
            }
          }
          .page-header {
            max-width: 2300px;
            width: 100%;
            margin: 0 auto 18px auto;
            padding: 18px 26px;
            background: var(--card-bg);
            border-radius: 24px;
            box-shadow: var(--shadow-soft);
            border: 1px solid rgba(47, 109, 179, 0.08);
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 16px;
            position: relative;
            overflow: visible;
            z-index: 10;
            backdrop-filter: blur(16px);
          }
          .header-title {
            display: flex;
            flex-direction: column;
            gap: 6px;
            z-index: 2;
          }
          .header-title-row {
            display: flex;
            align-items: center;
            gap: 12px;
            flex-wrap: wrap;
          }
          .page-header h1 {
            margin: 0;
            font-family: var(--font-display);
            font-size: 1.4rem;
            letter-spacing: 0.02em;
            text-transform: none;
            color: var(--bg-ink);
            position: relative;
            z-index: 2;
          }
          .header-subtitle {
            color: var(--text-muted);
            font-size: 0.95rem;
            font-weight: 500;
          }
          .header-meta {
            display: flex;
            align-items: center;
            gap: 12px;
            z-index: 3;
            flex-wrap: wrap;
            position: relative;
            overflow: visible;
          }
          .header-chip {
            background: rgba(47, 109, 179, 0.12);
            color: var(--accent-blue);
            padding: 6px 12px;
            border-radius: 999px;
            font-size: 0.9rem;
            font-weight: 600;
            border: 1px solid rgba(47, 109, 179, 0.15);
            backdrop-filter: blur(8px);
          }
          .header-chip[type="submit"] {
            background: rgba(225, 66, 66, 0.12);
            color: #b3261e;
            border-color: rgba(225, 66, 66, 0.25);
          }
          a.header-chip {
            display: inline-flex;
            align-items: center;
            text-decoration: none;
          }
          .header-chip.info-chip {
            background: #214c86;
            color: #ffffff;
            border-color: rgba(33, 76, 134, 0.35);
          }
          .header-chip.download-chip {
            background: #fff2b3;
            color: #6c4b00;
            border-color: rgba(176, 128, 0, 0.25);
          }
          .header-feedback-wrap {
            position: relative;
            display: inline-flex;
            z-index: 5;
          }
          .feedback-reminder {
            position: absolute;
            top: calc(100% + 10px);
            left: 0;
            min-width: 280px;
            max-width: 360px;
            padding: 12px 40px 12px 14px;
            border-radius: 16px;
            background: #fff8d9;
            color: #5f4800;
            border: 1px solid rgba(176, 128, 0, 0.22);
            box-shadow: 0 14px 30px rgba(15, 23, 42, 0.12);
            font-size: 0.92rem;
            line-height: 1.45;
            z-index: 100;
          }
          .feedback-reminder::before {
            content: "";
            position: absolute;
            top: -8px;
            left: 28px;
            width: 14px;
            height: 14px;
            background: #fff8d9;
            border-left: 1px solid rgba(176, 128, 0, 0.22);
            border-top: 1px solid rgba(176, 128, 0, 0.22);
            transform: rotate(45deg);
          }
          .feedback-reminder-close {
            position: absolute;
            top: 8px;
            right: 10px;
            border: none;
            background: transparent;
            color: #8c6b00;
            font-size: 1rem;
            font-weight: 700;
            cursor: pointer;
            padding: 0;
            line-height: 1;
          }
          .contact-card {
            margin-top: 22px;
            padding: 0;
            background: transparent;
            border: none;
            box-shadow: none;
          }
          .contact-card p {
            margin: 12px 0 0 0;
            color: var(--text-muted);
            line-height: 1.75;
            font-size: 0.98rem;
            padding-left: 4px;
          }
          .contact-card a {
            color: var(--text-muted);
            text-decoration: none;
            font-weight: 500;
          }
          .contact-card a:hover {
            color: var(--accent-blue);
          }
          .progress-track {
            position: absolute;
            left: 20px;
            right: 20px;
            bottom: 10px;
            height: 10px;
            border-radius: 999px;
            background: rgba(47, 109, 179, 0.2);
            overflow: hidden;
            z-index: 0;
          }
          .progress-fill {
            position: absolute;
            left: 0;
            top: 0;
            bottom: 0;
            width: {{ progress_pct }}%;
            background: #4aa3ff;
            opacity: 0.65;
            transition: width 0.25s ease;
          }
          .graph-overlay {
            position: fixed;
            inset: 0;
            background: rgba(3, 10, 30, 0.55);
            backdrop-filter: blur(2px);
            opacity: 0;
            pointer-events: none;
            transition: opacity 0.2s ease;
            z-index: 900;
          }
          body.graph-expanded .graph-overlay {
            opacity: 1;
            pointer-events: auto;
          }
          body.report-expanded .graph-overlay {
            opacity: 1;
            pointer-events: auto;
          }
          body.graph-expanded {
            overflow: hidden;
          }
          body.report-expanded {
            overflow: hidden;
          }
          body.graph-expanded #graph-section {
            position: fixed;
            inset: 24px;
            z-index: 1200;
            background: var(--card-bg);
            border-radius: 24px;
            box-shadow: var(--shadow-deep);
            padding: 18px;
            pointer-events: auto;
            display: flex;
            flex-direction: column;
          }
          body.graph-expanded #graph-container {
            height: calc(100vh - 220px);
          }
          body.report-expanded #report-graph-section {
            position: fixed;
            inset: 24px;
            z-index: 1200;
            background: var(--card-bg);
            border-radius: 24px;
            box-shadow: var(--shadow-deep);
            padding: 18px;
            pointer-events: auto;
            display: flex;
            flex-direction: column;
          }
          body.report-expanded #report-graph-container {
            height: calc(100vh - 220px);
          }
          body.report-expanded .panel {
            z-index: auto;
            backdrop-filter: none;
          }
          body.graph-expanded .panel {
            z-index: auto;
            backdrop-filter: none;
          }
          #graph-section {
            position: relative;
          }
          #report-graph-section {
            position: relative;
            margin-top: 32px;
          }
          .toolbar-button.secondary {
            background: rgba(47, 109, 179, 0.14);
            color: var(--accent-blue-strong);
          }
          .button-large {
            padding: 14px 20px;
            font-size: 1.1rem;
          }
          .panel {
            background: var(--card-bg);
            border-radius: 22px;
            padding: 28px;
            box-shadow: var(--shadow-deep);
            border: 1px solid rgba(47, 109, 179, 0.08);
            color: var(--text-primary);
            position: relative;
            z-index: 1;
            backdrop-filter: blur(18px);
          }
          .left {
            flex: 3.3;
            display: flex;
            flex-direction: column;
            min-width: 0;
            min-height: 0;
            overflow-y: auto;
          }
          .side-wrapper { display: contents; }
          .right {
            flex: 1.6;
            min-height: 0;
            overflow-y: auto;
            min-width: 0;
            font-size: 1.3rem;
            max-height: calc(100vh - 140px);
          }
          .admin-panel {
            min-height: 0;
            overflow-y: auto;
            max-height: calc(100vh - 140px);
            padding: 20px;
          }
          .admin-badge {
            display: inline-flex;
            align-items: center;
            gap: 8px;
            margin-bottom: 14px;
            padding: 8px 12px;
            border-radius: 999px;
            background: #fff2b3;
            color: #6c4b00;
            border: 1px solid rgba(176, 128, 0, 0.28);
            font-weight: 700;
            font-size: 0.88rem;
          }
          .admin-jump-help {
            margin: 0 0 14px;
            color: var(--text-muted);
            font-size: 0.88rem;
            line-height: 1.45;
          }
          .admin-search {
            margin-bottom: 12px;
          }
          .admin-search input {
            margin: 0;
            padding: 10px 12px;
            font-size: 0.95rem;
          }
          .admin-question-list {
            display: flex;
            flex-direction: column;
            gap: 8px;
          }
          .admin-question-form {
            margin: 0;
          }
          .admin-question-button {
            width: 100%;
            border: 1px solid rgba(47, 109, 179, 0.12);
            background: #fff;
            border-radius: 14px;
            padding: 10px 12px;
            text-align: left;
            cursor: pointer;
            color: var(--text-primary);
            transition: border 0.2s ease, background 0.2s ease, transform 0.2s ease;
          }
          .admin-question-button:hover {
            border-color: var(--accent-blue);
            background: rgba(47, 109, 179, 0.06);
            transform: translateY(-1px);
          }
          .admin-question-button.current {
            border-color: var(--accent-blue-strong);
            background: rgba(47, 109, 179, 0.12);
          }
          .admin-question-button.excluded {
            border-style: dashed;
          }
          .admin-question-topline {
            display: flex;
            justify-content: space-between;
            align-items: center;
            gap: 8px;
            margin-bottom: 4px;
            font-weight: 800;
            color: var(--accent-blue);
            font-size: 0.92rem;
          }
          .admin-question-topic {
            color: var(--text-muted);
            font-size: 0.78rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            overflow: hidden;
            text-overflow: ellipsis;
            white-space: nowrap;
          }
          .admin-question-preview {
            color: var(--text-primary);
            font-size: 0.9rem;
            line-height: 1.35;
          }
          .admin-question-flags {
            display: flex;
            gap: 6px;
            flex-wrap: wrap;
            margin-top: 6px;
          }
          .admin-flag {
            padding: 2px 7px;
            border-radius: 999px;
            background: rgba(47, 109, 179, 0.1);
            color: var(--accent-blue);
            font-size: 0.72rem;
            font-weight: 700;
          }
          .admin-flag.excluded {
            background: rgba(225, 66, 66, 0.1);
            color: #b3261e;
          }
          .hidden-content { display: none; }
          h2 { margin-top: 0; letter-spacing: 0.3px; font-size: 1.85rem; font-weight: 700; font-family: var(--font-display); }
          h3 { font-size: 1.05rem; text-transform: uppercase; color: var(--text-muted); font-family: var(--font-display); }
          .sub-question-title { margin: 8px 0 6px; font-size: 1.05rem; font-weight: 700; color: var(--text-primary); }
          .question-block {
            margin-bottom: 18px;
            padding: 18px;
            background: var(--card-soft);
            border-radius: 18px;
            border: 1px solid rgba(47, 109, 179, 0.08);
            border-left: 4px solid rgba(47, 109, 179, 0.5);
            animation: fadeUp 0.45s ease both;
          }
          .question-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
            flex-wrap: wrap;
          }
          .qid-chip {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            padding: 4px 12px;
            border-radius: 999px;
            background: rgba(47, 109, 179, 0.9);
            color: #fff;
            font-size: 0.85rem;
            font-weight: 600;
            letter-spacing: 0.02em;
          }
          .type-pill {
            display: inline-flex;
            align-items: center;
            padding: 4px 12px;
            border-radius: 999px;
            background: rgba(47, 109, 179, 0.12);
            color: var(--accent-blue);
            font-size: 0.85rem;
            font-weight: 600;
            border: 1px solid rgba(47, 109, 179, 0.2);
          }
          .question-title {
            margin: 12px 0 8px;
            font-size: 1.4rem;
            font-weight: 600;
            font-family: var(--font-display);
            color: var(--text-primary);
          }
          .answers label {
            display: block;
            margin-bottom: 12px;
            padding: 14px 16px;
            border-radius: 16px;
            border: 1px solid rgba(47, 109, 179, 0.14);
            background: #fff;
            transition: border 0.2s ease, transform 0.2s ease, box-shadow 0.2s ease;
            cursor: pointer;
          }
          .answers label.disabled {
            cursor: not-allowed;
            opacity: 0.7;
          }
          .option-disabled-marker {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 22px;
            height: 22px;
            border-radius: 50%;
            background: rgba(192, 57, 43, 0.15);
            color: #8b1d1d;
            font-weight: 700;
            margin-right: 10px;
          }
          .warning-text {
            color: #8b1d1d;
            font-weight: 700;
          }
          .answers label:hover {
            border-color: var(--accent-blue-strong);
            transform: translateY(-1px);
            box-shadow: 0 8px 18px rgba(10, 20, 40, 0.08);
          }
          .answers label:focus-within {
            border-color: var(--accent-blue-strong);
            box-shadow: 0 0 0 3px rgba(28, 131, 255, 0.12);
          }
          .answers small {
            display: inline-block;
            margin-bottom: 8px;
            text-transform: uppercase;
            letter-spacing: 0.08em;
            font-size: 0.75rem;
            color: var(--text-muted);
          }
          .answers input[type="radio"] {
            margin-right: 10px;
            transform: scale(1.2);
            vertical-align: middle;
          }
          textarea,
          input[type="text"] {
            width: 100%;
            border: 1px solid rgba(47, 109, 179, 0.2);
            border-radius: 12px;
            padding: 12px 14px;
            font-size: 1rem;
            margin-bottom: 14px;
            transition: border 0.2s ease, box-shadow 0.2s ease;
          }
          textarea:focus,
          input[type="text"]:focus {
            outline: none;
            border-color: var(--accent-blue-strong);
            box-shadow: 0 0 0 3px rgba(28, 131, 255, 0.15);
          }
          .buttons {
            margin-top: 25px;
            display: flex;
            gap: 12px;
          }
          .final-actions {
            margin-bottom: 14px;
            display: flex;
            justify-content: space-between;
            align-items: start;
            gap: 20px;
            flex-wrap: wrap;
          }
          .final-actions-group {
            display: flex;
            align-items: center;
            gap: 12px;
            flex-wrap: wrap;
          }
          .final-actions-group.primary-actions {
            flex: 1 1 620px;
            display: grid;
            grid-template-columns: repeat(2, minmax(260px, 1fr));
            gap: 12px;
            max-width: 980px;
            width: 100%;
            justify-content: center;
            justify-items: center;
            align-items: start;
          }
          .final-actions-group.secondary-actions {
            flex: 0 0 auto;
            justify-content: flex-end;
            margin-left: auto;
          }
          .final-intro {
            margin: 0 0 18px;
            color: var(--text-primary);
            line-height: 1.65;
            font-size: 1.06rem;
          }
          .final-guide {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
            gap: 14px;
            margin: 18px 0 18px;
          }
          .guide-card {
            padding: 16px 18px;
            border-radius: 16px;
            border: 1px solid rgba(47, 109, 179, 0.12);
            background: var(--card-soft);
          }
          .guide-card h3 {
            margin: 0 0 8px;
            font-family: var(--font-display);
            font-size: 1.02rem;
            color: var(--text-primary);
          }
          .guide-card p {
            margin: 0;
            color: var(--text-muted);
            line-height: 1.6;
            font-size: 0.98rem;
          }
          .guide-card.server-card {
            background: linear-gradient(135deg, rgba(232, 243, 255, 0.96), rgba(208, 232, 255, 0.96));
            border-color: rgba(47, 109, 179, 0.22);
          }
          .guide-card.server-card h3,
          .guide-card.server-card p {
            color: #17365f;
          }
          .guide-card.feedback-card {
            background: rgba(255, 242, 179, 0.42);
            border-color: rgba(207, 164, 38, 0.3);
          }
          .buttons button {
            font-family: var(--font-sans);
            letter-spacing: 0.02em;
          }
          .button-primary,
          .button-danger,
          .button-secondary {
            border: none;
            padding: 12px 28px;
            border-radius: 999px;
            color: #fff;
            font-weight: 600;
            cursor: pointer;
            box-shadow: 0 12px 25px rgba(0, 0, 0, 0.12);
            transition: transform 0.2s ease, box-shadow 0.2s ease;
          }
          .button-primary { background: linear-gradient(120deg, var(--accent-blue), var(--accent-blue-strong)); }
          .button-danger { background: linear-gradient(120deg, #c62828, var(--accent-red)); }
          .button-secondary {
            background: transparent;
            color: var(--accent-blue);
            border: 1px solid rgba(47, 109, 179, 0.35);
            box-shadow: none;
          }
          .button-primary:disabled {
            opacity: 0.55;
            cursor: not-allowed;
            box-shadow: none;
            transform: none;
          }
          .button-primary:not(:disabled):hover,
          .button-danger:hover,
          .button-secondary:hover {
            transform: translateY(-2px);
            box-shadow: 0 18px 30px rgba(0, 0, 0, 0.18);
          }
          @media (max-width: 980px) {
            .final-actions {
              flex-direction: column;
            }
            .final-actions-group {
              justify-content: flex-start;
            }
            .final-actions-group.primary-actions {
              grid-template-columns: 1fr;
              max-width: none;
            }
            .final-actions-group.secondary-actions {
              margin-left: 0;
            }
          }
          .status {
            margin-top: 16px;
            padding: 12px 16px;
            border-radius: 12px;
            font-weight: 500;
            color: var(--text-primary);
          }
          .error { background: rgba(225, 66, 66, 0.15); color: #b3261e; }
          .message { background: rgba(47, 109, 179, 0.12); color: var(--accent-blue); }
          #graph-section { margin-top: 70px; }
          .graph-toolbar {
            display: flex;
            justify-content: space-between;
            align-items: center;
            background: var(--card-soft);
            padding: 12px 16px;
            border-radius: 16px;
            margin-bottom: 14px;
            border: 1px solid rgba(47, 109, 179, 0.08);
            font-family: var(--font-display);
          }
          .section-bar {
            display: flex;
            align-items: center;
            justify-content: space-between;
            background: var(--card-soft);
            padding: 12px 16px;
            border-radius: 16px;
            margin-bottom: 14px;
            font-weight: 700;
            color: var(--text-primary);
            border: 1px solid rgba(47, 109, 179, 0.08);
            font-family: var(--font-display);
          }
          .topic-bar {
            display: flex;
            align-items: center;
            justify-content: center;
            background: var(--card-soft);
            padding: 12px 14px;
            border-radius: 14px;
            margin: 4px 0 8px;
            font-weight: 700;
            color: var(--text-primary);
            border: 1px solid rgba(47, 109, 179, 0.12);
            font-family: var(--font-display);
            letter-spacing: 0.02em;
          }
          .topic-info {
            margin: 0 0 18px;
            padding: 10px 14px;
            border-radius: 12px;
            background: rgba(47, 109, 179, 0.12);
            color: #0d1b2a;
            font-size: 1.25rem;
            font-weight: 400;
            line-height: 1.5;
          }
          .info-box {
            margin: 10px 0 12px;
            padding: 12px 14px;
            border-radius: 12px;
            background: rgba(47, 109, 179, 0.08);
            border-left: 3px solid rgba(47, 109, 179, 0.6);
            color: #0d1b2a;
            font-size: 1.05rem;
            line-height: 1.5;
          }
          .toolbar-actions { display: flex; gap: 10px; align-items: center; }
          .toolbar-button {
            width: 42px;
            height: 42px;
            border-radius: 50%;
            border: none;
            background: linear-gradient(120deg, var(--accent-blue), var(--accent-blue-strong));
            color: #fff;
            font-size: 1.4rem;
            cursor: pointer;
            transition: background 0.2s ease, transform 0.2s ease, box-shadow 0.2s ease;
          }
          .toolbar-button:hover { transform: translateY(-1px); box-shadow: 0 8px 16px rgba(0,0,0,0.12); }
          .toolbar-button.active { box-shadow: 0 0 0 2px rgba(255,255,255,0.6), 0 10px 18px rgba(0,0,0,0.18); }
          #graph-container.panning { cursor: grab; }
          #graph-container.panning.dragging { cursor: grabbing; }
          #report-graph-container.panning { cursor: grab; }
          #report-graph-container.panning.dragging { cursor: grabbing; }
          .toggle {
            width: 54px;
            height: 30px;
            border-radius: 18px;
            border: none;
            background: #d0d6e0;
            position: relative;
            cursor: pointer;
            padding: 0;
            transition: background 0.2s ease, box-shadow 0.2s ease;
          }
          .toggle .thumb {
            position: absolute;
            top: 3px;
            left: 3px;
            width: 24px;
            height: 24px;
            border-radius: 50%;
            background: #fff;
            transition: transform 0.2s ease;
            box-shadow: 0 4px 10px rgba(0,0,0,0.15);
          }
          .toggle.on {
            background: linear-gradient(120deg, var(--accent-blue), var(--accent-blue-strong));
            box-shadow: 0 8px 16px rgba(0, 0, 0, 0.12);
          }
          .toggle.on .thumb {
            transform: translateX(24px);
          }
          #graph-container {
            border-radius: 20px;
            padding: 14px;
            height: 520px;
            overflow: auto;
            background: radial-gradient(circle at top left, #0a1e3a, #001429);
            border: 1px solid rgba(47, 109, 179, 0.2);
            box-shadow: inset 0 0 20px rgba(0, 0, 0, 0.4);
            position: relative;
            scrollbar-width: none;
          }
          #report-graph-container {
            border-radius: 20px;
            padding: 14px;
            height: 520px;
            overflow: auto;
            background: radial-gradient(circle at top left, #0a1e3a, #001429);
            border: 1px solid rgba(47, 109, 179, 0.2);
            box-shadow: inset 0 0 20px rgba(0, 0, 0, 0.4);
            position: relative;
            scrollbar-width: none;
          }
          #graph-container::-webkit-scrollbar { display: none; }
          #report-graph-container::-webkit-scrollbar { display: none; }
          #graph-container::before {
            content: "";
            position: absolute;
            inset: 0;
            background-image: linear-gradient(rgba(255, 255, 255, 0.03) 1px, transparent 1px), linear-gradient(90deg, rgba(255, 255, 255, 0.03) 1px, transparent 1px);
            background-size: 48px 48px;
            pointer-events: none;
          }
          #report-graph-container::before {
            content: "";
            position: absolute;
            inset: 0;
            background-image: linear-gradient(rgba(255, 255, 255, 0.03) 1px, transparent 1px), linear-gradient(90deg, rgba(255, 255, 255, 0.03) 1px, transparent 1px);
            background-size: 48px 48px;
            pointer-events: none;
          }
          #graph-container svg { width: auto; height: auto; }
          #report-graph-container svg { width: auto; height: auto; }
          #graph-inner { transform-origin: 0 0; display: inline-block; position: relative; z-index: 1; }
          #report-graph-inner { transform-origin: 0 0; display: inline-block; position: relative; z-index: 1; }
          @keyframes fadeUp {
            from { opacity: 0; transform: translateY(8px); }
            to { opacity: 1; transform: translateY(0); }
          }
          .parameters, .selections { list-style: none; padding: 0; margin: 0; }
          .parameters li {
            padding: 10px 12px;
            border-bottom: 1px solid rgba(47, 109, 179, 0.08);
          }
          .selections li {
            padding: 10px 12px;
            margin-bottom: 8px;
            background: #fff;
            border-radius: 12px;
            border: 1px solid rgba(47, 109, 179, 0.08);
          }
          .parameters span { display: flex; align-items: center; gap: 10px; color: var(--text-muted); }
          .parameters span::before {
            content: "";
            width: 18px;
            height: 18px;
            border-radius: 6px;
            border: 2px solid rgba(47, 109, 179, 0.3);
          }
          .parameters span.completed {
            color: var(--accent-blue);
            font-weight: 600;
          }
          .parameters span.completed::before {
            background: var(--accent-blue);
            border-color: var(--accent-blue);
            box-shadow: inset 0 0 0 2px #fff;
          }
          .topics { list-style: none; padding: 0; margin: 0 0 12px; }
          .topics li {
            padding: 10px 12px;
            border-bottom: 1px solid rgba(47, 109, 179, 0.08);
          }
          .topics .topic-link {
            width: 100%;
            display: flex;
            align-items: center;
            gap: 10px;
            color: var(--text-muted);
            background: transparent;
            border: none;
            font-family: var(--font-sans);
            font-size: inherit;
            cursor: pointer;
            padding: 4px 0;
            text-align: left;
          }
          .topics .topic-link::before {
            content: "";
            width: 10px;
            height: 10px;
            border-radius: 50%;
            background: rgba(47, 109, 179, 0.2);
          }
          .topics .topic-link.completed {
            color: var(--accent-blue);
            font-weight: 600;
          }
          .topics .topic-link.completed::before {
            background: var(--accent-blue);
          }
          .topics .topic-link.locked {
            opacity: 0.4;
            cursor: not-allowed;
          }
          .topics .topic-link.locked::before {
            background: rgba(47, 109, 179, 0.15);
          }
          .selection-filter {
            display: flex;
            align-items: center;
            gap: 10px;
            margin-bottom: 10px;
          }
          .selection-filter input {
            flex: 1;
            margin-bottom: 0;
            padding: 10px 12px;
            border-radius: 10px;
          }
          .selection-filter span {
            font-size: 0.85rem;
            color: var(--text-muted);
          }
          .summary-box {
            margin-top: 16px;
            padding: 16px;
            border-radius: 16px;
            background: var(--card-soft);
            border: 1px solid rgba(47, 109, 179, 0.12);
          }
          .summary-box h3 {
            margin: 0 0 12px;
            font-size: 1.05rem;
            color: var(--text-primary);
            text-transform: none;
          }
          .qa-summary {
            display: flex;
            flex-direction: column;
            gap: 16px;
          }
          .qa-item {
            padding: 12px 14px;
            border-radius: 14px;
            border: 1px solid rgba(47, 109, 179, 0.12);
            background: #fff;
          }
          .qa-question {
            font-weight: 700;
            margin-bottom: 8px;
          }
          .qa-answers {
            list-style: none;
            padding: 0;
            margin: 0;
            display: flex;
            flex-direction: column;
            gap: 6px;
          }
          .qa-answers li {
            padding: 8px 10px;
            border-radius: 10px;
            background: var(--card-soft);
            border: 1px solid rgba(47, 109, 179, 0.08);
          }
          .qa-free {
            margin-top: 6px;
            padding: 6px 8px;
            border-radius: 8px;
            background: rgba(47, 109, 179, 0.08);
            font-size: 0.95rem;
            color: var(--text-muted);
          }
          .summary-list {
            list-style: none;
            padding: 0;
            margin: 0 0 6px;
          }
          .summary-list li {
            padding: 8px 10px;
            border-bottom: 1px solid rgba(47, 109, 179, 0.08);
            display: flex;
            justify-content: space-between;
            gap: 16px;
            align-items: flex-start;
          }
          .summary-list li:last-child {
            border-bottom: none;
          }
          .summary-param {
            color: var(--text-muted);
            font-weight: 600;
            min-width: 180px;
          }
          .summary-value {
            color: var(--text-primary);
            text-align: right;
            flex: 1;
          }
          
        </style>
  </head>
  <body>
    <div class="graph-overlay" id="graph-overlay"></div>
    <div class="page-header">
      <div class="progress-track"><div class="progress-fill"></div></div>
      <div class="header-title">
        <div class="header-title-row">
          <h1>{{ t('ELSC - Empa LCA Support Center') }}</h1>
          <a href="{{ url_for('intro') }}" class="header-chip info-chip">{{ t('Info') }}</a>
        </div>
        <div class="header-subtitle">{{ t('Decision guidance for LCA modelling') }}</div>
      </div>
      <div class="header-meta">
        <form method="post" action="{{ url_for('set_language') }}" class="language-switch" aria-label="{{ t('Language') }}">
          <input type="hidden" name="page" value="questionnaire">
          <button type="submit" name="language" value="en" class="header-chip" aria-pressed="{{ 'true' if language == 'en' else 'false' }}">ENG</button>
          <button type="submit" name="language" value="fr" class="header-chip" aria-pressed="{{ 'true' if language == 'fr' else 'false' }}">FR</button>
        </form>
          <div class="header-feedback-wrap">
            <a href="{{ url_for('download_feedback_form') }}" class="header-chip download-chip">{{ t('Download feedback form') }}</a>
          {% if show_feedback_hint %}
            <div class="feedback-reminder" id="feedback-reminder">
              {{ t('Please download and send the feedback form to francesco.barilli@empa.ch to help us improve. Use this form while compiling the questionnaire.') }}
              <button type="button" class="feedback-reminder-close" id="feedback-reminder-close" aria-label="{{ t('Close reminder') }}">×</button>
            </div>
          {% endif %}
        </div>
        <a href="{{ url_for('download_ui_guide') }}" class="header-chip download-chip">{{ t('Download UI guide') }}</a>
        {% if is_admin %}
          <div class="header-chip download-chip">{{ t('Admin maintenance') }}</div>
        {% endif %}
        <div class="header-chip">{{ t('Progress') }} {{ progress_pct }}%</div>
        <div class="header-chip">{{ t('Last saved:') }} {{ last_saved or t('Not saved yet') }}</div>
      </div>
    </div>
        <div class="container {% if is_admin %}admin-container{% endif %}">
          {% if is_admin %}
          <div class="admin-panel panel">
            <div class="admin-badge">{{ t('Admin maintenance') }}</div>
            <p class="admin-jump-help">{{ t('Free navigation is enabled for inspection and maintenance. It can open questions outside the active user path.') }}</p>
            <div class="admin-search">
              <input type="text" id="admin-question-filter" placeholder="{{ t('Filter by Q_ID, topic, or text') }}">
            </div>
            <div class="admin-question-list" id="admin-question-list">
              {% for item in admin_question_nav %}
                <form method="post" class="admin-question-form" data-admin-filter="{{ (item.qid ~ ' ' ~ item.topic ~ ' ' ~ item.preview) | lower }}">
                  <input type="hidden" name="admin_qid" value="{{ item.qid }}">
                  <button type="submit" name="action" value="admin_jump" class="admin-question-button {% if item.current %}current{% endif %} {% if item.excluded %}excluded{% endif %}">
                    <div class="admin-question-topline">
                      <span>{{ item.qid }}</span>
                      <span class="admin-question-topic">{{ item.topic }}</span>
                    </div>
                    <div class="admin-question-preview">{{ item.preview }}</div>
                    <div class="admin-question-flags">
                      {% if item.current %}<span class="admin-flag">{{ t('current') }}</span>{% endif %}
                      {% if item.answered %}<span class="admin-flag">{{ t('answered') }}</span>{% endif %}
                      {% if item.excluded %}<span class="admin-flag excluded">{{ t('excluded in path') }}</span>{% endif %}
                    </div>
                  </button>
                </form>
              {% endfor %}
            </div>
          </div>
          {% endif %}
          <div class="left panel">
            {% if question %}
              {% set questions_to_show = questions_chain_full or collect_aggregated_chain(question, True) %}
              {% set qid_list = [] %}
              {% for q in questions_to_show %}
                {% set _ = qid_list.append(q.question_id) %}
              {% endfor %}
              <form method="post" id="question-form" data-qids="{{ qid_list|join(',') }}" autocomplete="off">
                {% set first_q = questions_to_show[0] if questions_to_show else None %}
                {% if first_q and first_q.displayed_topic %}
                  <div class="topic-bar">{{ first_q.displayed_topic }}</div>
                  {% if first_q.info_on_displayed_topic %}
                    <div class="topic-info">{{ format_rich_text(substitute_placeholders(first_q.info_on_displayed_topic, selection_map)) | replace('\n','<br>') | safe }}</div>
                  {% endif %}
                {% endif %}
                <div class="section-bar">{{ t('Question') }}</div>
                {% for q in questions_to_show %}
                {% set q_type = q.type_of_answer or "single" %}
                {% set branches = [] %}
                {% if menu_qid and q.question_id != menu_qid and branch_map %}
                  {% for aid, path in branch_map.items() %}
                    {% if q.question_id in path %}
                      {% set _ = branches.append(aid) %}
                    {% endif %}
                  {% endfor %}
                {% endif %}
                {% set display_question = format_rich_text(substitute_placeholders(q.text, selection_map)) %}
                <div class="question-block {% if branches %}branch-block{% endif %}" {% if branches %}data-branches="{{ branches|join(',') }}" style="display:none;"{% endif %} data-topic-key="{{ (q.displayed_topic or first_q.displayed_topic or '') | replace('\n',' ') | trim | lower }}">
                  <div class="question-header">
                    <span class="qid-chip">{{ q.question_id }}</span>
                    <span class="type-pill">{% if q_type.startswith('menu') %}{{ t('Menu') }}{% elif q_type == 'text' %}{{ t('Text input') }}{% elif q_type == 'multiple_text' %}{{ t('Multiple + text') }}{% elif q_type == 'single_text' %}{{ t('Single + text') }}{% elif q_type == 'multiple' %}{{ t('Multiple') }}{% else %}{{ t('Single') }}{% endif %}</span>
                  </div>
                  <div class="question-title">{{ display_question | replace('\n','<br>') | safe }}</div>
                  {% if q.info_box %}
                  <div class="info-box">
                    {{ format_rich_text(substitute_placeholders(q.info_box, selection_map)) | replace('\n', '<br>') | safe }}
                  </div>
                  {% endif %}
                  <div class="answers">
                    <small style="color: var(--text-muted);">{{ t('Answer') }}</small>
                    {% if q_type.startswith('menu') %}
                      <label style="display:block; margin-top:8px;">{{ t('Choose:') }}</label>
                      <select name="answer_{{ q.question_id }}" style="width:100%; padding:10px; border-radius:10px; border:1px solid #d0d6e0;" class="menu-select" data-menu="{{ q.question_id }}" data-qid="{{ q.question_id }}">
                        <option value="" disabled {% if not request.form.get('answer_' ~ q.question_id) %}selected{% endif %}>{{ t('Select an option') }}</option>
                        {% for opt in q.answers %}
                          <option value="{{ opt.answer_id }}" {% if request.form.get('answer_' ~ q.question_id) == opt.answer_id %}selected{% endif %}>{{ opt.text }}</option>
                        {% endfor %}
                      </select>
                    {% elif q_type == "text" %}
                      {% set text_opt = q.answers[0] if q.answers else None %}
                      <div style="display:block; padding:12px 14px; border:1px solid rgba(47,109,179,0.15); border-radius:12px; margin-top:8px;">
                        <textarea name="text_{{ q.question_id }}" placeholder="{{ substitute_placeholders(q.message_for_text, selection_map) or t('Type here') }}" class="auto-expand" rows="2" data-qid="{{ q.question_id }}"></textarea>
                        {% if text_opt %}
                          <input type="hidden" name="answer_{{ q.question_id }}" value="{{ text_opt.answer_id }}">
                        {% endif %}
                      </div>
                    {% elif q_type == "multiple" or q_type == "multiple_text" %}
                        {% for option in q.answers %}
                          {% set disabled = disabled_map.get(option.answer_id, False) %}
                          {% set needs_text = q_type == "multiple_text" or option.answer_id in text_required_ids %}
                          <label style="display:block; padding:12px 14px; border:1px solid rgba(47, 109, 179, 0.15); border-radius:12px; margin-bottom:10px;">
                            <div style="display:flex; align-items:flex-start; gap:12px;">
                              <input type="checkbox" name="answer_{{ q.question_id }}" value="{{ option.answer_id }}" {% if disabled %}disabled{% endif %} style="margin-top:4px;" data-qid="{{ q.question_id }}">
                              <div style="flex:1;">
                                <div>{{ option.text | replace('\n','<br>') | safe }} {% if disabled %}<strong class="warning-text">({{ warning_map.get(option.answer_id, t("not available")) }})</strong>{% endif %}</div>
                                {% if needs_text %}
                                  {% set msg = substitute_placeholders(option.message_for_text or q.message_for_text, selection_map) or t('Add text') %}
                                  <textarea name="freeform_{{ option.answer_id }}" placeholder="{{ msg }}" class="auto-expand" rows="2" data-qid="{{ q.question_id }}" {% if disabled %}disabled{% endif %} style="margin-top:8px; width:100%; padding:10px; border-radius:10px; border:1px solid #d0d6e0;"></textarea>
                                {% endif %}
                              </div>
                            </div>
                          </label>
                        {% endfor %}
                    {% else %}
                      {% for option in q.answers %}
                        {% set disabled = disabled_map.get(option.answer_id, False) %}
                        {% set needs_text = option.answer_id in text_required_ids %}
                        <label style="display:block; padding:12px 14px; border:1px solid rgba(47, 109, 179, 0.15); border-radius:12px; margin-bottom:10px;">
                          <div style="display:flex; align-items:flex-start; gap:12px;">
                            {% if disabled %}
                              <span class="option-disabled-marker">!</span>
                            {% else %}
                              <input type="radio" name="answer_{{ q.question_id }}" value="{{ option.answer_id }}" style="margin-top:4px;" data-qid="{{ q.question_id }}">
                            {% endif %}
                            <div style="flex:1;">
                              <div>{{ option.text | replace('\n','<br>') | safe }} {% if disabled %}<strong class="warning-text">({{ warning_map.get(option.answer_id, t("not available")) }})</strong>{% endif %}</div>
                              {% if needs_text %}
                                {% set msg = substitute_placeholders(option.message_for_text or q.message_for_text, selection_map) or t('Add text') %}
                                <textarea name="freeform_{{ option.answer_id }}" placeholder="{{ msg }}" class="auto-expand" rows="2" data-qid="{{ q.question_id }}" {% if disabled %}disabled{% endif %} style="margin-top:8px; width:100%; padding:10px; border-radius:10px; border:1px solid #d0d6e0;"></textarea>
                              {% endif %}
                            </div>
                          </div>
                        </label>
                      {% endfor %}
                    {% endif %}
                  </div>
                </div>
                {% endfor %}
                <div class="buttons">
                  <button type="submit" class="button-danger" name="action" value="reset">{{ t('Reset') }}</button>
                  <button type="submit" class="button-secondary" name="action" value="back" {% if not history and not can_back_to_intro %}disabled{% endif %}>{{ t('Back to info') if can_back_to_intro else t('Back') }}</button>
                  <button type="submit" class="button-primary" name="action" value="next">{{ t('Next') }}</button>
                </div>
              </form>
            {% else %}
              <h2>{{ t('Thank you!') }}</h2>
              <p class="final-intro">{{ t('You have completed the questionnaire. Review the summary below, then choose whether to save one copy on the server for the ELSC team or download a copy for your own records.') }}</p>
              <div class="final-guide">
                <div class="guide-card server-card">
                  <h3>{{ t('Save results on the server') }}</h3>
                  <p>{{ t('This stores one copy of your questionnaire output on the project server so the ELSC project team can review it for this pilot. Use this button if you want your completed answers to be available to the project team.') }}</p>
                </div>
                <div class="guide-card">
                  <h3>{{ t('Download results') }}</h3>
                  <p>{{ t('This downloads the Excel output to your device only. It does not create a copy on the server, so use it if you only want a local copy for your own files or discussion.') }}</p>
                </div>
                <div class="guide-card feedback-card">
                  <h3>{{ t('Feedback reminder') }}</h3>
                  <p>{{ t('Please send the completed feedback form to') }} <a href="mailto:francesco.barilli@empa.ch">francesco.barilli@empa.ch</a>{{ t('. Your feedback is important to improve the questionnaire and guide the next development steps.') }}</p>
                </div>
              </div>
              <form method="post" class="final-actions">
                <div class="final-actions-group primary-actions">
                  <button type="submit" name="action" value="save_results" class="button-primary button-large">{{ t('Save results on the server') }}</button>
                  <button type="submit" name="action" value="download" class="button-secondary button-large">{{ t('Download results') }}</button>
                </div>
                <div class="final-actions-group secondary-actions">
                  <button type="submit" name="action" value="back" class="button-secondary button-large">{{ t('Back') }}</button>
                  <button type="submit" name="action" value="reset" class="button-danger button-large">{{ t('Start Over') }}</button>
                </div>
              </form>
              {% if message %}
                <div class="status message">{{ message }}</div>
              {% endif %}
              {% if qa_summary %}
                <div class="summary-box">
                  <h3>{{ t('Review answers') }}</h3>
                  <div class="qa-summary">
                    {% for item in qa_summary %}
                      <div class="qa-item">
                        <div class="qa-question">{{ item.question | safe }}</div>
                        <ul class="qa-answers">
                          {% for answer in item.answers %}
                            <li>{{ answer | safe }}</li>
                          {% endfor %}
                        </ul>
                      </div>
                    {% endfor %}
                  </div>
                </div>
              {% endif %}
            {% endif %}
            {% if error %}
              <div class="status error">{{ error }}</div>
            {% endif %}
            <div id="graph-section">
              <div class="graph-toolbar">
                <div class="toolbar-title">
                  <strong>{{ t('Decision Tree') }}</strong>
                </div>
                <div class="toolbar-actions">
                  <form method="post" style="margin:0; display:flex; align-items:center;">
                    <button type="submit" name="action" value="toggle_tree" class="toggle {% if show_tree %}on{% endif %}" aria-label="{{ t('Toggle decision tree visibility') }}">
                      <span class="thumb"></span>
                    </button>
                  </form>
                  <button type="button" class="toolbar-button" id="pan">✌</button>
                  <button type="button" class="toolbar-button secondary" id="expand-graph">⤢</button>
                  <button type="button" class="toolbar-button secondary" id="shrink-graph" style="display:none;">⤡</button>
                  <button type="button" class="toolbar-button" id="zoom-in">+</button>
                  <button type="button" class="toolbar-button" id="zoom-out">−</button>
                  <button type="button" class="toolbar-button" id="reset">⟳</button>
                </div>
              </div>
              {% if show_tree %}
                <div id="graph-container">
                  {% if decision_tree_svg %}
                    <div id="graph-inner" data-target-node="{{ current_node_id }}">{{ decision_tree_svg | safe }}</div>
                  {% else %}
                    {{ t('Unable to render decision tree.') }}
                  {% endif %}
                </div>
              {% else %}
                <div style="padding:6px 0; color: var(--text-muted); font-size: 0.95rem;">{{ t('Decision tree hidden. Toggle to show.') }}</div>
              {% endif %}
            </div>
            {% if report_kg_enabled %}
            <div id="report-graph-section">
              <div class="graph-toolbar">
                <div class="toolbar-title">
                  <strong>{{ t('Report Knowledge Graph') }}</strong>
                </div>
                <div class="toolbar-actions">
                  <form method="post" style="margin:0; display:flex; align-items:center;">
                    <button type="submit" name="action" value="toggle_report" class="toggle {% if show_report %}on{% endif %}" aria-label="{{ t('Toggle report knowledge graph visibility') }}">
                      <span class="thumb"></span>
                    </button>
                  </form>
                  <button type="button" class="toolbar-button" id="report-pan">✌</button>
                  <button type="button" class="toolbar-button secondary" id="report-expand-graph">⤢</button>
                  <button type="button" class="toolbar-button secondary" id="report-shrink-graph" style="display:none;">⤡</button>
                  <button type="button" class="toolbar-button" id="report-zoom-in">+</button>
                  <button type="button" class="toolbar-button" id="report-zoom-out">−</button>
                  <button type="button" class="toolbar-button" id="report-reset">⟳</button>
                </div>
              </div>
              {% if show_report %}
                <div id="report-graph-container">
                  {% if report_graph_svg %}
                    <div id="report-graph-inner" data-target-node="{{ report_target_id }}">{{ report_graph_svg | safe }}</div>
                  {% else %}
                    {{ t('Report knowledge graph not available.') }}
                  {% endif %}
                </div>
              {% else %}
                <div style="padding:6px 0; color: var(--text-muted); font-size: 0.95rem;">{{ t('Report knowledge graph hidden. Toggle to show.') }}</div>
              {% endif %}
            </div>
            {% endif %}
            <div class="contact-card">
              <div class="section-bar">{{ t('Contact') }}</div>
              <p>
                {{ t('For questions and completed feedback forms:') }}<br>
                <a href="mailto:francesco.barilli@empa.ch">francesco.barilli@empa.ch</a>
              </p>
            </div>
          </div>
          <div class="right panel">
            <div class="section-bar" style="justify-content: space-between;">
              <span>{{ t('Parameters') }}</span>
              <form method="post" style="margin:0; display:flex; align-items:center;">
                <button type="submit" name="action" value="toggle_params" class="toggle {% if show_params %}on{% endif %}" aria-label="{{ t('Toggle parameters visibility') }}">
                  <span class="thumb"></span>
                </button>
              </form>
            </div>
            <div class="{% if not show_params %}hidden-content{% endif %}">
              <ul class="parameters">
                {% for param in parameter_targets %}
                  <li>
                    <span class="{% if param in answered_parameters %}completed{% endif %}">
                      {{ param }}
                    </span>
                  </li>
                {% endfor %}
              </ul>
              {% if topic_targets %}
                <div class="section-bar">{{ t('Topics') }}</div>
                <ul class="topics">
                  {% for topic in topic_targets %}
                    <li>
                  <form method="post" style="margin:0;">
                    <input type="hidden" name="topic_key" value="{{ topic | replace('\n',' ') | trim | lower }}">
                    <button type="submit" name="action" value="jump_topic" class="topic-link {% if topic in completed_topics %}completed{% endif %} {% if topic not in unlocked_topics %}locked{% endif %}" {% if topic not in unlocked_topics %}disabled title="{{ t('Complete earlier steps to unlock') }}"{% endif %}>
                      {{ topic }}
                    </button>
                  </form>
                    </li>
                  {% endfor %}
                </ul>
              {% endif %}
              <div class="section-bar">{{ t('Selections') }}</div>
              <div class="selection-filter">
                <input type="text" id="selection-filter" placeholder="{{ t('Filter selections') }}">
                <span id="selection-count">{{ selections|length }} {{ t('items') }}</span>
              </div>
              <ul class="selections">
                {% for param, value in selections %}
                  <li>{{ param }}: {{ display_value(param, value) }}</li>
                {% endfor %}
              </ul>
            </div>
            {% if not show_params %}
              <div style="padding:6px 0; color: var(--text-muted); font-size: 0.95rem;">{{ t('Parameters hidden. Toggle to show.') }}</div>
            {% endif %}
          </div>
        </div>
        </div>
        <script>
          (function() {
            const autoExpand = function(el) {
              el.style.height = "auto";
              el.style.height = (el.scrollHeight + 2) + "px";
            };
            document.querySelectorAll(".auto-expand").forEach(function(el) {
              autoExpand(el);
              el.addEventListener("input", function() { autoExpand(el); });
            });

            const adminFilter = document.getElementById("admin-question-filter");
            if (adminFilter) {
              const adminRows = Array.from(document.querySelectorAll("[data-admin-filter]"));
              adminFilter.addEventListener("input", function() {
                const query = adminFilter.value.trim().toLowerCase();
                adminRows.forEach(function(row) {
                  const haystack = row.dataset.adminFilter || "";
                  row.style.display = !query || haystack.includes(query) ? "" : "none";
                });
              });
            }

            const body = document.body;
            const toggleButtons = Array.from(document.querySelectorAll(".header-toggle"));
            const toggleClassMap = {
              "large-text": "large-text",
            };
            toggleButtons.forEach(function(btn) {
              const key = btn.dataset.toggle;
              const className = toggleClassMap[key];
              if (!className) {
                return;
              }
              const stored = localStorage.getItem("ui:" + key);
              if (stored === "1") {
                body.classList.add(className);
                btn.classList.add("active");
              }
              btn.addEventListener("click", function() {
                const enabled = body.classList.toggle(className);
                localStorage.setItem("ui:" + key, enabled ? "1" : "0");
                btn.classList.toggle("active", enabled);
              });
            });

            const feedbackReminder = document.getElementById("feedback-reminder");
            const feedbackReminderClose = document.getElementById("feedback-reminder-close");
            if (feedbackReminder) {
              const hideReminder = function() {
                feedbackReminder.style.display = "none";
              };
              if (feedbackReminderClose) {
                feedbackReminderClose.addEventListener("click", hideReminder);
              }
              window.setTimeout(hideReminder, 9000);
            }

            const selectionFilter = document.getElementById("selection-filter");
            const selectionItems = Array.from(document.querySelectorAll(".selections li"));
            const selectionCount = document.getElementById("selection-count");
            if (selectionFilter) {
              const updateSelectionFilter = function() {
                const needle = selectionFilter.value.trim().toLowerCase();
                let visibleCount = 0;
                selectionItems.forEach(function(item) {
                  const text = item.textContent.toLowerCase();
                  const match = !needle || text.includes(needle);
                  item.style.display = match ? "block" : "none";
                  if (match) {
                    visibleCount += 1;
                  }
                });
                if (selectionCount) {
                  selectionCount.textContent = visibleCount + " " + {{ t('items') | tojson }};
                }
              };
              selectionFilter.addEventListener("input", updateSelectionFilter);
              updateSelectionFilter();
            }

            // Topic jumps are handled server-side to ensure navigation works for any topic.

            const form = document.getElementById("question-form");
            const clearAllDrafts = function() {
              for (let i = localStorage.length - 1; i >= 0; i--) {
                const key = localStorage.key(i);
                if (key && (key.startsWith("draft:") || key.startsWith("draft_"))) {
                  localStorage.removeItem(key);
                }
              }
            };
            const urlParams = new URLSearchParams(window.location.search);
            if (urlParams.get("reset") === "1") {
              clearAllDrafts();
              if (form) {
                form.reset();
                const fields = form.querySelectorAll("input, textarea, select");
                fields.forEach(function(field) {
                  if (field.type === "checkbox" || field.type === "radio") {
                    field.checked = false;
                  } else if (field.tagName === "SELECT") {
                    field.selectedIndex = 0;
                  } else {
                    field.value = "";
                  }
                });
              }
              urlParams.delete("reset");
              const nextUrl = window.location.pathname + (urlParams.toString() ? "?" + urlParams.toString() : "");
              window.history.replaceState({}, "", nextUrl);
            }

            if (form) {
              const storageKey = "draft:" + (form.dataset.qids || "");
              const loadDraft = function() {
                const raw = localStorage.getItem(storageKey);
                if (!raw) {
                  return;
                }
                let data;
                try {
                  data = JSON.parse(raw);
                } catch (err) {
                  return;
                }
                const inputs = form.querySelectorAll("input, textarea, select");
                inputs.forEach(function(el) {
                  if (!el.name) {
                    return;
                  }
                  const value = data[el.name];
                  if (value === undefined) {
                    return;
                  }
                  if (el.type === "checkbox") {
                    el.checked = Array.isArray(value) && value.includes(el.value);
                  } else if (el.type === "radio") {
                    el.checked = value === el.value;
                  } else if (el.tagName === "SELECT") {
                    el.value = value;
                  } else {
                    el.value = value;
                  }
                });
                document.querySelectorAll(".auto-expand").forEach(function(el) {
                  autoExpand(el);
                });
              };
              const saveDraft = function() {
                const data = {};
                const inputs = form.querySelectorAll("input, textarea, select");
                inputs.forEach(function(el) {
                  if (!el.name) {
                    return;
                  }
                  if (el.type === "checkbox") {
                    if (!data[el.name]) {
                      data[el.name] = [];
                    }
                    if (el.checked) {
                      data[el.name].push(el.value);
                    }
                  } else if (el.type === "radio") {
                    if (el.checked) {
                      data[el.name] = el.value;
                    }
                  } else if (el.tagName === "SELECT") {
                    data[el.name] = el.value;
                  } else {
                    data[el.name] = el.value;
                  }
                });
                localStorage.setItem(storageKey, JSON.stringify(data));
              };
              loadDraft();
              form.addEventListener("input", saveDraft);
              form.addEventListener("change", saveDraft);
              form.addEventListener("submit", function(event) {
                const submitter = event.submitter;
                const action = submitter ? submitter.value : "";
                if (action === "reset") {
                  clearAllDrafts();
                }
              });
            }
            document.querySelectorAll('button[name="action"][value="reset"]').forEach(function(btn) {
              btn.addEventListener("click", clearAllDrafts);
            });

            const branchBlocks = Array.from(document.querySelectorAll(".branch-block"));
            const menuSelects = Array.from(document.querySelectorAll(".menu-select"));
            const updateBranches = function() {
              if (!menuSelects.length) {
                return;
              }
              const selected = {};
              menuSelects.forEach(function(sel) {
                selected[sel.dataset.menu] = sel.value;
              });
              if (branchBlocks.length) {
                branchBlocks.forEach(function(block) {
                  const branches = (block.dataset.branches || "").split(",").filter(Boolean);
                  const show = Object.values(selected).some(val => branches.includes(val));
                  block.style.display = show ? "block" : "none";
                });
              }
            };
            menuSelects.forEach(function(sel) {
              sel.addEventListener("change", updateBranches);
            });
            updateBranches();

            const initGraphControls = function(options) {
              const container = document.getElementById(options.containerId);
              const wrapper = document.getElementById(options.wrapperId);
              const expandGraph = document.getElementById(options.expandId);
              const shrinkGraph = document.getElementById(options.shrinkId);
              const zoomIn = document.getElementById(options.zoomInId);
              const zoomOut = document.getElementById(options.zoomOutId);
              const resetBtn = document.getElementById(options.resetId);
              const panButton = document.getElementById(options.panId);
              if (!container || !wrapper) {
                return;
              }
              const svg = wrapper.querySelector("svg");
              const computeInitialScale = function() {
                if (!svg || typeof svg.getBBox !== "function") {
                  return 1.2;
                }
                const box = svg.getBBox();
                if (!box.width || !box.height) {
                  return 1.2;
                }
                const fitX = container.clientWidth / box.width;
                const fitY = container.clientHeight / box.height;
                const fit = Math.min(fitX, fitY) * 1.8;
                return Math.min(Math.max(fit, 0.8), 2.5);
              };
              let scale = computeInitialScale();
              const STEP = 0.3;
              const targetId = wrapper.dataset.targetNode;
              const getTargetNode = function() {
                if (!svg || !targetId) {
                  return null;
                }
                try {
                  const escaped = window.CSS && CSS.escape ? CSS.escape(targetId) : targetId;
                  return svg.querySelector("#" + escaped);
                } catch (err) {
                  return null;
                }
              };
              const applyScale = function() {
                wrapper.style.transform = "scale(" + scale + ")";
              };
              const centerOnTarget = function() {
                const node = getTargetNode();
                if (
                  !node ||
                  typeof node.getBoundingClientRect !== "function" ||
                  typeof container.getBoundingClientRect !== "function"
                ) {
                  return;
                }
                const nodeRect = node.getBoundingClientRect();
                const containerRect = container.getBoundingClientRect();
                const relativeLeft = nodeRect.left - containerRect.left;
                const relativeTop = nodeRect.top - containerRect.top;
                const centerX = relativeLeft + container.scrollLeft + nodeRect.width / 2;
                const centerY = relativeTop + container.scrollTop + nodeRect.height / 2;
                container.scrollLeft = Math.max(centerX - container.clientWidth / 2, 0);
                container.scrollTop = Math.max(centerY - container.clientHeight / 2, 0);
              };
              applyScale();
              centerOnTarget();

              const setGraphExpanded = function(expanded) {
                document.body.classList.toggle(options.expandClass, expanded);
                if (expandGraph) {
                  expandGraph.style.display = expanded ? "none" : "inline-flex";
                }
                if (shrinkGraph) {
                  shrinkGraph.style.display = expanded ? "inline-flex" : "none";
                }
                setTimeout(centerOnTarget, 50);
              };
              if (expandGraph) {
                expandGraph.onclick = function() {
                  setGraphExpanded(true);
                };
              }
              if (shrinkGraph) {
                shrinkGraph.onclick = function() {
                  setGraphExpanded(false);
                };
              }

              if (zoomIn) {
                zoomIn.onclick = function() {
                  scale = Math.min(scale + STEP, 4);
                  applyScale();
                  centerOnTarget();
                };
              }
              if (zoomOut) {
                zoomOut.onclick = function() {
                  scale = Math.max(scale - STEP, 0.2);
                  applyScale();
                  centerOnTarget();
                };
              }
              let panEnabled = false;
              let dragging = false;
              let startX = 0;
              let startY = 0;
              let startScrollLeft = 0;
              let startScrollTop = 0;
              const setPanState = function(enable) {
                panEnabled = enable;
                if (panButton) {
                  panButton.classList.toggle("active", panEnabled);
                }
                container.classList.toggle("panning", panEnabled);
                if (!panEnabled) {
                  container.classList.remove("dragging");
                }
              };
              if (panButton) {
                panButton.onclick = function() {
                  setPanState(!panEnabled);
                };
              }
              container.addEventListener("mousedown", function(e) {
                if (!panEnabled) {
                  return;
                }
                dragging = true;
                container.classList.add("dragging");
                startX = e.clientX;
                startY = e.clientY;
                startScrollLeft = container.scrollLeft;
                startScrollTop = container.scrollTop;
                e.preventDefault();
              });
              container.addEventListener("mousemove", function(e) {
                if (!dragging) {
                  return;
                }
                const dx = e.clientX - startX;
                const dy = e.clientY - startY;
                container.scrollLeft = startScrollLeft - dx;
                container.scrollTop = startScrollTop - dy;
              });
              const endPan = function() {
                dragging = false;
                container.classList.remove("dragging");
              };
              container.addEventListener("mouseup", endPan);
              container.addEventListener("mouseleave", endPan);
              if (resetBtn) {
                resetBtn.onclick = function() {
                  scale = computeInitialScale();
                  applyScale();
                  centerOnTarget();
                };
              }
            };

            initGraphControls({
              containerId: "graph-container",
              wrapperId: "graph-inner",
              expandId: "expand-graph",
              shrinkId: "shrink-graph",
              zoomInId: "zoom-in",
              zoomOutId: "zoom-out",
              resetId: "reset",
              panId: "pan",
              expandClass: "graph-expanded",
            });
            initGraphControls({
              containerId: "report-graph-container",
              wrapperId: "report-graph-inner",
              expandId: "report-expand-graph",
              shrinkId: "report-shrink-graph",
              zoomInId: "report-zoom-in",
              zoomOutId: "report-zoom-out",
              resetId: "report-reset",
              panId: "report-pan",
              expandClass: "report-expanded",
            });
          })();
        </script>
      </body>
    </html>
    """

    return render_template_string(
        template,
        question=question,
        parameter_targets=parameter_targets,
        answered_parameters=completed_displayed_params,
        topic_targets=topic_targets,
        completed_topics=completed_topics,
        unlocked_topics=unlocked_topics,
        selections=selections,
        history=session.get("history", []),
        error=error,
        message=message,
        last_saved=last_saved,
        disabled_map=disabled_map,
        warning_map=warning_map,
        dot_graph=dot_graph,
        decision_tree_svg=decision_tree_svg,
        report_graph_svg=report_graph_svg,
        report_target_id=report_target_id,
        current_node_id=current_node_id,
        show_tree=show_tree,
        show_report=session.get("show_report", False),
        report_kg_enabled=ENABLE_REPORT_KG,
        show_params=show_params,
        collect_aggregated_chain=collect_aggregated_chain,
        questions_chain_full=questions_chain_full,
        branch_map=branch_map,
        menu_qid=menu_qid,
        progress_pct=progress_pct,
        is_admin=is_admin,
        admin_question_nav=admin_question_nav,
        can_back_to_intro=can_back_to_intro,
        show_feedback_hint=show_feedback_hint,
        text_required_ids=text_required_ids,
        selection_map=selection_map,
        qa_summary=qa_summary,
        substitute_placeholders=substitute_placeholders,
        format_rich_text=format_rich_text,
    )


@app.route("/intro-assets/<path:filename>")
def intro_asset(filename: str):
    if filename == "Overview_FR.png":
        return send_from_directory(APP_DIR, filename)
    return send_from_directory(INTRO_ASSETS_DIR, filename)


@app.route("/login", methods=["GET", "POST"])
def legacy_login_redirect():
    """Keep old bookmarks and QR-code links working after login removal."""
    return redirect(url_for("intro"))


@app.route("/intro", methods=["GET", "POST"])
def intro():
    if not intro_page_available():
        session["intro_seen"] = True
        return redirect(url_for("questionnaire"))

    if request.method == "POST":
        session["intro_seen"] = True
        session["show_feedback_hint"] = True
        return redirect(url_for("questionnaire"))

    intro_content = load_intro_content()
    intro_content["sections"] = group_intro_sections(intro_content.get("blocks", []))
    intro_tpl = """
    <!doctype html>
    <html lang="{{ language }}">
      <head>
        <meta charset="utf-8">
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <title>{{ intro.title }}</title>
        <link rel="preconnect" href="https://fonts.googleapis.com">
        <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
        <link href="https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;600;700&family=Manrope:wght@400;500;600;700&display=swap" rel="stylesheet">
        <style>
          .language-switch { display:flex; gap:6px; margin:0; align-items:center; flex-wrap:wrap; }
          .language-switch button { cursor:pointer; padding:8px 12px; border:1px solid #b6c8df; border-radius:10px; background:#fff; color:#0f2e5b; font:inherit; font-weight:700; }
          .language-switch button[aria-pressed="true"] { background:#0f2e5b; color:#fff; }
          .hero-actions-top { gap:12px; flex-wrap:wrap; }
          .language-switch button:focus-visible { outline:3px solid #1c83ff; outline-offset:2px; }
          
          * { box-sizing: border-box; }
          :root {
            --bg-top: #0f2e5b;
            --bg-bottom: #050e3c;
            --panel: #ffffff;
            --panel-border: rgba(15, 23, 42, 0.08);
            --text-primary: #0b142a;
            --text-muted: #42526b;
            --accent: #2f6db3;
            --feedback-yellow: rgba(255, 247, 207, 0.96);
            --feedback-yellow-border: rgba(224, 192, 88, 0.34);
            --shadow: 0 12px 28px rgba(15, 23, 42, 0.08);
          }
          html { font-size: 145%; }
          body {
            margin: 0;
            min-height: 100vh;
            font-family: "Manrope", sans-serif;
            font-size: 1.25rem;
            color: var(--text-primary);
            padding: 4px 6px;
            background:
              radial-gradient(circle at 12% 18%, rgba(108, 180, 238, 0.22), transparent 24%),
              radial-gradient(circle at 88% 8%, rgba(108, 180, 238, 0.16), transparent 22%),
              linear-gradient(180deg, var(--bg-top) 0%, #0b163b 48%, var(--bg-bottom) 100%);
          }
          .page {
            max-width: 2300px;
            width: 100%;
            margin: 0 auto;
          }
          .hero {
            background: var(--panel);
            border: 1px solid var(--panel-border);
            border-radius: 24px;
            box-shadow: var(--shadow);
            padding: 18px 26px 22px;
          }
          .hero-header {
            display: flex;
            justify-content: space-between;
            align-items: flex-start;
            gap: 24px;
          }
          .hero-copy {
            flex: 1;
            min-width: 0;
          }
          .hero-actions-top {
            display: flex;
            align-items: flex-start;
            justify-content: flex-end;
            flex-shrink: 0;
          }
          .hero h1 {
            margin: 0 0 8px;
            font-family: "Space Grotesk", sans-serif;
            font-size: clamp(2rem, 4vw, 3.2rem);
            line-height: 1.03;
          }
          .hero-subtitle {
            color: var(--text-muted);
            max-width: 980px;
            font-size: 1.18rem;
            line-height: 1.6;
          }
          .content {
            display: grid;
            gap: 18px;
            margin-top: 18px;
          }
          .intro-scroll-hint {
            margin-top: 18px;
            padding: 10px 14px;
            border-radius: 14px;
            background: var(--feedback-yellow);
            border: 1px solid var(--feedback-yellow-border);
            color: #6b4a00;
            text-align: center;
            font-size: 0.98rem;
            font-weight: 700;
            line-height: 1.45;
          }
          .intro-scroll-hint .arrow {
            display: block;
            font-size: 1.3rem;
            line-height: 1;
            color: #8c6b00;
            margin-bottom: 6px;
          }
          .block {
            background: var(--panel);
            border: 1px solid var(--panel-border);
            border-radius: 20px;
            box-shadow: var(--shadow);
            padding: 22px 24px;
          }
          .block.highlight-section {
            background: var(--feedback-yellow);
            border-color: var(--feedback-yellow-border);
          }
          .section-title {
            margin: 0 0 14px;
            font-family: "Space Grotesk", sans-serif;
            font-size: 1.56rem;
            line-height: 1.12;
            color: var(--text-primary);
          }
          .section-content {
            display: grid;
            gap: 14px;
          }
          .section-content p, .section-content li, .section-content blockquote {
            font-size: 1.14rem;
            line-height: 1.72;
            color: var(--text-primary);
            margin: 0;
          }
          .section-content p + p { margin-top: 12px; }
          .section-content h2, .section-content h3 {
            margin: 0;
            font-family: "Space Grotesk", sans-serif;
          }
          .section-content h2 { font-size: 1.6rem; }
          .section-content h3 { font-size: 1.24rem; }
          .section-content ul {
            margin: 0;
            padding-left: 1.2rem;
            display: grid;
            gap: 8px;
          }
          .quote {
            border-left: 4px solid rgba(15, 23, 42, 0.15);
            background: #ffffff;
          }
          .quote blockquote {
            color: var(--text-primary);
          }
          .divider {
            height: 1px;
            border-radius: 999px;
            background: linear-gradient(90deg, transparent, rgba(47,109,179,0.35), transparent);
          }
          figure {
            margin: 0;
            display: grid;
            gap: 10px;
          }
          figure img {
            width: 100%;
            max-height: 480px;
            object-fit: contain;
            border-radius: 18px;
            border: 1px solid rgba(15, 23, 42, 0.08);
            background: #ffffff;
          }
          figcaption {
            color: var(--text-muted);
            font-size: 0.94rem;
          }
          a {
            color: var(--accent);
            text-decoration: none;
            font-weight: 600;
          }
          code {
            background: rgba(15, 46, 91, 0.08);
            padding: 2px 6px;
            border-radius: 8px;
            font-size: 0.94em;
          }
          .actions {
            display: flex;
            justify-content: flex-end;
            align-items: center;
            gap: 16px;
            margin-top: 26px;
            padding-top: 10px;
            padding-bottom: 28px;
          }
          .actions form { margin: 0; }
          .continue {
            min-width: 430px;
            padding: 22px 36px;
            border: none;
            border-radius: 16px;
            cursor: pointer;
            font-weight: 700;
            font-size: 1.16rem;
            letter-spacing: 0.01em;
            color: #fff;
            background: linear-gradient(120deg, #2f6db3, #1c83ff);
            box-shadow: 0 14px 28px rgba(28, 131, 255, 0.24);
          }
          .continue:hover {
            transform: translateY(-1px);
            box-shadow: 0 18px 34px rgba(28, 131, 255, 0.28);
          }
          @media (max-width: 760px) {
            .page { width: 100%; margin: 0 auto; }
            .hero, .block { padding: 18px; border-radius: 18px; }
            .hero-header { flex-direction: column; }
            .hero-actions-top { width: 100%; }
            .actions { flex-direction: column; align-items: stretch; }
            .continue { width: 100%; }
          }
        </style>
      </head>
      <body>
        <div class="page">
          <div class="hero">
            <div class="hero-header">
              <div class="hero-copy">
                <h1>{{ intro.title }}</h1>
              </div>
              <div class="hero-actions-top">
                <form method="post" action="{{ url_for('set_language') }}" class="language-switch" aria-label="{{ t('Language') }}">
          <input type="hidden" name="page" value="intro">
          <button type="submit" name="language" value="en" class="header-chip" aria-pressed="{{ 'true' if language == 'en' else 'false' }}">ENG</button>
          <button type="submit" name="language" value="fr" class="header-chip" aria-pressed="{{ 'true' if language == 'fr' else 'false' }}">FR</button>
        </form>
                <form method="post">
                  <button type="submit" class="continue">{{ t('Go to questionnaire') }}</button>
                </form>
              </div>
            </div>
          </div>
          <div class="intro-scroll-hint">
            <span class="arrow">↓</span>
            <span>{{ t('Scroll down for more information.') }}</span>
          </div>
          <div class="content">
            {% for section in intro.sections %}
              {% if section.kind == 'divider' %}
                <div class="divider"></div>
              {% else %}
                {% set heading_text = (section.heading or '') | striptags | lower %}
                <section class="block{% if heading_text == t('feedback and contact') %} highlight-section{% endif %}">
                  {% if section.heading %}
                    <h2 class="section-title">{{ section.heading | safe }}</h2>
                  {% endif %}
                  <div class="section-content">
                    {% for block in section.blocks %}
                      {% if block.kind == 'paragraph' %}
                        <p>{{ block.html | safe }}</p>
                      {% elif block.kind == 'list' %}
                        {{ block.html | safe }}
                      {% elif block.kind == 'quote' %}
                        <div class="quote">
                          <blockquote>{{ block.html | safe }}</blockquote>
                        </div>
                      {% elif block.kind == 'image' %}
                        <figure>
                          <img src="{{ block.src }}" alt="{{ block.alt }}">
                          {% if block.caption %}
                            <figcaption>{{ block.caption }}</figcaption>
                          {% endif %}
                        </figure>
                      {% elif block.kind == 'heading' %}
                        <h3>{{ block.html | safe }}</h3>
                      {% endif %}
                    {% endfor %}
                  </div>
                </section>
              {% endif %}
            {% endfor %}
          </div>
          <div class="actions">
            <form method="post">
              <button type="submit" class="continue">{{ t('Continue to questionnaire') }}</button>
            </form>
          </div>
        </div>
      </body>
    </html>
    """
    return render_template_string(intro_tpl, intro=intro_content)


@app.route("/download-feedback-form")
def download_feedback_form():
    path = APP_DIR / ("Feedback_form_FR.xlsx" if get_language() == "fr" else "Feedback_form.xlsx")
    if not path.exists():
        return Response(t("Feedback form not found."), status=404)
    return send_file(
        path,
        as_attachment=True,
        download_name=path.name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/download-ui-guide")
def download_ui_guide():
    path = APP_DIR / ("ELSC_Project_UI_FR.pdf" if get_language() == "fr" else "ELSC_Project_UI.pdf")
    if not path.exists():
        return Response(t("UI guide not found."), status=404)
    return send_file(
        path,
        as_attachment=True,
        download_name=path.name,
        mimetype="application/pdf",
    )


if __name__ == "__main__":
    app.run(debug=True)

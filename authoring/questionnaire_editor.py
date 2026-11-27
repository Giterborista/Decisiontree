#!/usr/bin/env python3
"""Desktop editor for Questionnaire.xlsx / Initial_set_of_questions.

Goals:
- Preserve structural compatibility for app.py (same columns, same sheet values layout)
- Provide a structured question-block editor plus raw row editing
- Allow save/export with warnings (non-blocking validation)
- Create timestamped backups and autosave snapshots

UI requires PySide6. Parser/validator can run without it:
    python questionnaire_editor.py --validate Questionnaire.xlsx
    python questionnaire_editor.py --roundtrip Questionnaire.xlsx out.xlsx
"""

from __future__ import annotations

import argparse
import copy
import csv
import json
import re
import shutil
import sys
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

from openpyxl import load_workbook

TARGET_SHEET = "Initial_set_of_questions"

CANONICAL_HEADERS = [
    "Q_ID",
    "Assessment standard",
    "Database selection",
    "Contextual information",
    "Reporting requirements",
    "Report_Knowledge_Graph",
    "Main topic",
    "Displayed_Topic",
    "Information_on_Displayed_Topic",
    "Question",
    "Type_of_answer",
    "A_ID",
    "Possible_answer",
    "Next Q_ID",
    "Parameter_connected_to",
    "Displayed_Parameters",
    "Parameters",
    "Default_modelling_presets",
    "Exclude_Answer_if_Default_modelling_presets",
    "Warning_message_Answer_if_Default_modelling_presets",
    "Exclude_Question_if_Default_modelling_presets",
    "Message_for_Text",
    "Information_on_questionnaire",
    "Notes Francesco",
]

PRIMARY_FIELDS = [
    "Q_ID",
    "Displayed_Topic",
    "Information_on_Displayed_Topic",
    "Question",
    "Type_of_answer",
    "Report_Knowledge_Graph",
    "Information_on_questionnaire",
    "Message_for_Text",
    "Main topic",
    "Notes Francesco",
]

BLOCK_TABLE_FIELDS = [
    "Type_of_answer",
    "A_ID",
    "Possible_answer",
    "Next Q_ID",
    "Displayed_Parameters",
    "Parameters",
    "Default_modelling_presets",
    "Exclude_Answer_if_Default_modelling_presets",
    "Warning_message_Answer_if_Default_modelling_presets",
    "Exclude_Question_if_Default_modelling_presets",
    "Message_for_Text",
]

EXCLUDE_COLUMNS = [
    "Exclude_Answer_if_Default_modelling_presets",
    "Exclude_Question_if_Default_modelling_presets",
]

QID_RE = re.compile(r"^Q(\d+)$", re.IGNORECASE)
AID_RE = re.compile(r"^A(\d+)\.(\d+)$", re.IGNORECASE)
AGG_RE = re.compile(r"^Aggregate\[(.*?)\]$", re.IGNORECASE)
MENU_RE = re.compile(r"^Menu(?:\[.*\])?$", re.IGNORECASE)
BRACKET_TOKEN_RE = re.compile(r"\[([^\]]+)\]")


def _is_blank(v: Any) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def _to_str(v: Any) -> str:
    if v is None:
        return ""
    return str(v)


def normalize_key(text: str) -> str:
    return re.sub(r"\s+", " ", _to_str(text)).strip().lower()


@dataclass
class ValidationIssue:
    level: str  # warning | info
    message: str
    row_number: Optional[int] = None  # Excel row number
    qid: Optional[str] = None
    code: str = "general"


@dataclass
class BlockInfo:
    block_index: int
    start: int  # data-row index (0-based, excluding header)
    end: int    # inclusive
    qid: str = ""
    question: str = ""
    qtype: str = ""
    displayed_topic: str = ""


class QuestionnaireSheetModel:
    def __init__(self, path: Path):
        self.path = Path(path)
        self.sheet_name = TARGET_SHEET
        self.headers: List[str] = []
        self.col_index: Dict[str, int] = {}
        self.rows: List[List[Any]] = []  # data rows only (excluding header)
        self.blocks: List[BlockInfo] = []
        self.issues: List[ValidationIssue] = []
        self.dirty: bool = False
        self.last_saved_at: Optional[datetime] = None
        self.last_autosave_at: Optional[datetime] = None
        self._load_from_excel(self.path)

    # -------------------- loading / serialization --------------------
    def _load_from_excel(self, path: Path) -> None:
        # `data_only=True` is important here because many workbooks use Excel formulas
        # for Q_ID/A_ID generation. We want the cached displayed values for editing/parsing.
        wb = load_workbook(path, data_only=True)
        if self.sheet_name not in wb.sheetnames:
            raise ValueError(f"Sheet '{self.sheet_name}' not found in {path}")
        ws = wb[self.sheet_name]
        self.headers = [_to_str(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]
        # Pad headers if workbook has fewer columns than expected; keep exact sheet order if present.
        if len(self.headers) < len(CANONICAL_HEADERS):
            self.headers.extend(CANONICAL_HEADERS[len(self.headers):])
        self.col_index = {h: i for i, h in enumerate(self.headers)}
        self.rows = []
        for r in range(2, ws.max_row + 1):
            row = [ws.cell(r, c).value for c in range(1, len(self.headers) + 1)]
            # Keep rows if any content exists (preserve intentional spacing rows if they have formatting-only? values only here)
            if any(not _is_blank(v) for v in row):
                self.rows.append(row)
        wb.close()
        self.recompute_blocks_and_validation()
        self.dirty = False

    def write_to_workbook(self, out_path: Path, make_backup: bool = True) -> None:
        out_path = Path(out_path)
        if make_backup and out_path.exists():
            self._make_timestamped_backup(out_path)

        wb = load_workbook(self.path if self.path.exists() else out_path)
        if self.sheet_name not in wb.sheetnames:
            raise ValueError(f"Sheet '{self.sheet_name}' not found in workbook")
        ws = wb[self.sheet_name]

        # Ensure header row matches current model order (structural compatibility by values/columns)
        for c, header in enumerate(self.headers, start=1):
            ws.cell(1, c).value = header

        target_total_rows = 1 + len(self.rows)
        if ws.max_row > target_total_rows:
            # Clear extra rows content (don't delete rows to preserve styles/formats when possible)
            for r in range(target_total_rows + 1, ws.max_row + 1):
                for c in range(1, max(ws.max_column, len(self.headers)) + 1):
                    ws.cell(r, c).value = None

        # Write data rows
        for r_idx, row in enumerate(self.rows, start=2):
            for c_idx in range(1, len(self.headers) + 1):
                v = row[c_idx - 1] if c_idx - 1 < len(row) else None
                ws.cell(r_idx, c_idx).value = v

        wb.save(out_path)
        wb.close()
        self.last_saved_at = datetime.now()
        self.path = out_path
        self.dirty = False

    def _make_timestamped_backup(self, path: Path) -> Path:
        backup_dir = path.parent / ".questionnaire_editor_backups"
        backup_dir.mkdir(exist_ok=True)
        stem = path.stem
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = backup_dir / f"{stem}__backup__{ts}{path.suffix}"
        shutil.copy2(path, backup_path)
        return backup_path

    def write_autosave_snapshot(self) -> Path:
        autosave_dir = self.path.parent / ".questionnaire_editor_autosave"
        autosave_dir.mkdir(exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        f = autosave_dir / f"{self.path.stem}__autosave__{ts}.json"
        payload = {
            "source_path": str(self.path),
            "sheet_name": self.sheet_name,
            "headers": self.headers,
            "rows": self.rows,
            "saved_at": datetime.now().isoformat(timespec="seconds"),
        }
        f.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        self.last_autosave_at = datetime.now()
        return f

    def snapshot_state(self) -> Dict[str, Any]:
        """Capture in-memory editable state for undo/redo."""
        return {
            "headers": copy.deepcopy(self.headers),
            "rows": copy.deepcopy(self.rows),
            "path": str(self.path),
            "sheet_name": self.sheet_name,
            "dirty": self.dirty,
        }

    def restore_state(self, snapshot: Dict[str, Any]) -> None:
        self.headers = copy.deepcopy(snapshot["headers"])
        self.rows = copy.deepcopy(snapshot["rows"])
        self.path = Path(snapshot.get("path", str(self.path)))
        self.sheet_name = snapshot.get("sheet_name", self.sheet_name)
        self.col_index = {h: i for i, h in enumerate(self.headers)}
        self.dirty = bool(snapshot.get("dirty", True))
        self.recompute_blocks_and_validation()

    # -------------------- helpers --------------------
    def get_col(self, name: str) -> int:
        if name not in self.col_index:
            # Keep editor resilient to header variants / missing columns
            self.headers.append(name)
            self.col_index[name] = len(self.headers) - 1
            for row in self.rows:
                row.append(None)
        return self.col_index[name]

    def cell(self, row_idx: int, col_name: str) -> Any:
        return self.rows[row_idx][self.get_col(col_name)]

    def set_cell(self, row_idx: int, col_name: str, value: Any) -> None:
        c = self.get_col(col_name)
        while len(self.rows[row_idx]) <= c:
            self.rows[row_idx].append(None)
        self.rows[row_idx][c] = value
        self.dirty = True

    def block_rows(self, block_index: int) -> Tuple[BlockInfo, List[List[Any]]]:
        b = self.blocks[block_index]
        return b, self.rows[b.start : b.end + 1]

    def excel_row_number(self, data_row_idx: int) -> int:
        return data_row_idx + 2

    def mark_changed(self) -> None:
        self.dirty = True

    # -------------------- block parsing --------------------
    def recompute_blocks_and_validation(self) -> None:
        self.blocks = self._compute_blocks()
        self.issues = self.validate()

    def _compute_blocks(self) -> List[BlockInfo]:
        qcol = self.get_col("Q_ID")
        q_text_col = self.get_col("Question")
        qtype_col = self.get_col("Type_of_answer")
        topic_col = self.get_col("Displayed_Topic")
        starts: List[int] = []
        for i, row in enumerate(self.rows):
            qid = _to_str(row[qcol]).strip() if qcol < len(row) else ""
            if qid:
                starts.append(i)
        if not starts and self.rows:
            # Treat whole sheet as one block if malformed
            starts = [0]
        blocks: List[BlockInfo] = []
        for bi, start in enumerate(starts):
            end = (starts[bi + 1] - 1) if (bi + 1 < len(starts)) else (len(self.rows) - 1)
            row = self.rows[start]
            blocks.append(
                BlockInfo(
                    block_index=bi,
                    start=start,
                    end=end,
                    qid=_to_str(row[qcol]).strip(),
                    question=_to_str(row[q_text_col]).strip(),
                    qtype=_to_str(row[qtype_col]).strip(),
                    displayed_topic=_to_str(row[topic_col]).strip(),
                )
            )
        return blocks

    # -------------------- mutations: questions/blocks --------------------
    def _existing_q_numbers(self) -> List[int]:
        nums = []
        for b in self.blocks:
            m = QID_RE.match(b.qid or "")
            if m:
                nums.append(int(m.group(1)))
        return sorted(nums)

    def next_qid(self) -> str:
        nums = self._existing_q_numbers()
        nxt = (nums[-1] + 1) if nums else 1
        return f"Q{nxt}"

    def next_aid_for_q(self, qid: str) -> str:
        qnum = None
        m = QID_RE.match(qid or "")
        if m:
            qnum = int(m.group(1))
        used = []
        acol = self.get_col("A_ID")
        for row in self.rows:
            aid = _to_str(row[acol]).strip()
            am = AID_RE.match(aid)
            if am and qnum is not None and int(am.group(1)) == qnum:
                used.append(int(am.group(2)))
        nxt = (max(used) + 1) if used else 1
        if qnum is None:
            return f"A_NEW.{nxt}"
        return f"A{qnum}.{nxt}"

    def create_blank_question_block(self) -> List[List[Any]]:
        row = [None] * len(self.headers)
        row[self.get_col("Q_ID")] = self.next_qid()
        row[self.get_col("Question")] = "New question"
        row[self.get_col("Type_of_answer")] = "Single"
        row[self.get_col("A_ID")] = self.next_aid_for_q(_to_str(row[self.get_col("Q_ID")]))
        row[self.get_col("Possible_answer")] = "Option 1"
        return [row]

    def insert_block_after(self, block_index: Optional[int]) -> int:
        new_rows = self.create_blank_question_block()
        if block_index is None or not self.blocks:
            insert_at = len(self.rows)
        else:
            insert_at = self.blocks[block_index].end + 1
        self.rows[insert_at:insert_at] = new_rows
        self.mark_changed()
        self.recompute_blocks_and_validation()
        # return new block index
        for i, b in enumerate(self.blocks):
            if b.start == insert_at:
                return i
        return max(0, len(self.blocks) - 1)

    def delete_block(self, block_index: int) -> None:
        b = self.blocks[block_index]
        del self.rows[b.start : b.end + 1]
        self.mark_changed()
        self.recompute_blocks_and_validation()

    def duplicate_block(self, block_index: int) -> int:
        b = self.blocks[block_index]
        clone = copy.deepcopy(self.rows[b.start : b.end + 1])
        new_qid = self.next_qid()
        qcol = self.get_col("Q_ID")
        acol = self.get_col("A_ID")
        old_qid = _to_str(clone[0][qcol]).strip()
        old_qnum = None
        new_qnum = None
        mo = QID_RE.match(old_qid)
        mn = QID_RE.match(new_qid)
        if mo:
            old_qnum = int(mo.group(1))
        if mn:
            new_qnum = int(mn.group(1))
        clone[0][qcol] = new_qid
        for row in clone:
            aid = _to_str(row[acol]).strip()
            m = AID_RE.match(aid)
            if m and old_qnum is not None and new_qnum is not None and int(m.group(1)) == old_qnum:
                row[acol] = f"A{new_qnum}.{m.group(2)}"
        insert_at = b.end + 1
        self.rows[insert_at:insert_at] = clone
        self.mark_changed()
        self.recompute_blocks_and_validation()
        for i, nb in enumerate(self.blocks):
            if nb.start == insert_at:
                return i
        return block_index

    def move_block(self, block_index: int, direction: int) -> Optional[int]:
        if direction not in (-1, 1):
            return None
        new_index = block_index + direction
        if new_index < 0 or new_index >= len(self.blocks):
            return None
        b1 = self.blocks[block_index]
        b2 = self.blocks[new_index]
        # Adjacent swap by contiguous slice replacement. `before` is the earlier block.
        before = b1 if b1.start < b2.start else b2
        after = b2 if before is b1 else b1
        before_slice = copy.deepcopy(self.rows[before.start : before.end + 1])
        after_slice = copy.deepcopy(self.rows[after.start : after.end + 1])
        start = before.start
        end = after.end
        # Swap their order
        replacement = after_slice + before_slice
        self.rows[start : end + 1] = replacement
        self.mark_changed()
        self.recompute_blocks_and_validation()
        return new_index

    def move_block_to(self, block_index: int, target_index: int) -> Optional[int]:
        """Move a block to an arbitrary final index using adjacent swaps.

        Keeps semantics identical to `move_block` (including warning policy in UI:
        references are not auto-updated).
        """
        if not self.blocks:
            return None
        if block_index < 0 or block_index >= len(self.blocks):
            return None
        target_index = max(0, min(target_index, len(self.blocks) - 1))
        if target_index == block_index:
            return block_index
        cur = block_index
        step = 1 if target_index > cur else -1
        while cur != target_index:
            nxt = self.move_block(cur, step)
            if nxt is None:
                return cur
            cur = nxt
        return cur

    # -------------------- smart move / relink --------------------
    def _qid_to_block_index(self) -> Dict[str, int]:
        return {b.qid: i for i, b in enumerate(self.blocks) if b.qid}

    def _block_qids_in_span(self, start_idx: int, end_idx: int) -> List[str]:
        return [b.qid for b in self.blocks[start_idx:end_idx + 1] if b.qid]

    def _iter_block_next_targets(self, block_idx: int) -> List[str]:
        next_col = self.get_col("Next Q_ID")
        b = self.blocks[block_idx]
        out = []
        for ridx in range(b.start, b.end + 1):
            t = _to_str(self.rows[ridx][next_col]).strip()
            if t:
                out.append(t)
        return out

    def _unique_block_next_targets(self, block_idx: int) -> set[str]:
        return set(self._iter_block_next_targets(block_idx))

    def _patch_block_next_target(self, block_idx: int, old_target: str, new_target: Optional[str]) -> int:
        next_col = self.get_col("Next Q_ID")
        b = self.blocks[block_idx]
        count = 0
        for ridx in range(b.start, b.end + 1):
            cur = _to_str(self.rows[ridx][next_col]).strip()
            if cur == old_target:
                self.rows[ridx][next_col] = (new_target if new_target else None)
                count += 1
        if count:
            self.mark_changed()
        return count

    def _set_row_next_target(self, row_idx: int, new_target: Optional[str]) -> int:
        next_col = self.get_col("Next Q_ID")
        cur = _to_str(self.rows[row_idx][next_col]).strip()
        nxt = _to_str(new_target).strip()
        if cur == nxt:
            return 0
        self.rows[row_idx][next_col] = (nxt if nxt else None)
        self.mark_changed()
        return 1

    def _anchor_row_for_block_next(self, block_idx: int) -> Optional[int]:
        """Pick a deterministic row to store a default Next Q_ID for this block.

        Preference: last answer row in the block; fallback to the first (question) row.
        """
        b = self.blocks[block_idx]
        acol = self.get_col("A_ID")
        anchor = None
        for ridx in range(b.start, b.end + 1):
            if _to_str(self.rows[ridx][acol]).strip():
                anchor = ridx
        return anchor if anchor is not None else b.start

    def _force_connect_block_to(self, block_idx: int, target_qid: str, preferred_old_target: Optional[str] = None) -> Tuple[int, str]:
        """Best-effort connect block to target without leaving a hole.

        Returns (count, mode) where mode documents how patching was done.
        """
        uniq = self._unique_block_next_targets(block_idx)
        # Prefer exact branch replacement if we know the branch that should be rerouted.
        if preferred_old_target and preferred_old_target in uniq:
            return self._patch_block_next_target(block_idx, preferred_old_target, target_qid), "exact"
        # If the block is effectively linear (single target), reroute it.
        if len(uniq) == 1:
            only = next(iter(uniq))
            return self._patch_block_next_target(block_idx, only, target_qid), "single-target"
        # If no next target is set, assign one on a deterministic anchor row.
        if not uniq:
            anchor = self._anchor_row_for_block_next(block_idx)
            if anchor is not None:
                return self._set_row_next_target(anchor, target_qid), "anchor-set"
        # Multiple targets and no preferred target: too ambiguous to force safely.
        return 0, "ambiguous"

    def _unique_cluster_external_next_targets(self, start_idx: int, end_idx: int) -> set[str]:
        next_col = self.get_col("Next Q_ID")
        internal_qids = set(self._block_qids_in_span(start_idx, end_idx))
        targets: set[str] = set()
        for bi in range(start_idx, end_idx + 1):
            b = self.blocks[bi]
            for ridx in range(b.start, b.end + 1):
                t = _to_str(self.rows[ridx][next_col]).strip()
                if t and t not in internal_qids:
                    targets.add(t)
        return targets

    def _patch_cluster_next_target(self, start_idx: int, end_idx: int, old_target: str, new_target: Optional[str]) -> int:
        next_col = self.get_col("Next Q_ID")
        count = 0
        for bi in range(start_idx, end_idx + 1):
            b = self.blocks[bi]
            for ridx in range(b.start, b.end + 1):
                cur = _to_str(self.rows[ridx][next_col]).strip()
                if cur == old_target:
                    self.rows[ridx][next_col] = (new_target if new_target else None)
                    count += 1
        if count:
            self.mark_changed()
        return count

    def _force_connect_cluster_to(self, start_idx: int, end_idx: int, target_qid: str, preferred_old_target: Optional[str] = None) -> Tuple[int, str]:
        """Best-effort connect moved cluster to the adjacent next question.

        If possible, patch exact external target(s). Otherwise if there are no external
        targets, set the last block's anchor row. If multiple external targets exist and
        preferred target is unknown, keep them untouched (ambiguous).
        """
        ext = self._unique_cluster_external_next_targets(start_idx, end_idx)
        if preferred_old_target and preferred_old_target in ext:
            return self._patch_cluster_next_target(start_idx, end_idx, preferred_old_target, target_qid), "exact"
        if len(ext) == 1:
            only = next(iter(ext))
            return self._patch_cluster_next_target(start_idx, end_idx, only, target_qid), "single-target"
        if not ext:
            anchor = self._anchor_row_for_block_next(end_idx)
            if anchor is not None:
                return self._set_row_next_target(anchor, target_qid), "anchor-set"
        return 0, "ambiguous"

    def aggregate_cluster_span(self, block_index: int) -> Tuple[int, int, List[str]]:
        """Detect an Aggregate cluster starting at this block.

        Returns (start_idx, end_idx, notes). If no aggregate is found/safe, returns
        the single block span.
        """
        notes: List[str] = []
        if block_index < 0 or block_index >= len(self.blocks):
            return block_index, block_index, notes
        b = self.blocks[block_index]
        type_col = self.get_col("Type_of_answer")
        qid_to_idx = self._qid_to_block_index()
        target_indices: List[int] = []
        for ridx in range(b.start, b.end + 1):
            t = _to_str(self.rows[ridx][type_col]).strip()
            if not t:
                continue
            m = AGG_RE.match(t)
            if not m:
                continue
            inner = m.group(1).strip()
            if not inner:
                continue
            parts = [p.strip() for p in inner.split("-") if p.strip()]
            if not parts:
                continue
            # Accept Aggregate[Q12] or Aggregate[Q12-Q14]
            if len(parts) == 1:
                p = parts[0]
                if p in qid_to_idx:
                    target_indices.append(qid_to_idx[p])
                else:
                    notes.append(f"Aggregate target '{p}' not found.")
            elif len(parts) == 2 and all(re.match(r"^Q\\d+$", p, re.IGNORECASE) for p in parts):
                p1, p2 = parts
                idx1 = qid_to_idx.get(p1)
                idx2 = qid_to_idx.get(p2)
                if idx1 is None or idx2 is None:
                    notes.append(f"Aggregate range '{inner}' has missing question(s).")
                    continue
                lo, hi = sorted((idx1, idx2))
                target_indices.extend(list(range(lo, hi + 1)))
            else:
                # Non-standard aggregate pattern: leave cluster single-block.
                notes.append(f"Aggregate syntax '{t}' not used for cluster move.")
        if not target_indices:
            return block_index, block_index, notes
        max_target = max(target_indices)
        if max_target < block_index:
            notes.append("Aggregate points to earlier block(s); cluster move left as single block.")
            return block_index, block_index, notes
        return block_index, max_target, notes

    def _move_block_span_to(self, span_start: int, span_end: int, target_start_index: int) -> Optional[int]:
        """Move contiguous block span [span_start..span_end] to final start index.

        `target_start_index` is interpreted in the final block order.
        """
        n = len(self.blocks)
        if n == 0:
            return None
        if span_start < 0 or span_end >= n or span_start > span_end:
            return None
        span_len = span_end - span_start + 1
        target_start_index = max(0, min(target_start_index, n - span_len))
        if target_start_index == span_start:
            return span_start

        segments = [copy.deepcopy(self.rows[b.start : b.end + 1]) for b in self.blocks]
        moved = segments[span_start : span_end + 1]
        remainder = segments[:span_start] + segments[span_end + 1 :]
        # target_start_index is expressed in the FINAL block order; in the remainder
        # list there are exactly `target_start_index` blocks before the insertion point.
        insert_pos = target_start_index
        insert_pos = max(0, min(insert_pos, len(remainder)))
        new_segments = remainder[:insert_pos] + moved + remainder[insert_pos:]
        self.rows = [row for seg in new_segments for row in seg]
        self.mark_changed()
        self.recompute_blocks_and_validation()
        return target_start_index

    def smart_move_block_to(self, block_index: int, target_index: int) -> Dict[str, Any]:
        """Move a question (or detected aggregate cluster) and auto-relink safe linear boundaries.

        Returns a report dict for UI messaging.
        """
        report: Dict[str, Any] = {
            "moved": False,
            "cluster_used": False,
            "cluster_span_before": None,
            "cluster_span_after": None,
            "patched": [],
            "skipped": [],
            "notes": [],
            "new_index": None,
        }
        if not self.blocks or block_index < 0 or block_index >= len(self.blocks):
            report["skipped"].append("Invalid source block.")
            return report

        span_start, span_end, cluster_notes = self.aggregate_cluster_span(block_index)
        report["notes"].extend(cluster_notes)
        report["cluster_span_before"] = (span_start, span_end)
        report["cluster_used"] = (span_end > span_start)
        span_len = span_end - span_start + 1
        target_index = max(0, min(target_index, len(self.blocks) - 1))

        # `target_index` is interpreted in FINAL order (start index of moved span).
        # For clusters, e.g. moving span [5..7] down by one means target start becomes 6,
        # which lies numerically inside the old span but is a valid move.
        if target_index == span_start:
            report["skipped"].append("Target position is inside the same block/cluster span.")
            report["new_index"] = span_start
            return report

        # Capture boundary context before move
        old_blocks = copy.deepcopy(self.blocks)
        entry_qid = old_blocks[span_start].qid
        cluster_qids = [b.qid for b in old_blocks[span_start:span_end + 1] if b.qid]
        old_prev_idx = span_start - 1 if span_start > 0 else None
        old_next_idx = span_end + 1 if span_end + 1 < len(old_blocks) else None
        old_prev_qid = old_blocks[old_prev_idx].qid if old_prev_idx is not None else None
        old_next_qid = old_blocks[old_next_idx].qid if old_next_idx is not None else None
        new_predecessor_patched = False

        # Perform move (cluster-aware)
        final_start = self._move_block_span_to(span_start, span_end, target_index)
        if final_start is None:
            report["skipped"].append("Move failed.")
            return report
        report["moved"] = True
        report["new_index"] = final_start

        # Locate moved span after move by entry Q_ID and cluster length
        qid_to_idx_after = self._qid_to_block_index()
        new_span_start = qid_to_idx_after.get(entry_qid, final_start)
        new_span_end = min(len(self.blocks) - 1, new_span_start + span_len - 1)
        report["cluster_span_after"] = (new_span_start, new_span_end)
        new_prev_idx = new_span_start - 1 if new_span_start > 0 else None
        new_next_idx = new_span_end + 1 if new_span_end + 1 < len(self.blocks) else None
        new_prev_qid = self.blocks[new_prev_idx].qid if new_prev_idx is not None else None
        new_next_qid = self.blocks[new_next_idx].qid if new_next_idx is not None else None

        # Safety patch 1: close old hole (old predecessor -> old next), only if predecessor is linear to entry.
        if old_prev_qid and old_next_qid and old_prev_qid not in cluster_qids:
            old_prev_after_idx = self._qid_to_block_index().get(old_prev_qid)
            if old_prev_after_idx is not None:
                count, mode = self._force_connect_block_to(old_prev_after_idx, old_next_qid, preferred_old_target=entry_qid)
                if count:
                    report["patched"].append(f"{old_prev_qid}: -> {old_next_qid} ({count} row(s), {mode})")
                else:
                    uniq = self._unique_block_next_targets(old_prev_after_idx)
                    report["skipped"].append(
                        f"Old predecessor {old_prev_qid} not relinked (branching/ambiguous targets: {sorted(uniq) or ['<none>']})."
                    )
        elif old_prev_qid and old_next_qid is None:
            report["skipped"].append("Old predecessor hole not auto-closed (moved span was at end; no old successor).")

        # Safety patch 2: connect new predecessor -> moved entry.
        if new_prev_qid and new_prev_qid not in cluster_qids:
            new_prev_after_idx = self._qid_to_block_index().get(new_prev_qid)
            if new_prev_after_idx is not None:
                if new_next_qid:
                    count, mode = self._force_connect_block_to(new_prev_after_idx, entry_qid, preferred_old_target=new_next_qid)
                    if count:
                        report["patched"].append(f"{new_prev_qid}: -> {entry_qid} ({count} row(s), {mode})")
                        new_predecessor_patched = True
                    else:
                        uniq = self._unique_block_next_targets(new_prev_after_idx)
                        report["skipped"].append(
                            f"New predecessor {new_prev_qid} not relinked (branching/ambiguous targets: {sorted(uniq) or ['<none>']})."
                        )
                else:
                    count, mode = self._force_connect_block_to(new_prev_after_idx, entry_qid, preferred_old_target=None)
                    if count:
                        report["patched"].append(f"{new_prev_qid}: -> {entry_qid} ({count} row(s), {mode})")
                        new_predecessor_patched = True
                    else:
                        uniq = self._unique_block_next_targets(new_prev_after_idx)
                        report["skipped"].append(
                            f"New predecessor {new_prev_qid} not relinked at end (branching/ambiguous targets: {sorted(uniq) or ['<none>']})."
                        )

        # Safety patch 3: moved span terminal outgoing target -> new successor, only if span is linear externally.
        insertion_side_safe = (new_prev_qid is None) or new_predecessor_patched
        if old_next_qid and new_next_qid and old_next_qid != new_next_qid and insertion_side_safe:
            qid_to_idx_after = self._qid_to_block_index()
            # Recompute span after possible patches
            new_span_start = qid_to_idx_after.get(entry_qid, new_span_start)
            new_span_end = min(len(self.blocks) - 1, new_span_start + span_len - 1)
            count, mode = self._force_connect_cluster_to(new_span_start, new_span_end, new_next_qid, preferred_old_target=old_next_qid)
            if count:
                report["patched"].append(f"Moved span -> {new_next_qid} ({count} row(s), {mode})")
            else:
                ext_targets = self._unique_cluster_external_next_targets(new_span_start, new_span_end)
                report["skipped"].append(
                    f"Moved span outgoing links not relinked (external targets ambiguous: {sorted(ext_targets) or ['<none>']})."
                )
        elif old_next_qid and new_next_qid and old_next_qid != new_next_qid and not insertion_side_safe:
            report["skipped"].append("Moved span outgoing links not relinked because insertion predecessor was ambiguous.")
        elif new_next_qid is None:
            report["notes"].append("Moved span placed at end; outgoing links were not auto-cleared.")

        # Re-validate after patches
        self.recompute_blocks_and_validation()

        # Renumber IDs so the moved question/cluster takes the new structural place
        # and all Q/A references stay coherent for editing.
        ren = self.renumber_question_and_answer_ids()
        report["renumber"] = ren
        return report

    def renumber_question_and_answer_ids(self) -> Dict[str, Any]:
        """Renumber Q_ID/A_ID by current block order and update references.

        Updates:
        - Q_ID (question rows)
        - A_ID prefixes (rows inside each block)
        - Next Q_ID targets
        - Aggregate[Qx-Qy] references in Type_of_answer

        Returns counters for UI reporting.
        """
        report = {
            "qids": 0,
            "aids": 0,
            "next_qids": 0,
            "aggregates": 0,
            "skipped_due_duplicates": False,
        }
        if not self.blocks:
            return report

        # Duplicate Q_IDs make old->new target mapping ambiguous.
        qids = [b.qid for b in self.blocks if b.qid]
        if len(set(qids)) != len(qids):
            report["skipped_due_duplicates"] = True
            return report

        qcol = self.get_col("Q_ID")
        acol = self.get_col("A_ID")
        next_col = self.get_col("Next Q_ID")
        type_col = self.get_col("Type_of_answer")

        old_to_new: Dict[str, str] = {}
        for i, b in enumerate(self.blocks, start=1):
            if b.qid:
                old_to_new[b.qid] = f"Q{i}"

        # Update question row Q_IDs
        for i, b in enumerate(self.blocks, start=1):
            new_qid = f"Q{i}"
            if _to_str(self.rows[b.start][qcol]).strip() != new_qid:
                self.rows[b.start][qcol] = new_qid
                report["qids"] += 1

        # Update A_ID prefixes inside each block
        for i, b in enumerate(self.blocks, start=1):
            for ridx in range(b.start, b.end + 1):
                aid = _to_str(self.rows[ridx][acol]).strip()
                m = AID_RE.match(aid)
                if not m:
                    continue
                suffix = m.group(2)
                new_aid = f"A{i}.{suffix}"
                if aid != new_aid:
                    self.rows[ridx][acol] = new_aid
                    report["aids"] += 1

        # Update Next Q_ID
        for ridx, row in enumerate(self.rows):
            t = _to_str(row[next_col]).strip()
            if t and t in old_to_new and t != old_to_new[t]:
                self.rows[ridx][next_col] = old_to_new[t]
                report["next_qids"] += 1

        # Update Aggregate[...] QID references in Type_of_answer
        qid_token_re = re.compile(r"Q\\d+", re.IGNORECASE)
        for ridx, row in enumerate(self.rows):
            t = _to_str(row[type_col])
            if not t:
                continue
            if "aggregate" not in t.lower():
                continue
            new_t = qid_token_re.sub(lambda m: old_to_new.get(m.group(0), m.group(0)), t)
            if new_t != t:
                self.rows[ridx][type_col] = new_t
                report["aggregates"] += 1

        if any(report.values()):
            self.mark_changed()
            self.recompute_blocks_and_validation()
        return report

    # -------------------- row mutations within block --------------------
    def add_answer_row(self, block_index: int) -> int:
        b = self.blocks[block_index]
        qid = b.qid or self.next_qid()
        row = [None] * len(self.headers)
        row[self.get_col("A_ID")] = self.next_aid_for_q(qid)
        row[self.get_col("Possible_answer")] = "New option"
        row[self.get_col("Next Q_ID")] = ""
        insert_at = b.end + 1
        self.rows.insert(insert_at, row)
        self.mark_changed()
        self.recompute_blocks_and_validation()
        return insert_at - self.blocks[block_index].start

    def add_continuation_row(self, block_index: int) -> int:
        b = self.blocks[block_index]
        row = [None] * len(self.headers)
        row[self.get_col("Parameters")] = "New parameter"
        row[self.get_col("Default_modelling_presets")] = ""
        insert_at = b.end + 1
        self.rows.insert(insert_at, row)
        self.mark_changed()
        self.recompute_blocks_and_validation()
        return insert_at - self.blocks[block_index].start

    def insert_continuation_row_after_abs(self, abs_row_index: int) -> int:
        row = [None] * len(self.headers)
        row[self.get_col("Parameters")] = "New parameter"
        row[self.get_col("Default_modelling_presets")] = ""
        insert_at = max(0, min(abs_row_index + 1, len(self.rows)))
        self.rows.insert(insert_at, row)
        self.mark_changed()
        self.recompute_blocks_and_validation()
        return insert_at

    def delete_answer_group(self, block_index: int, answer_group_index: int) -> None:
        groups = self.answer_groups_for_block(block_index)
        if answer_group_index < 0 or answer_group_index >= len(groups):
            return
        group = groups[answer_group_index]
        to_delete = [group["answer_abs_idx"], *group["linked_abs_idxs"]]
        for abs_idx in sorted(to_delete, reverse=True):
            if 0 <= abs_idx < len(self.rows):
                del self.rows[abs_idx]
        self.mark_changed()
        self.recompute_blocks_and_validation()

    def delete_block_row(self, block_index: int, relative_row_index: int) -> None:
        b = self.blocks[block_index]
        abs_idx = b.start + relative_row_index
        # Keep at least one row in a block
        if b.start == b.end:
            # clear content instead of removing
            self.rows[abs_idx] = [None] * len(self.headers)
            self.rows[abs_idx][self.get_col("Q_ID")] = b.qid or self.next_qid()
            self.rows[abs_idx][self.get_col("Question")] = b.question or "New question"
            self.rows[abs_idx][self.get_col("Type_of_answer")] = b.qtype or "Single"
        else:
            del self.rows[abs_idx]
        self.mark_changed()
        self.recompute_blocks_and_validation()

    # -------------------- validation --------------------
    def _iter_qids(self) -> Iterable[Tuple[int, str]]:
        qcol = self.get_col("Q_ID")
        for i, row in enumerate(self.rows):
            qid = _to_str(row[qcol]).strip()
            if qid:
                yield i, qid

    def _iter_aids(self) -> Iterable[Tuple[int, str]]:
        acol = self.get_col("A_ID")
        for i, row in enumerate(self.rows):
            aid = _to_str(row[acol]).strip()
            if aid:
                yield i, aid

    def validate(self) -> List[ValidationIssue]:
        issues: List[ValidationIssue] = []

        # Header checks
        missing = [h for h in CANONICAL_HEADERS if h not in self.col_index]
        if missing:
            issues.append(ValidationIssue("warning", f"Missing expected columns: {', '.join(missing)}", code="missing_headers"))

        # Duplicates / format checks
        qid_map: Dict[str, List[int]] = {}
        for i, qid in self._iter_qids():
            qid_map.setdefault(qid, []).append(i)
            if not QID_RE.match(qid):
                issues.append(ValidationIssue("warning", f"Q_ID '{qid}' does not match expected format Q<number>", self.excel_row_number(i), qid=qid, code="qid_format"))
        for qid, rows in qid_map.items():
            if len(rows) > 1:
                for i in rows:
                    issues.append(ValidationIssue("warning", f"Duplicate Q_ID '{qid}'", self.excel_row_number(i), qid=qid, code="qid_duplicate"))

        aid_map: Dict[str, List[int]] = {}
        for i, aid in self._iter_aids():
            aid_map.setdefault(aid, []).append(i)
            if not AID_RE.match(aid):
                issues.append(ValidationIssue("warning", f"A_ID '{aid}' does not match expected format A<number>.<number>", self.excel_row_number(i), code="aid_format"))
        for aid, rows in aid_map.items():
            if len(rows) > 1:
                for i in rows:
                    issues.append(ValidationIssue("warning", f"Duplicate A_ID '{aid}'", self.excel_row_number(i), code="aid_duplicate"))

        # Next Q_ID target checks
        next_col = self.get_col("Next Q_ID")
        valid_qids = set(qid_map.keys())
        for i, row in enumerate(self.rows):
            target = _to_str(row[next_col]).strip()
            if not target:
                continue
            if target not in valid_qids:
                issues.append(ValidationIssue("warning", f"Next Q_ID '{target}' does not exist", self.excel_row_number(i), code="next_qid_missing"))

        # Aggregate / Menu syntax in Type_of_answer rows
        type_col = self.get_col("Type_of_answer")
        for i, row in enumerate(self.rows):
            t = _to_str(row[type_col]).strip()
            if not t:
                continue
            if t.lower().startswith("aggregate"):
                m = AGG_RE.match(t)
                if not m:
                    issues.append(ValidationIssue("warning", f"Invalid Aggregate syntax '{t}'", self.excel_row_number(i), code="aggregate_syntax"))
                else:
                    inner = m.group(1).strip()
                    if not inner:
                        issues.append(ValidationIssue("warning", "Empty Aggregate[] target", self.excel_row_number(i), code="aggregate_empty"))
                    else:
                        # Accept Aggregate[Q12] or Aggregate[Q12-Q14]
                        parts = [p.strip() for p in inner.split("-") if p.strip()]
                        if not all(re.match(r"^Q\d+$", p, re.IGNORECASE) for p in parts):
                            issues.append(ValidationIssue("warning", f"Aggregate target '{inner}' should use Q_IDs", self.excel_row_number(i), code="aggregate_target"))
            if MENU_RE.match(t):
                # Informational only; menu options should come from answer rows in same block.
                pass

        # Exclude syntax checks
        # Build first-occurrence map of preset tokens so excludes can only reference
        # values that were already defined earlier in the questionnaire rows.
        preset_col = self.get_col("Default_modelling_presets")
        preset_first_seen: Dict[str, int] = {}

        def _iter_preset_tokens(cell_val: Any) -> Iterable[str]:
            txt = _to_str(cell_val).strip()
            if not txt:
                return []
            # Allow bracketed token groups like [A-C1-C2] and placeholder-style [text]
            if txt.startswith("[") and txt.endswith("]"):
                inner = txt[1:-1].strip()
                if not inner:
                    return []
                # Keep exact inner token for placeholders like [text]
                # and split hyphen-separated code lists.
                if "-" in inner:
                    return [p.strip() for p in inner.split("-") if p.strip()]
                return [inner]
            return [txt]

        for i, row in enumerate(self.rows):
            for tok in _iter_preset_tokens(row[preset_col]):
                preset_first_seen.setdefault(tok, i)

        for col_name in EXCLUDE_COLUMNS:
            c = self.get_col(col_name)
            for i, row in enumerate(self.rows):
                val = _to_str(row[c]).strip()
                if not val:
                    continue
                if not (val.startswith("[") and val.endswith("]")):
                    issues.append(ValidationIssue("warning", f"{col_name} should use bracket syntax like [A-C1-C2]", self.excel_row_number(i), code="exclude_syntax"))
                    continue
                inner = val[1:-1].strip()
                if not inner:
                    issues.append(ValidationIssue("warning", f"{col_name} has empty brackets", self.excel_row_number(i), code="exclude_empty"))
                    continue

                # Semantic validation: exclude tokens should refer to presets already
                # defined in previous rows (not later, not missing).
                exclude_tokens = [p.strip() for p in inner.split("-") if p.strip()]
                unknown_tokens: List[str] = []
                future_tokens: List[str] = []
                for tok in exclude_tokens:
                    first_idx = preset_first_seen.get(tok)
                    if first_idx is None:
                        unknown_tokens.append(tok)
                    elif first_idx >= i:
                        future_tokens.append(tok)
                if unknown_tokens:
                    issues.append(
                        ValidationIssue(
                            "warning",
                            f"{col_name} references preset(s) never defined in previous rows: {', '.join(unknown_tokens)}",
                            self.excel_row_number(i),
                            code="exclude_unknown_preset",
                        )
                    )
                if future_tokens:
                    issues.append(
                        ValidationIssue(
                            "warning",
                            f"{col_name} references preset(s) defined only later (must be defined before): {', '.join(future_tokens)}",
                            self.excel_row_number(i),
                            code="exclude_future_preset",
                        )
                    )

        # Reachability (naive, branch union)
        if self.blocks:
            start_qid = self.blocks[0].qid
            reachable = self._compute_reachable_union(start_qid)
            for b in self.blocks:
                if b.qid and b.qid not in reachable:
                    issues.append(ValidationIssue("warning", f"Question '{b.qid}' appears unreachable from start ({start_qid})", self.excel_row_number(b.start), qid=b.qid, code="unreachable"))

        # Empty block main question rows
        qcol = self.get_col("Question")
        for b in self.blocks:
            if _is_blank(self.rows[b.start][qcol]):
                issues.append(ValidationIssue("warning", f"Block '{b.qid or '(missing Q_ID)'}' has empty Question text", self.excel_row_number(b.start), qid=b.qid, code="empty_question"))

        return issues

    def _compute_reachable_union(self, start_qid: str) -> set[str]:
        q_to_block = {b.qid: b for b in self.blocks if b.qid}
        next_col = self.get_col("Next Q_ID")
        seen: set[str] = set()
        stack = [start_qid]
        while stack:
            qid = stack.pop()
            if not qid or qid in seen or qid not in q_to_block:
                continue
            seen.add(qid)
            b = q_to_block[qid]
            for ridx in range(b.start, b.end + 1):
                target = _to_str(self.rows[ridx][next_col]).strip()
                if target and target not in seen:
                    stack.append(target)
        return seen

    # -------------------- previews / summaries --------------------
    def parsed_block_summary(self, block_index: int) -> Dict[str, Any]:
        b, rows = self.block_rows(block_index)
        idx = self.col_index
        main = rows[0]
        summary = {
            "qid": b.qid,
            "question": _to_str(main[idx.get("Question", 0)]),
            "type": _to_str(main[idx.get("Type_of_answer", 0)]),
            "displayed_topic": _to_str(main[idx.get("Displayed_Topic", 0)]),
            "info_topic": _to_str(main[idx.get("Information_on_Displayed_Topic", 0)]),
            "info_questionnaire": _to_str(main[idx.get("Information_on_questionnaire", 0)]),
            "rows": [],
            "next_qids": [],
            "displayed_parameters": set(),
            "parameters": set(),
        }
        for rel_i, row in enumerate(rows):
            rec = {h: _to_str(row[self.get_col(h)]).strip() for h in BLOCK_TABLE_FIELDS if h in self.col_index}
            rec["row_kind"] = self.classify_row(row, rel_i == 0)
            rec["excel_row"] = self.excel_row_number(b.start + rel_i)
            summary["rows"].append(rec)
            n = rec.get("Next Q_ID", "")
            if n:
                summary["next_qids"].append(n)
            if rec.get("Displayed_Parameters"):
                summary["displayed_parameters"].add(rec["Displayed_Parameters"])
            if rec.get("Parameters"):
                summary["parameters"].add(rec["Parameters"])
        summary["next_qids"] = sorted(set(summary["next_qids"]))
        summary["displayed_parameters"] = sorted(summary["displayed_parameters"])
        summary["parameters"] = sorted(summary["parameters"])
        return summary

    def classify_row(self, row: List[Any], is_first: bool = False) -> str:
        if is_first:
            return "question"
        aid = _to_str(row[self.get_col("A_ID")]).strip()
        p = _to_str(row[self.get_col("Parameters")]).strip()
        dp = _to_str(row[self.get_col("Displayed_Parameters")]).strip()
        t = _to_str(row[self.get_col("Type_of_answer")]).strip()
        if aid:
            return "answer"
        if t:
            return "logic"
        if p or dp:
            return "parameter-link"
        return "continuation"

    def answer_groups_for_block(self, block_index: int) -> List[Dict[str, Any]]:
        """Return answer-centric grouping for a block.

        Each answer row (A_ID present) becomes a group. Rows after it, up to the next
        answer row (or end of block), are treated as linked continuation rows.
        This preserves the sheet's row semantics without hard-coding app.py logic.
        """
        b = self.blocks[block_index]
        acol = self.get_col("A_ID")
        groups: List[Dict[str, Any]] = []
        current: Optional[Dict[str, Any]] = None
        for abs_idx in range(b.start, b.end + 1):
            row = self.rows[abs_idx]
            aid = _to_str(row[acol]).strip()
            rel_idx = abs_idx - b.start
            if aid:
                current = {
                    "answer_abs_idx": abs_idx,
                    "answer_rel_idx": rel_idx,
                    "linked_abs_idxs": [],
                }
                groups.append(current)
            else:
                if current is not None:
                    current["linked_abs_idxs"].append(abs_idx)
        return groups

    def topic_index(self) -> Dict[str, str]:
        """Map displayed topic -> first Q_ID where it appears (first occurrence order)."""
        out: Dict[str, str] = {}
        tcol = self.get_col("Displayed_Topic")
        for b in self.blocks:
            topic = _to_str(self.rows[b.start][tcol]).strip()
            if topic and topic not in out:
                out[topic] = b.qid
        return out

    # -------------------- export helper views --------------------
    def export_questions_answers_rows(self) -> List[Dict[str, str]]:
        qcol = self.get_col("Question")
        acol = self.get_col("A_ID")
        anscol = self.get_col("Possible_answer")
        typecol = self.get_col("Type_of_answer")
        out = []
        for b in self.blocks:
            main_row = self.rows[b.start]
            q_text = _to_str(main_row[qcol]).strip()
            q_type = _to_str(main_row[typecol]).strip()
            for ridx in range(b.start, b.end + 1):
                row = self.rows[ridx]
                aid = _to_str(row[acol]).strip()
                pa = _to_str(row[anscol]).strip()
                if ridx == b.start:
                    out.append({
                        "Q_ID": b.qid,
                        "Question": q_text,
                        "Type_of_answer": q_type,
                        "A_ID": aid,
                        "Possible_answer": pa,
                    })
                elif aid or pa:
                    out.append({
                        "Q_ID": b.qid,
                        "Question": "",
                        "Type_of_answer": _to_str(row[typecol]).strip(),
                        "A_ID": aid,
                        "Possible_answer": pa,
                    })
        return out


# -----------------------------------------------------------------------------
# Optional PySide6 UI (import lazily so CLI validation works without it)
# -----------------------------------------------------------------------------

def launch_editor(initial_path: Optional[Path] = None) -> int:
    try:
        from PySide6.QtCore import Qt, QTimer, QSize, Signal
        from PySide6.QtGui import QAction, QColor
        from PySide6.QtWidgets import (
            QApplication,
            QFileDialog,
            QFormLayout,
            QHBoxLayout,
            QLabel,
            QLineEdit,
            QListWidget,
            QListWidgetItem,
            QMainWindow,
            QMessageBox,
            QPushButton,
            QPlainTextEdit,
            QScrollArea,
            QSplitter,
            QStatusBar,
            QTableWidget,
            QTableWidgetItem,
            QTabWidget,
            QTextBrowser,
            QToolBar,
            QVBoxLayout,
            QWidget,
            QAbstractItemView,
            QHeaderView,
            QSizePolicy,
        )
    except Exception as e:
        print("PySide6 is required for the desktop UI. Install with: pip install PySide6", file=sys.stderr)
        print(f"Import error: {e}", file=sys.stderr)
        return 2

    class DraggableBlockListWidget(QListWidget):
        """Navigator list with drag-and-drop reorder support.

        Emits visible-source and visible-final indexes. The editor maps these
        directly to model indexes only when the list is unfiltered.
        """

        blocksReordered = Signal(int, int)

        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self.setDragDropMode(QAbstractItemView.InternalMove)
            self.setDefaultDropAction(Qt.MoveAction)
            self.setDropIndicatorShown(True)

        def dropEvent(self, event):
            src_item = self.currentItem()
            if src_item is None:
                event.ignore()
                return

            src_vis_row = self.row(src_item)
            if src_vis_row < 0:
                event.ignore()
                return

            try:
                pos = event.position().toPoint()
            except Exception:
                pos = event.pos()

            idx_at = self.indexAt(pos)
            target_vis_row = idx_at.row()
            if target_vis_row < 0:
                insert_pos = self.count()
            else:
                target_item = self.item(target_vis_row)
                rect = self.visualItemRect(target_item)
                drop_after = pos.y() > rect.center().y()
                insert_pos = target_vis_row + (1 if drop_after else 0)

            final_vis_index = insert_pos - 1 if insert_pos > src_vis_row else insert_pos
            final_vis_index = max(0, min(final_vis_index, self.count() - 1))
            if final_vis_index == src_vis_row:
                event.ignore()
                return

            # Do not let Qt mutate only the visual list; the backing sheet model
            # must own ordering. We emit a reorder request instead.
            event.acceptProposedAction()
            self.blocksReordered.emit(src_vis_row, final_vis_index)

    class CommitPlainTextEdit(QPlainTextEdit):
        """QPlainTextEdit that emits a commit signal on focus loss.

        This avoids rebuilding the whole editor UI on every keystroke.
        """

        commitRequested = Signal()

        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self._auto_height_enabled = False
            self._auto_min_lines = 1
            self._auto_max_lines = 8
            self.textChanged.connect(self._update_auto_height)

        def set_auto_height(self, min_lines: int = 1, max_lines: int = 8):
            self._auto_height_enabled = True
            self._auto_min_lines = max(1, int(min_lines))
            self._auto_max_lines = max(self._auto_min_lines, int(max_lines))
            self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
            self._update_auto_height()

        def _update_auto_height(self):
            if not self._auto_height_enabled:
                return
            try:
                line_h = self.fontMetrics().lineSpacing()
                frame = self.frameWidth() * 2
                doc_margin = int(self.document().documentMargin() * 2)
                # Document layout height reflects wrapped lines too.
                doc_h = int(self.document().documentLayout().documentSize().height())
                min_h = line_h * self._auto_min_lines + frame + doc_margin + 6
                max_h = line_h * self._auto_max_lines + frame + doc_margin + 10
                target_h = max(min_h, min(doc_h + frame + doc_margin + 6, max_h))
                self.setMinimumHeight(min_h)
                self.setMaximumHeight(max_h)
                self.setFixedHeight(target_h)
                needs_scroll = (doc_h + frame + doc_margin + 6) > max_h
                self.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded if needs_scroll else Qt.ScrollBarAlwaysOff)
            except Exception:
                # Safe fallback: keep compact single-line-ish height
                self.setMinimumHeight(30)
                self.setMaximumHeight(140)

        def resizeEvent(self, event):
            super().resizeEvent(event)
            self._update_auto_height()

        def focusOutEvent(self, event):
            super().focusOutEvent(event)
            self.commitRequested.emit()

    class EditorWindow(QMainWindow):
        def __init__(self, path: Optional[Path] = None):
            super().__init__()
            self.setWindowTitle("Questionnaire Editor (Initial_set_of_questions)")
            # Start large but adapt to the actual screen to avoid going off-screen vertically.
            try:
                screen = self.screen()
                if screen is None:
                    app = QApplication.instance()
                    screen = app.primaryScreen() if app else None
                if screen is not None:
                    ag = screen.availableGeometry()
                    self.resize(min(1600, int(ag.width() * 0.95)), min(980, int(ag.height() * 0.90)))
                else:
                    self.resize(1600, 980)
            except Exception:
                self.resize(1600, 980)
            self.setMinimumSize(1100, 680)
            self.model: Optional[QuestionnaireSheetModel] = None
            self.current_block_index: Optional[int] = None
            self._updating_ui = False
            self._answer_row_map: List[int] = []  # rel row idx -> table row mapping
            self._raw_row_map: List[int] = []
            self._answer_groups: List[Dict[str, Any]] = []
            self._selected_answer_group_idx: Optional[int] = None
            self._linked_param_row_map: List[int] = []  # absolute row indexes for selected answer linked rows
            self._linked_card_field_widgets: Dict[Tuple[int, str], QWidget] = {}
            self._question_logic_card_field_widgets: Dict[Tuple[int, str], QWidget] = {}
            self._undo_stack: List[Dict[str, Any]] = []
            self._undo_limit = 100

            self._build_ui()
            self._apply_professional_theme()
            self._connect_signals()
            self._setup_autosave()

            if path:
                self.load_file(path)

        # ---- UI construction ----
        def _build_ui(self):
            self.status = QStatusBar()
            self.status.setObjectName("StatusBar")
            self.setStatusBar(self.status)

            # Toolbar
            tb = QToolBar("Main")
            tb.setObjectName("MainToolbar")
            tb.setIconSize(QSize(16, 16))
            tb.setMovable(False)
            tb.setFloatable(False)
            self.addToolBar(tb)

            self.act_open = QAction("Open", self)
            self.act_undo = QAction("Undo", self)
            self.act_undo.setShortcut("Ctrl+Z")
            self.act_undo.setEnabled(False)
            self.act_save = QAction("Save", self)
            self.act_save_as = QAction("Save As", self)
            self.act_validate = QAction("Validate", self)
            self.act_export_csv = QAction("Export Q&A CSV", self)
            self.act_add_block = QAction("Add Question", self)
            self.act_dup_block = QAction("Duplicate", self)
            self.act_del_block = QAction("Delete", self)
            self.act_move_up = QAction("Move Up", self)
            self.act_move_down = QAction("Move Down", self)
            for act in [
                self.act_open,
                self.act_undo,
                self.act_save,
                self.act_save_as,
                self.act_validate,
                self.act_export_csv,
                self.act_add_block,
                self.act_dup_block,
                self.act_del_block,
                self.act_move_up,
                self.act_move_down,
            ]:
                tb.addAction(act)
                if act in (self.act_undo, self.act_save_as, self.act_export_csv, self.act_del_block):
                    tb.addSeparator()

            # Layout
            root = QWidget()
            root.setObjectName("Root")
            self.setCentralWidget(root)
            root_layout = QVBoxLayout(root)
            root_layout.setContentsMargins(10, 10, 10, 10)
            root_layout.setSpacing(10)

            self.main_split = QSplitter(Qt.Horizontal)
            self.main_split.setObjectName("MainSplit")
            root_layout.addWidget(self.main_split, 1)

            # Left: navigator
            left = QWidget()
            left.setObjectName("LeftPanel")
            left_layout = QVBoxLayout(left)
            left_layout.setContentsMargins(12, 12, 12, 12)
            left_layout.setSpacing(8)
            left_title = QLabel("Questions")
            left_title.setProperty("role", "panelTitle")
            left_subtitle = QLabel("Search, inspect, and reorder question blocks")
            left_subtitle.setProperty("role", "panelSubtitle")
            left_layout.addWidget(left_title)
            left_layout.addWidget(left_subtitle)
            self.search_edit = QLineEdit()
            self.search_edit.setObjectName("SearchEdit")
            self.search_edit.setPlaceholderText("Search by Q_ID / topic / question...")
            left_layout.addWidget(self.search_edit)
            self.block_list = DraggableBlockListWidget()
            self.block_list.setObjectName("NavigatorList")
            self.block_list.setSelectionMode(QAbstractItemView.SingleSelection)
            left_layout.addWidget(self.block_list, 1)

            left_btns = QHBoxLayout()
            left_btns.setSpacing(6)
            self.btn_add = QPushButton("Add")
            self.btn_add.setProperty("variant", "primary")
            self.btn_dup = QPushButton("Duplicate")
            self.btn_del = QPushButton("Delete")
            self.btn_del.setProperty("variant", "danger")
            left_btns.addWidget(self.btn_add)
            left_btns.addWidget(self.btn_dup)
            left_btns.addWidget(self.btn_del)
            left_layout.addLayout(left_btns)
            move_btns = QHBoxLayout()
            move_btns.setSpacing(6)
            self.btn_up = QPushButton("Move Up")
            self.btn_down = QPushButton("Move Down")
            move_btns.addWidget(self.btn_up)
            move_btns.addWidget(self.btn_down)
            left_layout.addLayout(move_btns)

            # Center: tabs (structured/raw/preview)
            center = QWidget()
            center.setObjectName("CenterPanel")
            center_layout = QVBoxLayout(center)
            center_layout.setContentsMargins(12, 12, 12, 12)
            center_layout.setSpacing(8)
            center_title = QLabel("Editor")
            center_title.setProperty("role", "panelTitle")
            center_subtitle = QLabel("Structured editing, raw rows, and parser preview")
            center_subtitle.setProperty("role", "panelSubtitle")
            center_layout.addWidget(center_title)
            center_layout.addWidget(center_subtitle)
            self.tabs = QTabWidget()
            self.tabs.setObjectName("EditorTabs")
            self.tabs.setDocumentMode(True)
            center_layout.addWidget(self.tabs, 1)

            # Structured tab
            self.tab_structured = QWidget()
            structured_outer_layout = QVBoxLayout(self.tab_structured)
            structured_outer_layout.setContentsMargins(0, 0, 0, 0)
            structured_outer_layout.setSpacing(0)
            self.structured_scroll = QScrollArea()
            self.structured_scroll.setObjectName("StructuredScroll")
            self.structured_scroll.setWidgetResizable(True)
            self.structured_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
            self.structured_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
            structured_outer_layout.addWidget(self.structured_scroll)

            self.structured_inner = QWidget()
            self.structured_inner.setObjectName("StructuredInner")
            self.structured_scroll.setWidget(self.structured_inner)

            st_layout = QVBoxLayout(self.structured_inner)
            st_layout.setContentsMargins(8, 8, 8, 8)
            st_layout.setSpacing(8)

            self.form_widget = QWidget()
            self.form_widget.setObjectName("FormCard")
            self.form_layout = QFormLayout(self.form_widget)
            self.form_layout.setContentsMargins(12, 12, 12, 12)
            self.form_layout.setSpacing(8)
            self.form_layout.setHorizontalSpacing(12)
            self.form_layout.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)
            self.form_layout.setFormAlignment(Qt.AlignLeft | Qt.AlignTop)
            self.form_layout.setLabelAlignment(Qt.AlignRight | Qt.AlignTop)
            self.field_widgets: Dict[str, QWidget] = {}
            self.field_editors_meta: Dict[str, str] = {}

            for field_name in PRIMARY_FIELDS:
                if field_name in ("Question", "Information_on_Displayed_Topic", "Information_on_questionnaire", "Notes Francesco"):
                    w = CommitPlainTextEdit()
                    w.set_auto_height(min_lines=1, max_lines=8)
                    self.field_editors_meta[field_name] = "plain"
                else:
                    w = QLineEdit()
                    self.field_editors_meta[field_name] = "line"
                w.setObjectName("FieldEditor")
                w.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
                self.field_widgets[field_name] = w
                self.form_layout.addRow(QLabel(field_name), w)
            st_layout.addWidget(self.form_widget)

            # Answer-centric manager (better UX for answer -> parameters editing)
            self.answer_manager_label = QLabel("Answers & linked parameters (answer-focused editing)")
            self.answer_manager_label.setObjectName("SectionLabel")
            st_layout.addWidget(self.answer_manager_label)

            self.question_logic_label = QLabel("Question-wide answer logic (applies to the full answer set)")
            self.question_logic_label.setObjectName("HelperLabel")
            self.question_logic_label.setWordWrap(True)
            st_layout.addWidget(self.question_logic_label)
            self.question_logic_card = QWidget()
            self.question_logic_card.setObjectName("AnswerDetailCard")
            self.question_logic_form = QFormLayout(self.question_logic_card)
            self.question_logic_form.setContentsMargins(10, 10, 10, 10)
            self.question_logic_form.setSpacing(6)
            self.question_logic_form.setHorizontalSpacing(12)
            self.question_logic_form.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)
            self.question_logic_form.setFormAlignment(Qt.AlignLeft | Qt.AlignTop)
            self.question_logic_form.setLabelAlignment(Qt.AlignRight | Qt.AlignTop)
            self.question_logic_type_edit = QLineEdit()
            self.question_logic_type_edit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
            self.question_logic_msg_edit = CommitPlainTextEdit()
            self.question_logic_msg_edit.set_auto_height(min_lines=1, max_lines=4)
            self.question_logic_msg_edit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
            self.question_logic_form.addRow(QLabel("Type_of_answer"), self.question_logic_type_edit)
            self.question_logic_form.addRow(QLabel("Message_for_Text"), self.question_logic_msg_edit)
            st_layout.addWidget(self.question_logic_card)
            self.question_logic_overview = QTextBrowser()
            self.question_logic_overview.setObjectName("QuestionLogicOverview")
            self.question_logic_overview.setOpenExternalLinks(False)
            self.question_logic_overview.setMinimumHeight(44)
            self.question_logic_overview.setMaximumHeight(140)
            st_layout.addWidget(self.question_logic_overview)
            self.question_logic_rows_scroll = QScrollArea()
            self.question_logic_rows_scroll.setWidgetResizable(True)
            self.question_logic_rows_scroll.setObjectName("QuestionLogicRowsScroll")
            self.question_logic_rows_container = QWidget()
            self.question_logic_rows_layout = QVBoxLayout(self.question_logic_rows_container)
            self.question_logic_rows_layout.setContentsMargins(0, 0, 0, 0)
            self.question_logic_rows_layout.setSpacing(8)
            self.question_logic_rows_layout.addStretch(1)
            self.question_logic_rows_scroll.setWidget(self.question_logic_rows_container)
            self.question_logic_rows_scroll.setMinimumHeight(60)
            self.question_logic_rows_scroll.setMaximumHeight(280)
            st_layout.addWidget(self.question_logic_rows_scroll)

            self.answer_manager_split = QSplitter(Qt.Horizontal)
            self.answer_manager_split.setObjectName("AnswerManagerSplit")
            st_layout.addWidget(self.answer_manager_split, 1)

            answer_left = QWidget()
            answer_left.setObjectName("AnswerManagerLeft")
            answer_left_layout = QVBoxLayout(answer_left)
            answer_left_layout.setContentsMargins(8, 8, 8, 8)
            answer_left_layout.setSpacing(6)
            self.answers_table_hint = QLabel("Select an answer row to edit its parameters and logic links.")
            self.answers_table_hint.setObjectName("HelperLabel")
            self.answers_table_hint.setWordWrap(True)
            answer_left_layout.addWidget(self.answers_table_hint)
            self.answers_table = QTableWidget(0, 5)
            self.answers_table.setObjectName("AnswersTable")
            self.answers_table.setHorizontalHeaderLabels(["ExcelRow", "A_ID", "Answer", "Next Q_ID", "Linked rows"])
            self.answers_table.setSelectionBehavior(QAbstractItemView.SelectRows)
            self.answers_table.setSelectionMode(QAbstractItemView.SingleSelection)
            self.answers_table.setAlternatingRowColors(True)
            self.answers_table.setShowGrid(False)
            self.answers_table.verticalHeader().setVisible(False)
            self.answers_table.horizontalHeader().setStretchLastSection(True)
            self.answers_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
            self.answers_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)  # Answer text
            answer_left_layout.addWidget(self.answers_table, 1)
            answer_left_btns = QHBoxLayout()
            answer_left_btns.setSpacing(6)
            self.btn_add_answer_row_quick = QPushButton("Add answer")
            self.btn_add_answer_row_quick.setProperty("variant", "primary")
            self.btn_del_answer_row_quick = QPushButton("Delete answer")
            self.btn_del_answer_row_quick.setProperty("variant", "danger")
            answer_left_btns.addWidget(self.btn_add_answer_row_quick)
            answer_left_btns.addWidget(self.btn_del_answer_row_quick)
            answer_left_layout.addLayout(answer_left_btns)
            self.answer_manager_split.addWidget(answer_left)

            answer_right = QWidget()
            answer_right.setObjectName("AnswerManagerRight")
            answer_right_layout = QVBoxLayout(answer_right)
            answer_right_layout.setContentsMargins(8, 8, 8, 8)
            answer_right_layout.setSpacing(8)

            self.answer_detail_card = QWidget()
            self.answer_detail_card.setObjectName("AnswerDetailCard")
            self.answer_detail_form = QFormLayout(self.answer_detail_card)
            self.answer_detail_form.setContentsMargins(10, 10, 10, 10)
            self.answer_detail_form.setSpacing(6)
            self.answer_detail_form.setHorizontalSpacing(12)
            self.answer_detail_form.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)
            self.answer_detail_form.setFormAlignment(Qt.AlignLeft | Qt.AlignTop)
            self.answer_detail_form.setLabelAlignment(Qt.AlignRight | Qt.AlignTop)
            self.answer_detail_widgets: Dict[str, QWidget] = {}
            self.answer_detail_field_types: Dict[str, str] = {}
            self.answer_detail_core_fields = [
                "A_ID",
                "Possible_answer",
                "Next Q_ID",
                "Displayed_Parameters",
                "Parameters",
                "Default_modelling_presets",
            ]
            answer_detail_fields = [
                *self.answer_detail_core_fields,
            ]
            for field_name in answer_detail_fields:
                if field_name in ("Possible_answer", "Warning_message_Answer_if_Default_modelling_presets", "Message_for_Text"):
                    w = CommitPlainTextEdit()
                    w.set_auto_height(min_lines=1, max_lines=6)
                    self.answer_detail_field_types[field_name] = "plain"
                else:
                    w = QLineEdit()
                    self.answer_detail_field_types[field_name] = "line"
                w.setObjectName("AnswerDetailEditor")
                w.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
                self.answer_detail_widgets[field_name] = w
                self.answer_detail_form.addRow(QLabel(field_name), w)
            answer_right_layout.addWidget(self.answer_detail_card)

            self.answer_mappings_title = QLabel("Connected mappings for this answer")
            self.answer_mappings_title.setObjectName("SectionLabel")
            answer_right_layout.addWidget(self.answer_mappings_title)
            self.linked_cards_scroll = QScrollArea()
            self.linked_cards_scroll.setWidgetResizable(True)
            self.linked_cards_scroll.setObjectName("LinkedCardsScroll")
            self.linked_cards_container = QWidget()
            self.linked_cards_layout = QVBoxLayout(self.linked_cards_container)
            self.linked_cards_layout.setContentsMargins(0, 0, 0, 0)
            self.linked_cards_layout.setSpacing(8)
            self.linked_cards_layout.addStretch(1)
            self.linked_cards_scroll.setWidget(self.linked_cards_container)
            self.linked_cards_scroll.setMinimumHeight(160)
            self.linked_cards_scroll.setMaximumHeight(520)
            answer_right_layout.addWidget(self.linked_cards_scroll, 1)

            self.linked_rows_label = QLabel("Linked continuation rows for selected answer (parameters / presets / messages)")
            self.linked_rows_label.setObjectName("HelperLabel")
            self.linked_rows_label.setWordWrap(True)
            self.linked_rows_label.hide()

            self.linked_params_table = QTableWidget(0, 9)
            self.linked_params_table.setObjectName("LinkedParamsTable")
            self.linked_params_table.setHorizontalHeaderLabels([
                "ExcelRow",
                "Kind",
                "Displayed_Parameters",
                "Parameters",
                "Default_modelling_presets",
                "Message_for_Text",
                "Exclude_Answer_if_Default_modelling_presets",
                "Warning_message_Answer_if_Default_modelling_presets",
                "Exclude_Question_if_Default_modelling_presets",
            ])
            self.linked_params_table.setSelectionBehavior(QAbstractItemView.SelectRows)
            self.linked_params_table.setSelectionMode(QAbstractItemView.SingleSelection)
            self.linked_params_table.setAlternatingRowColors(True)
            self.linked_params_table.setShowGrid(False)
            self.linked_params_table.setWordWrap(True)
            self.linked_params_table.verticalHeader().setVisible(False)
            self.linked_params_table.horizontalHeader().setStretchLastSection(True)
            linked_header = self.linked_params_table.horizontalHeader()
            linked_header.setSectionResizeMode(QHeaderView.ResizeToContents)
            for idx in (2, 3, 4, 5):
                linked_header.setSectionResizeMode(idx, QHeaderView.Stretch)
            for idx in (6, 7, 8):
                linked_header.setSectionResizeMode(idx, QHeaderView.Interactive)
            self.linked_params_table.setColumnWidth(6, 150)
            self.linked_params_table.setColumnWidth(7, 240)
            self.linked_params_table.setColumnWidth(8, 180)
            answer_right_layout.addWidget(self.linked_params_table, 0)
            self.linked_params_table.hide()

            linked_btns = QHBoxLayout()
            linked_btns.setSpacing(6)
            self.btn_add_linked_row = QPushButton("Add linked parameter row")
            self.btn_add_linked_row.setProperty("variant", "primary")
            self.btn_del_linked_row = QPushButton("Delete linked row")
            self.btn_del_linked_row.setProperty("variant", "danger")
            linked_btns.addWidget(self.btn_add_linked_row)
            linked_btns.addWidget(self.btn_del_linked_row)
            answer_right_layout.addLayout(linked_btns)
            self.btn_del_linked_row.hide()

            self.answer_manager_split.addWidget(answer_right)
            self.answer_manager_split.setSizes([420, 700])

            self.block_rows_label = QLabel("Block rows (editable subset). Use Raw rows tab for full control.")
            self.block_rows_label.setObjectName("HelperLabel")
            self.block_rows_label.setWordWrap(True)
            st_layout.addWidget(self.block_rows_label)
            self.block_rows_table = QTableWidget(0, 2 + len(BLOCK_TABLE_FIELDS))
            self.block_rows_table.setObjectName("BlockRowsTable")
            self.block_rows_table.setHorizontalHeaderLabels(["ExcelRow", "Kind"] + BLOCK_TABLE_FIELDS)
            self.block_rows_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
            self.block_rows_table.horizontalHeader().setStretchLastSection(True)
            self.block_rows_table.setSelectionBehavior(QAbstractItemView.SelectRows)
            self.block_rows_table.setAlternatingRowColors(True)
            self.block_rows_table.setShowGrid(False)
            self.block_rows_table.setWordWrap(True)
            self.block_rows_table.verticalHeader().setVisible(False)
            st_layout.addWidget(self.block_rows_table, 1)

            block_btns = QHBoxLayout()
            block_btns.setSpacing(6)
            self.btn_add_answer_row = QPushButton("Add Answer Row")
            self.btn_add_answer_row.setProperty("variant", "primary")
            self.btn_add_cont_row = QPushButton("Add Continuation Row")
            self.btn_del_block_row = QPushButton("Delete Selected Row")
            self.btn_del_block_row.setProperty("variant", "danger")
            block_btns.addWidget(self.btn_add_answer_row)
            block_btns.addWidget(self.btn_add_cont_row)
            block_btns.addWidget(self.btn_del_block_row)
            st_layout.addLayout(block_btns)
            # Keep these controls available in code/legacy workflows, but hide them from the
            # structured tab to focus the UI on answer-centric editing.
            self.block_rows_label.hide()
            self.block_rows_table.hide()
            self.btn_add_answer_row.hide()
            self.btn_add_cont_row.hide()
            self.btn_del_block_row.hide()

            # Raw tab
            self.tab_raw = QWidget()
            raw_layout = QVBoxLayout(self.tab_raw)
            raw_layout.setContentsMargins(8, 8, 8, 8)
            raw_layout.setSpacing(8)
            self.raw_info = QLabel("Raw rows for selected question block (full control, exact sheet rows).")
            self.raw_info.setObjectName("HelperLabel")
            self.raw_info.setWordWrap(True)
            raw_layout.addWidget(self.raw_info)
            self.raw_table = QTableWidget(0, 0)
            self.raw_table.setObjectName("RawTable")
            self.raw_table.setSelectionBehavior(QAbstractItemView.SelectRows)
            self.raw_table.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
            self.raw_table.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
            self.raw_table.setAlternatingRowColors(True)
            self.raw_table.setShowGrid(False)
            raw_layout.addWidget(self.raw_table, 1)

            # Preview tab
            self.tab_preview = QWidget()
            pv_layout = QVBoxLayout(self.tab_preview)
            pv_layout.setContentsMargins(8, 8, 8, 8)
            self.preview_browser = QTextBrowser()
            self.preview_browser.setObjectName("PreviewBrowser")
            pv_layout.addWidget(self.preview_browser, 1)

            self.tabs.addTab(self.tab_structured, "Structured editor")
            self.tabs.addTab(self.tab_raw, "Raw rows")
            # Preview tab intentionally not added: user requested answer-focused workflow.

            # Right: validation / inspector
            right = QWidget()
            right.setObjectName("RightPanel")
            right_layout = QVBoxLayout(right)
            right_layout.setContentsMargins(12, 12, 12, 12)
            right_layout.setSpacing(8)
            right_title = QLabel("Validation & Inspector")
            right_title.setProperty("role", "panelTitle")
            right_subtitle = QLabel("Warnings, parsing summary, and navigation diagnostics")
            right_subtitle.setProperty("role", "panelSubtitle")
            right_layout.addWidget(right_title)
            right_layout.addWidget(right_subtitle)
            self.validation_summary = QLabel("Warnings: -")
            self.validation_summary.setObjectName("ValidationSummary")
            right_layout.addWidget(self.validation_summary)
            self.issue_list = QListWidget()
            self.issue_list.setObjectName("IssueList")
            self.issue_list.setAlternatingRowColors(True)
            self.issue_list.setWordWrap(True)
            self.issue_list.setTextElideMode(Qt.ElideNone)
            self.issue_list.setUniformItemSizes(False)
            right_layout.addWidget(self.issue_list, 1)
            self.parsed_summary = None

            self.main_split.addWidget(left)
            self.main_split.addWidget(center)
            self.main_split.addWidget(right)
            self.main_split.setSizes([360, 900, 400])

        def _apply_professional_theme(self):
            # Strong but neutral modern light theme for a desktop productivity tool.
            self.setStyleSheet(
                """
                QMainWindow {
                    background: #eef2f7;
                    color: #0f172a;
                }

                QWidget#Root {
                    background: #eef2f7;
                }

                QWidget#LeftPanel, QWidget#CenterPanel, QWidget#RightPanel {
                    background: #ffffff;
                    border: 1px solid #d9e2ef;
                    border-radius: 14px;
                }

                QToolBar#MainToolbar {
                    background: #ffffff;
                    border: 1px solid #d9e2ef;
                    border-radius: 12px;
                    spacing: 4px;
                    padding: 6px;
                }

                QToolBar#MainToolbar::separator {
                    width: 1px;
                    margin: 6px 8px;
                    background: #dbe5f1;
                }

                QToolBar#MainToolbar QToolButton {
                    background: transparent;
                    border: 1px solid transparent;
                    border-radius: 10px;
                    color: #0f172a;
                    padding: 6px 10px;
                    margin: 1px;
                    font-weight: 600;
                }

                QToolBar#MainToolbar QToolButton:hover {
                    background: #f3f7fc;
                    border-color: #d9e2ef;
                }

                QToolBar#MainToolbar QToolButton:pressed {
                    background: #e8f0fb;
                    border-color: #bfd2ef;
                }

                QLabel[role=\"panelTitle\"] {
                    color: #0f172a;
                    font-size: 15px;
                    font-weight: 700;
                    margin-top: 0px;
                }

                QLabel[role=\"panelSubtitle\"] {
                    color: #64748b;
                    font-size: 11px;
                    margin-bottom: 4px;
                }

                QLabel#HelperLabel {
                    color: #475569;
                    font-size: 11px;
                    padding: 2px 2px 0 2px;
                }

                QLabel#SectionLabel {
                    color: #0f172a;
                    font-size: 13px;
                    font-weight: 700;
                    margin-top: 2px;
                    margin-bottom: 2px;
                }

                QLabel#ValidationSummary {
                    background: #f8fbff;
                    border: 1px solid #d9e2ef;
                    border-radius: 10px;
                    color: #1e293b;
                    font-weight: 600;
                    padding: 8px 10px;
                }

                QLineEdit, QPlainTextEdit, QTextBrowser, QListWidget, QTableWidget {
                    background: #ffffff;
                    border: 1px solid #d6dfeb;
                    border-radius: 10px;
                    color: #0f172a;
                    selection-background-color: #dbeafe;
                    selection-color: #0f172a;
                }

                QLineEdit, QPlainTextEdit {
                    padding: 7px 9px;
                }

                QLineEdit:focus, QPlainTextEdit:focus, QTextBrowser:focus, QListWidget:focus, QTableWidget:focus {
                    border: 1px solid #60a5fa;
                }

                QLineEdit#SearchEdit {
                    background: #f8fbff;
                    padding: 9px 11px;
                    font-size: 12px;
                }

                QListWidget#NavigatorList, QListWidget#IssueList {
                    padding: 6px;
                    outline: none;
                }

                QListWidget#NavigatorList::item, QListWidget#IssueList::item {
                    border: 1px solid transparent;
                    border-radius: 8px;
                    padding: 8px 10px;
                    margin: 2px 0px;
                }

                QListWidget#NavigatorList::item:hover, QListWidget#IssueList::item:hover {
                    background: #f8fbff;
                    border-color: #e2eaf4;
                }

                QListWidget#NavigatorList::item:selected, QListWidget#IssueList::item:selected {
                    background: #eaf3ff;
                    border-color: #bfd9fb;
                    color: #0f172a;
                }

                QWidget#FormCard {
                    background: #f8fbff;
                    border: 1px solid #dbe5f1;
                    border-radius: 12px;
                }

                QWidget#AnswerManagerLeft, QWidget#AnswerManagerRight {
                    background: #fbfdff;
                    border: 1px solid #dbe5f1;
                    border-radius: 12px;
                }

                QWidget#AnswerDetailCard {
                    background: #f8fbff;
                    border: 1px solid #dbe5f1;
                    border-radius: 12px;
                }

                /* QFormLayout isn't a QWidget selector target, so style labels via the card container */
                QWidget#FormCard QLabel {
                    color: #0f172a;
                    font-weight: 600;
                }

                QWidget#AnswerDetailCard QLabel {
                    color: #0f172a;
                    font-weight: 600;
                }

                QTabWidget#EditorTabs::pane {
                    border: 1px solid #dbe5f1;
                    border-radius: 12px;
                    background: #ffffff;
                    top: -1px;
                }

                QTabWidget#EditorTabs QTabBar::tab {
                    background: #f3f6fb;
                    border: 1px solid #dbe5f1;
                    border-bottom: none;
                    padding: 8px 14px;
                    margin-right: 4px;
                    border-top-left-radius: 10px;
                    border-top-right-radius: 10px;
                    color: #334155;
                    font-weight: 600;
                }

                QTabWidget#EditorTabs QTabBar::tab:selected {
                    background: #ffffff;
                    color: #0f172a;
                }

                QTabWidget#EditorTabs QTabBar::tab:hover:!selected {
                    background: #f8fbff;
                }

                QTableWidget#BlockRowsTable, QTableWidget#RawTable, QTableWidget#AnswersTable, QTableWidget#LinkedParamsTable {
                    gridline-color: transparent;
                    alternate-background-color: #f8fbff;
                    padding: 4px;
                }

                QHeaderView::section {
                    background: #f3f6fb;
                    color: #334155;
                    border: none;
                    border-bottom: 1px solid #dbe5f1;
                    border-right: 1px solid #e7edf5;
                    padding: 8px 8px;
                    font-weight: 700;
                }

                QTableCornerButton::section {
                    background: #f3f6fb;
                    border: none;
                    border-bottom: 1px solid #dbe5f1;
                    border-right: 1px solid #e7edf5;
                }

                QPushButton {
                    background: #ffffff;
                    border: 1px solid #cfe0f4;
                    border-radius: 10px;
                    color: #0f172a;
                    padding: 8px 12px;
                    font-weight: 600;
                    min-height: 18px;
                }

                QPushButton:hover {
                    background: #f8fbff;
                    border-color: #bcd3ee;
                }

                QPushButton:pressed {
                    background: #edf4ff;
                }

                QPushButton[variant=\"primary\"] {
                    background: #2563eb;
                    border-color: #2563eb;
                    color: #ffffff;
                }

                QPushButton[variant=\"primary\"]:hover {
                    background: #1d4ed8;
                    border-color: #1d4ed8;
                }

                QPushButton[variant=\"primary\"]:pressed {
                    background: #1e40af;
                    border-color: #1e40af;
                }

                QPushButton[variant=\"danger\"] {
                    background: #ffffff;
                    border-color: #fecaca;
                    color: #b91c1c;
                }

                QPushButton[variant=\"danger\"]:hover {
                    background: #fef2f2;
                    border-color: #fca5a5;
                }

                QTextBrowser#PreviewBrowser, QTextBrowser#ParsedSummary {
                    background: #fbfdff;
                    padding: 8px;
                }

                QScrollArea#StructuredScroll {
                    background: transparent;
                    border: none;
                }

                QWidget#StructuredInner {
                    background: transparent;
                }

                QStatusBar#StatusBar {
                    background: #ffffff;
                    border: 1px solid #d9e2ef;
                    border-radius: 10px;
                    color: #334155;
                    padding: 4px 8px;
                }

                QStatusBar#StatusBar::item {
                    border: none;
                }

                QSplitter#MainSplit::handle {
                    background: transparent;
                    width: 8px;
                }

                QSplitter#MainSplit::handle:hover {
                    background: #dbeafe;
                    border-radius: 3px;
                }

                QSplitter#AnswerManagerSplit::handle {
                    background: transparent;
                    width: 8px;
                }

                QSplitter#AnswerManagerSplit::handle:hover {
                    background: #dbeafe;
                    border-radius: 3px;
                }
                """
            )

            # Widget behavior tweaks complementing the stylesheet.
            self.block_list.setSpacing(2)
            self.issue_list.setSpacing(2)
            self.answers_table.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
            self.answers_table.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
            self.answers_table.setSortingEnabled(False)
            self.answers_table.horizontalHeader().setMinimumSectionSize(70)
            self.linked_params_table.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
            self.linked_params_table.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
            self.linked_params_table.setSortingEnabled(False)
            self.linked_params_table.horizontalHeader().setMinimumSectionSize(80)
            self.block_rows_table.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
            self.block_rows_table.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
            self.block_rows_table.setSortingEnabled(False)
            self.block_rows_table.horizontalHeader().setMinimumSectionSize(72)
            self.raw_table.horizontalHeader().setMinimumSectionSize(90)
            self.tabs.setElideMode(Qt.ElideNone)
            self.status.setSizeGripEnabled(False)

        def _connect_signals(self):
            self.act_open.triggered.connect(self.open_dialog)
            self.act_undo.triggered.connect(self.undo_last_change)
            self.act_save.triggered.connect(self.save_current)
            self.act_save_as.triggered.connect(self.save_as_dialog)
            self.act_validate.triggered.connect(self.refresh_validation_panel)
            self.act_export_csv.triggered.connect(self.export_qa_csv)
            self.act_add_block.triggered.connect(self.add_block)
            self.act_dup_block.triggered.connect(self.duplicate_block)
            self.act_del_block.triggered.connect(self.delete_block)
            self.act_move_up.triggered.connect(lambda: self.move_block(-1))
            self.act_move_down.triggered.connect(lambda: self.move_block(1))

            self.btn_add.clicked.connect(self.add_block)
            self.btn_dup.clicked.connect(self.duplicate_block)
            self.btn_del.clicked.connect(self.delete_block)
            self.btn_up.clicked.connect(lambda: self.move_block(-1))
            self.btn_down.clicked.connect(lambda: self.move_block(1))

            self.block_list.currentRowChanged.connect(self.select_block)
            self.block_list.blocksReordered.connect(self.reorder_blocks_drag)
            self.search_edit.textChanged.connect(self.refresh_block_list)
            self.issue_list.itemClicked.connect(self._jump_to_issue)
            self.main_split.splitterMoved.connect(lambda *_: self._refresh_issue_list_item_heights())

            for field_name, widget in self.field_widgets.items():
                if isinstance(widget, QLineEdit):
                    widget.editingFinished.connect(lambda fn=field_name: self._apply_primary_field(fn))
                elif isinstance(widget, CommitPlainTextEdit):
                    widget.commitRequested.connect(lambda fn=field_name: self._apply_primary_field(fn))

            self.block_rows_table.itemChanged.connect(self._on_block_rows_table_item_changed)
            self.raw_table.itemChanged.connect(self._on_raw_table_item_changed)
            self.answers_table.itemSelectionChanged.connect(self._on_answer_selection_changed)
            self.linked_params_table.itemChanged.connect(self._on_linked_params_item_changed)

            self.btn_add_answer_row.clicked.connect(self.add_answer_row)
            self.btn_add_cont_row.clicked.connect(self.add_continuation_row)
            self.btn_del_block_row.clicked.connect(self.delete_selected_block_row)
            self.btn_add_answer_row_quick.clicked.connect(self.add_answer_row)
            self.btn_del_answer_row_quick.clicked.connect(self.delete_selected_answer_group)
            self.btn_add_linked_row.clicked.connect(self.add_linked_param_row)
            self.btn_del_linked_row.clicked.connect(self.delete_selected_linked_row)

            for field_name, widget in self.answer_detail_widgets.items():
                if isinstance(widget, QLineEdit):
                    widget.editingFinished.connect(lambda fn=field_name: self._apply_answer_detail_field(fn))
                elif isinstance(widget, CommitPlainTextEdit):
                    widget.commitRequested.connect(lambda fn=field_name: self._apply_answer_detail_field(fn))
            self.question_logic_type_edit.editingFinished.connect(lambda: self._apply_question_logic_main_field("Type_of_answer"))
            self.question_logic_msg_edit.commitRequested.connect(lambda: self._apply_question_logic_main_field("Message_for_Text"))

        def _capture_undo_snapshot(self, label: str) -> None:
            if not self.model:
                return
            current_qid = None
            if self.current_block_index is not None and 0 <= self.current_block_index < len(self.model.blocks):
                current_qid = self.model.blocks[self.current_block_index].qid
            snapshot = {
                "label": label,
                "model": self.model.snapshot_state(),
                "current_qid": current_qid,
                "selected_answer_group_idx": self._selected_answer_group_idx,
            }
            self._undo_stack.append(snapshot)
            if len(self._undo_stack) > self._undo_limit:
                self._undo_stack = self._undo_stack[-self._undo_limit :]
            self._refresh_undo_action_state()

        def _refresh_undo_action_state(self):
            self.act_undo.setEnabled(bool(self._undo_stack))
            if self._undo_stack:
                label = self._undo_stack[-1].get("label") or "Undo"
                self.act_undo.setText(f"Undo ({label})")
            else:
                self.act_undo.setText("Undo")

        def _clear_undo_stack(self):
            self._undo_stack.clear()
            self._refresh_undo_action_state()

        def undo_last_change(self):
            if not self.model or not self._undo_stack:
                return
            snap = self._undo_stack.pop()
            self.model.restore_state(snap["model"])
            self._refresh_undo_action_state()

            # Restore selection by Q_ID where possible.
            target_qid = snap.get("current_qid")
            self.current_block_index = None
            self.refresh_all_ui(select_block=0 if self.model.blocks else None)
            if target_qid:
                for vis_row in range(self.block_list.count()):
                    idx = self.block_list.item(vis_row).data(Qt.UserRole)
                    if self.model.blocks[idx].qid == target_qid:
                        self.block_list.setCurrentRow(vis_row)
                        break
            # Restore answer selection if possible
            if self.answers_table.rowCount():
                ag_idx = snap.get("selected_answer_group_idx")
                if isinstance(ag_idx, int):
                    ag_idx = max(0, min(ag_idx, self.answers_table.rowCount() - 1))
                    self.answers_table.selectRow(ag_idx)
            self.status.showMessage(f"Undid: {snap.get('label', 'change')}", 4000)

        def _setup_autosave(self):
            self.autosave_timer = QTimer(self)
            self.autosave_timer.setInterval(30000)
            self.autosave_timer.timeout.connect(self._autosave_if_dirty)
            self.autosave_timer.start()

        # ---- file ops ----
        def open_dialog(self):
            fn, _ = QFileDialog.getOpenFileName(self, "Open questionnaire workbook", str(Path.cwd()), "Excel files (*.xlsx)")
            if fn:
                self.load_file(Path(fn))

        def load_file(self, path: Path):
            try:
                self.model = QuestionnaireSheetModel(path)
            except Exception as e:
                QMessageBox.critical(self, "Open failed", str(e))
                return
            self._clear_undo_stack()
            self.current_block_index = None
            self.refresh_all_ui(select_block=0 if self.model.blocks else None)
            self.status.showMessage(f"Loaded {path}", 5000)

        def save_current(self):
            if not self.model:
                return
            try:
                self.model.write_to_workbook(self.model.path, make_backup=True)
            except Exception as e:
                QMessageBox.critical(self, "Save failed", str(e))
                return
            self.refresh_validation_panel()
            self._update_status_meta()
            self.status.showMessage("Saved (backups enabled; warnings allowed).", 5000)

        def save_as_dialog(self):
            if not self.model:
                return
            fn, _ = QFileDialog.getSaveFileName(self, "Save questionnaire as", str(self.model.path), "Excel files (*.xlsx)")
            if not fn:
                return
            try:
                self.model.write_to_workbook(Path(fn), make_backup=True)
            except Exception as e:
                QMessageBox.critical(self, "Save as failed", str(e))
                return
            self.refresh_validation_panel()
            self._update_status_meta()
            self.status.showMessage(f"Saved as {fn}", 5000)

        def export_qa_csv(self):
            if not self.model:
                return
            fn, _ = QFileDialog.getSaveFileName(self, "Export questions/answers CSV", str(self.model.path.with_suffix('.qa.csv')), "CSV files (*.csv)")
            if not fn:
                return
            rows = self.model.export_questions_answers_rows()
            with open(fn, "w", newline="", encoding="utf-8") as f:
                writer = csv.DictWriter(f, fieldnames=["Q_ID", "Question", "Type_of_answer", "A_ID", "Possible_answer"])
                writer.writeheader()
                writer.writerows(rows)
            self.status.showMessage(f"Exported Q&A CSV: {fn}", 5000)

        def _autosave_if_dirty(self):
            if not self.model or not self.model.dirty:
                return
            try:
                f = self.model.write_autosave_snapshot()
                self._update_status_meta(extra=f"Autosaved: {f.name}")
            except Exception as e:
                self.status.showMessage(f"Autosave failed: {e}", 6000)

        # ---- navigator actions ----
        def refresh_all_ui(self, select_block: Optional[int] = None):
            self.refresh_block_list()
            self.refresh_validation_panel()
            if select_block is not None and self.model and self.model.blocks:
                select_block = max(0, min(select_block, len(self.model.blocks) - 1))
                self.block_list.setCurrentRow(select_block)
            else:
                self.populate_selected_block_views()
            self._update_status_meta()

        def refresh_block_list(self):
            if not self.model:
                self.block_list.clear()
                return
            current_qid = None
            if self.current_block_index is not None and 0 <= self.current_block_index < len(self.model.blocks):
                current_qid = self.model.blocks[self.current_block_index].qid
            query = normalize_key(self.search_edit.text())
            drag_enabled = not bool(query)
            self.block_list.setDragEnabled(drag_enabled)
            self.block_list.setAcceptDrops(drag_enabled)
            self.block_list.viewport().setAcceptDrops(drag_enabled)
            self.block_list.blockSignals(True)
            self.block_list.clear()
            for i, b in enumerate(self.model.blocks):
                text = f"{b.qid or '(no Q_ID)'} | {b.displayed_topic or '-'} | {b.qtype or '-'} | {b.question or '(empty question)'}"
                if query and query not in normalize_key(text):
                    continue
                item = QListWidgetItem(text)
                item.setData(Qt.UserRole, i)
                if any(iss.qid == b.qid for iss in self.model.issues if iss.level == "warning"):
                    item.setForeground(QColor("#b45309"))
                self.block_list.addItem(item)
            # Restore selection by qid or current index
            row_to_select = -1
            if current_qid:
                for row in range(self.block_list.count()):
                    idx = self.block_list.item(row).data(Qt.UserRole)
                    if self.model.blocks[idx].qid == current_qid:
                        row_to_select = row
                        break
            if row_to_select >= 0:
                self.block_list.setCurrentRow(row_to_select)
            self.block_list.blockSignals(False)
            if query:
                self.status.showMessage("Search filter active: drag-and-drop reorder is disabled until search is cleared.", 3500)

        def _selected_model_block_index(self) -> Optional[int]:
            item = self.block_list.currentItem()
            if not item:
                return None
            idx = item.data(Qt.UserRole)
            return int(idx) if idx is not None else None

        def select_block(self, _row: int):
            self.current_block_index = self._selected_model_block_index()
            self.populate_selected_block_views()

        def add_block(self):
            if not self.model:
                return
            idx = self._selected_model_block_index()
            self._capture_undo_snapshot("add question")
            new_idx = self.model.insert_block_after(idx)
            self.refresh_all_ui(select_block=new_idx)
            self.status.showMessage("Added new question block (auto-generated IDs; editable).", 5000)

        def duplicate_block(self):
            if not self.model:
                return
            idx = self._selected_model_block_index()
            if idx is None:
                return
            self._capture_undo_snapshot("duplicate question")
            new_idx = self.model.duplicate_block(idx)
            self.refresh_all_ui(select_block=new_idx)
            self.status.showMessage("Duplicated block (Q_ID/A_ID auto-remapped; Next Q_ID not auto-updated).", 7000)

        def delete_block(self):
            if not self.model:
                return
            idx = self._selected_model_block_index()
            if idx is None:
                return
            b = self.model.blocks[idx]
            reply = QMessageBox.question(self, "Delete question", f"Delete block {b.qid or '(no Q_ID)'}? This cannot be undone (except autosave/backups).")
            if reply != QMessageBox.Yes:
                return
            self._capture_undo_snapshot("delete question")
            self.model.delete_block(idx)
            self.refresh_all_ui(select_block=min(idx, len(self.model.blocks) - 1) if self.model.blocks else None)

        def move_block(self, direction: int):
            if not self.model:
                return
            idx = self._selected_model_block_index()
            if idx is None:
                return
            self._capture_undo_snapshot("smart move question")
            target_idx = idx + direction
            report = self.model.smart_move_block_to(idx, target_idx)
            new_idx = report.get("new_index")
            if new_idx is None:
                return
            self.refresh_all_ui(select_block=new_idx)
            self.status.showMessage(self._format_smart_move_report(report), 12000)

        def reorder_blocks_drag(self, source_visible_index: int, target_visible_index: int):
            """Handle drag-drop reorder from navigator list.

            This is enabled only when no search filter is active, so visible indexes
            map directly to the underlying block order.
            """
            if not self.model:
                return
            if normalize_key(self.search_edit.text()):
                self.status.showMessage("Clear the search filter before drag-and-drop reordering.", 5000)
                return
            if source_visible_index == target_visible_index:
                return
            self._capture_undo_snapshot("smart drag reorder question")
            report = self.model.smart_move_block_to(source_visible_index, target_visible_index)
            new_idx = report.get("new_index")
            if new_idx is None:
                return
            self.refresh_all_ui(select_block=new_idx)
            self.status.showMessage(self._format_smart_move_report(report), 14000)

        def _format_smart_move_report(self, report: Dict[str, Any]) -> str:
            if not report.get("moved"):
                base = "Move not applied."
                skipped = report.get("skipped") or []
                if skipped:
                    base += " " + skipped[0]
                return base
            parts = []
            if report.get("cluster_used"):
                before = report.get("cluster_span_before")
                after = report.get("cluster_span_after")
                parts.append(f"Moved aggregate cluster {before} -> {after}.")
            else:
                parts.append("Moved question.")
            patched = report.get("patched") or []
            skipped = report.get("skipped") or []
            ren = report.get("renumber") or {}
            if patched:
                parts.append(f"Auto-relinked {len(patched)} boundary link set(s).")
            else:
                parts.append("No safe auto-relink applied.")
            if ren and not ren.get("skipped_due_duplicates"):
                changed_bits = []
                if ren.get("qids"):
                    changed_bits.append(f"{ren['qids']} Q_ID")
                if ren.get("aids"):
                    changed_bits.append(f"{ren['aids']} A_ID")
                if ren.get("next_qids"):
                    changed_bits.append(f"{ren['next_qids']} Next Q_ID")
                if ren.get("aggregates"):
                    changed_bits.append(f"{ren['aggregates']} Aggregate refs")
                if changed_bits:
                    parts.append("Renumbered/updated: " + ", ".join(changed_bits) + ".")
            elif ren and ren.get("skipped_due_duplicates"):
                parts.append("Renumber skipped (duplicate Q_IDs).")
            if skipped:
                parts.append("Skipped: " + " | ".join(skipped[:2]))
            return " ".join(parts)

        # ---- selected block views ----
        def populate_selected_block_views(self):
            if not self.model or self.current_block_index is None or self.current_block_index >= len(self.model.blocks):
                self._updating_ui = True
                try:
                    for w in self.field_widgets.values():
                        if isinstance(w, QLineEdit):
                            w.clear()
                        elif isinstance(w, QPlainTextEdit):
                            w.setPlainText("")
                    self.question_logic_type_edit.clear()
                    self.question_logic_msg_edit.setPlainText("")
                    self._clear_question_logic_row_cards()
                    for w in self.answer_detail_widgets.values():
                        if isinstance(w, QLineEdit):
                            w.clear()
                        elif isinstance(w, QPlainTextEdit):
                            w.setPlainText("")
                    self.answers_table.setRowCount(0)
                    self.linked_params_table.setRowCount(0)
                    if hasattr(self, "question_logic_overview"):
                        self.question_logic_overview.setHtml("<p style='color:#64748b'>No question selected.</p>")
                    self.block_rows_table.setRowCount(0)
                    self.raw_table.setRowCount(0)
                    self.raw_table.setColumnCount(0)
                    if hasattr(self, "preview_browser") and self.preview_browser is not None:
                        self.preview_browser.setHtml("<p>No question selected.</p>")
                    if self.parsed_summary is not None:
                        self.parsed_summary.setHtml("<p>No question selected.</p>")
                finally:
                    self._updating_ui = False
                return

            self._updating_ui = True
            try:
                model = self.model
                b = model.blocks[self.current_block_index]
                block_rows = model.rows[b.start : b.end + 1]
                first_row = block_rows[0]

                # Primary fields
                for field_name, widget in self.field_widgets.items():
                    val = _to_str(first_row[model.get_col(field_name)])
                    if isinstance(widget, QLineEdit):
                        if widget.text() != val:
                            widget.setText(val)
                    elif isinstance(widget, QPlainTextEdit):
                        if widget.toPlainText() != val:
                            widget.setPlainText(val)

                # Structured block rows table
                self._answer_row_map = list(range(len(block_rows)))
                self.block_rows_table.setRowCount(len(block_rows))
                self.block_rows_table.blockSignals(True)
                for tr, rel_idx in enumerate(self._answer_row_map):
                    abs_idx = b.start + rel_idx
                    row = model.rows[abs_idx]
                    excel_row = str(model.excel_row_number(abs_idx))
                    kind = model.classify_row(row, is_first=(rel_idx == 0))
                    meta_vals = [excel_row, kind]
                    for tc, v in enumerate(meta_vals):
                        item = QTableWidgetItem(v)
                        item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                        self.block_rows_table.setItem(tr, tc, item)
                    for offset, field_name in enumerate(BLOCK_TABLE_FIELDS, start=2):
                        txt = _to_str(row[model.get_col(field_name)])
                        item = self.block_rows_table.item(tr, offset)
                        if item is None:
                            item = QTableWidgetItem(txt)
                            self.block_rows_table.setItem(tr, offset, item)
                        else:
                            item.setText(txt)
                        # Keep row style hints
                        if kind == "question":
                            item.setBackground(QColor("#eef6ff"))
                        elif kind == "parameter-link":
                            item.setBackground(QColor("#f9fafb"))
                self.block_rows_table.blockSignals(False)

                # Raw table (all headers)
                self._raw_row_map = list(range(len(block_rows)))
                self.raw_table.blockSignals(True)
                self.raw_table.setColumnCount(len(model.headers))
                self.raw_table.setHorizontalHeaderLabels(model.headers)
                self.raw_table.setRowCount(len(block_rows))
                for tr, rel_idx in enumerate(self._raw_row_map):
                    abs_idx = b.start + rel_idx
                    row = model.rows[abs_idx]
                    for tc, header in enumerate(model.headers):
                        txt = _to_str(row[tc] if tc < len(row) else "")
                        item = self.raw_table.item(tr, tc)
                        if item is None:
                            item = QTableWidgetItem(txt)
                            self.raw_table.setItem(tr, tc, item)
                        else:
                            item.setText(txt)
                    self.raw_table.setVerticalHeaderItem(tr, QTableWidgetItem(str(model.excel_row_number(abs_idx))))
                self.raw_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
                self.raw_table.horizontalHeader().setStretchLastSection(False)
                self.raw_table.blockSignals(False)

                # Answer-centric manager
                self._populate_question_logic_overview()
                self._populate_answer_manager()
            finally:
                self._updating_ui = False
            self._update_status_meta()

        def _populate_answer_manager(self):
            if not self.model or self.current_block_index is None:
                return
            model = self.model
            self._answer_groups = model.answer_groups_for_block(self.current_block_index)
            self._selected_answer_group_idx = None
            self._linked_param_row_map = []

            self.answers_table.blockSignals(True)
            self.answers_table.setRowCount(len(self._answer_groups))
            for tr, group in enumerate(self._answer_groups):
                abs_idx = group["answer_abs_idx"]
                row = model.rows[abs_idx]
                excel_row = str(model.excel_row_number(abs_idx))
                aid = _to_str(row[model.get_col("A_ID")])
                ans = _to_str(row[model.get_col("Possible_answer")])
                nxt = _to_str(row[model.get_col("Next Q_ID")])
                linked_count = str(len(group["linked_abs_idxs"]))
                vals = [excel_row, aid, ans, nxt, linked_count]
                for tc, txt in enumerate(vals):
                    item = self.answers_table.item(tr, tc)
                    if item is None:
                        item = QTableWidgetItem(txt)
                        self.answers_table.setItem(tr, tc, item)
                    else:
                        item.setText(txt)
                    # Summary table should be edited via detail pane only
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                    item.setBackground(QColor("#ffffff"))
                # Soft color cue for answers that have linked parameter rows
                if group["linked_abs_idxs"]:
                    for tc in range(self.answers_table.columnCount()):
                        item = self.answers_table.item(tr, tc)
                        item.setBackground(QColor("#eef6ff"))
            self.answers_table.blockSignals(False)
            self.answers_table.resizeRowsToContents()

            # Auto-select first answer if present
            if self._answer_groups:
                self.answers_table.selectRow(0)
                self._selected_answer_group_idx = 0
                self._populate_answer_detail_for_selected_group()
            else:
                self._clear_answer_detail_panel()

        def _populate_question_logic_overview(self):
            if not self.model or self.current_block_index is None:
                if hasattr(self, "question_logic_overview"):
                    self.question_logic_overview.setHtml("<p style='color:#64748b'>No question selected.</p>")
                self._clear_question_logic_row_cards()
                return
            model = self.model
            b = model.blocks[self.current_block_index]
            q_type = _to_str(model.rows[b.start][model.get_col("Type_of_answer")]).strip()
            q_msg = _to_str(model.rows[b.start][model.get_col("Message_for_Text")]).strip()
            self.question_logic_type_edit.blockSignals(True)
            self.question_logic_type_edit.setText(q_type)
            self.question_logic_type_edit.blockSignals(False)
            self.question_logic_msg_edit.blockSignals(True)
            if self.question_logic_msg_edit.toPlainText() != q_msg:
                self.question_logic_msg_edit.setPlainText(q_msg)
            self.question_logic_msg_edit.blockSignals(False)

            extra_logic_rows: List[str] = []
            extra_logic_abs_idxs: List[int] = []
            for abs_idx in range(b.start + 1, b.end + 1):
                row = model.rows[abs_idx]
                t = _to_str(row[model.get_col("Type_of_answer")]).strip()
                if not t:
                    continue
                extra_logic_abs_idxs.append(abs_idx)
                aid = _to_str(row[model.get_col("A_ID")]).strip()
                excel_row = model.excel_row_number(abs_idx)
                row_parts = [f"<b>{self._escape(t)}</b>"]
                if aid:
                    row_parts.append(f"<span style='color:#64748b'>on answer {self._escape(aid)}</span>")
                extra_logic_rows.append(
                    f"<li>Excel row {excel_row}: " + " ".join(row_parts) + "</li>"
                )

            html_parts = []
            html_parts.append(f"<p style='margin:0'><b>Main Type_of_answer</b>: {self._escape(q_type or '(empty)')}</p>")
            if q_msg:
                html_parts.append(f"<p style='margin:4px 0 0 0'><b>Main Message_for_Text</b>: {self._escape(q_msg)}</p>")
            if extra_logic_rows:
                html_parts.append("<p style='margin:6px 0 0 0'><b>Additional logic rows in this question block</b></p>")
                html_parts.append("<ul style='margin:4px 0 0 16px;padding:0'>")
                html_parts.extend(extra_logic_rows)
                html_parts.append("</ul>")
            else:
                html_parts.append("<p style='margin:4px 0 0 0;color:#64748b'>No additional Aggregate/Menu/logic rows in this block.</p>")

            self.question_logic_overview.setHtml("".join(html_parts))
            self._populate_question_logic_row_cards(extra_logic_abs_idxs)

        def _clear_question_logic_row_cards(self):
            self._question_logic_card_field_widgets = {}
            if not hasattr(self, "question_logic_rows_layout"):
                return
            while self.question_logic_rows_layout.count():
                item = self.question_logic_rows_layout.takeAt(0)
                w = item.widget()
                if w is not None:
                    w.deleteLater()
            self.question_logic_rows_layout.addStretch(1)

        def _populate_question_logic_row_cards(self, logic_abs_idxs: List[int]):
            self._clear_question_logic_row_cards()
            if not self.model:
                return
            if not logic_abs_idxs:
                msg = QLabel("No additional logic rows. Aggregate/Menu rows will appear here and are editable.")
                msg.setObjectName("HelperLabel")
                msg.setWordWrap(True)
                self.question_logic_rows_layout.insertWidget(0, msg)
                return
            model = self.model
            for idx, abs_idx in enumerate(logic_abs_idxs):
                row = model.rows[abs_idx]
                aid = _to_str(row[model.get_col("A_ID")]).strip()
                card = QWidget()
                card.setObjectName("AnswerDetailCard")
                lay = QVBoxLayout(card)
                lay.setContentsMargins(10, 10, 10, 10)
                lay.setSpacing(6)
                title = QLabel(
                    f"Logic row {idx + 1} | Excel row {model.excel_row_number(abs_idx)}"
                    + (f" | answer {aid}" if aid else "")
                )
                title.setObjectName("SectionLabel")
                lay.addWidget(title)
                form = QFormLayout()
                form.setContentsMargins(0, 0, 0, 0)
                form.setSpacing(6)
                form.setHorizontalSpacing(12)
                form.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)
                form.setFormAlignment(Qt.AlignLeft | Qt.AlignTop)
                form.setLabelAlignment(Qt.AlignRight | Qt.AlignTop)

                t_edit = QLineEdit(_to_str(row[model.get_col("Type_of_answer")]))
                t_edit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
                t_edit.editingFinished.connect(
                    lambda target_abs=abs_idx, widget=t_edit: self._apply_question_logic_row_field(target_abs, "Type_of_answer", widget)
                )
                self._question_logic_card_field_widgets[(abs_idx, "Type_of_answer")] = t_edit
                form.addRow(QLabel("Type_of_answer"), t_edit)

                # Optional row-level message if used for logic rows
                m_edit = CommitPlainTextEdit()
                m_edit.set_auto_height(min_lines=1, max_lines=3)
                m_edit.setPlainText(_to_str(row[model.get_col("Message_for_Text")]))
                m_edit.commitRequested.connect(
                    lambda target_abs=abs_idx, widget=m_edit: self._apply_question_logic_row_field(target_abs, "Message_for_Text", widget)
                )
                self._question_logic_card_field_widgets[(abs_idx, "Message_for_Text")] = m_edit
                form.addRow(QLabel("Message_for_Text"), m_edit)
                lay.addLayout(form)
                self.question_logic_rows_layout.insertWidget(self.question_logic_rows_layout.count() - 1, card)

        def _apply_question_logic_row_field(self, abs_idx: int, field_name: str, widget: QWidget):
            if self._updating_ui or not self.model or self.current_block_index is None:
                return
            if isinstance(widget, QLineEdit):
                value = widget.text()
            elif isinstance(widget, QPlainTextEdit):
                value = widget.toPlainText()
            else:
                return
            current = _to_str(self.model.cell(abs_idx, field_name))
            if value != current:
                self._capture_undo_snapshot(f"edit logic row ({field_name})")
                self.model.set_cell(abs_idx, field_name, value if value != "" else None)
                self.model.recompute_blocks_and_validation()
                self.refresh_validation_panel()
                self.refresh_all_ui(select_block=self.current_block_index)

        def _apply_question_logic_main_field(self, field_name: str):
            if self._updating_ui or not self.model or self.current_block_index is None:
                return
            b = self.model.blocks[self.current_block_index]
            row_idx = b.start
            if field_name == "Type_of_answer":
                value = self.question_logic_type_edit.text()
            elif field_name == "Message_for_Text":
                value = self.question_logic_msg_edit.toPlainText()
            else:
                return
            current = _to_str(self.model.cell(row_idx, field_name))
            if value != current:
                self._capture_undo_snapshot(f"edit question logic ({field_name})")
                self.model.set_cell(row_idx, field_name, value if value != "" else None)
                self.model.recompute_blocks_and_validation()
                self.refresh_all_ui(select_block=self.current_block_index)

        def _clear_answer_detail_panel(self):
            self._selected_answer_group_idx = None
            self._linked_param_row_map = []
            self._clear_linked_row_cards()
            for w in self.answer_detail_widgets.values():
                if isinstance(w, QLineEdit):
                    w.blockSignals(True)
                    w.clear()
                    w.blockSignals(False)
                elif isinstance(w, QPlainTextEdit):
                    w.blockSignals(True)
                    w.setPlainText("")
                    w.blockSignals(False)
            self.linked_params_table.blockSignals(True)
            self.linked_params_table.setRowCount(0)
            self.linked_params_table.blockSignals(False)
            self._adjust_linked_table_height()

        def _populate_answer_detail_for_selected_group(self):
            if not self.model or self.current_block_index is None or self._selected_answer_group_idx is None:
                self._clear_answer_detail_panel()
                return
            if self._selected_answer_group_idx < 0 or self._selected_answer_group_idx >= len(self._answer_groups):
                self._clear_answer_detail_panel()
                return

            model = self.model
            group = self._answer_groups[self._selected_answer_group_idx]
            ans_abs_idx = group["answer_abs_idx"]
            ans_row = model.rows[ans_abs_idx]

            # Fill answer detail editors
            for field_name, widget in self.answer_detail_widgets.items():
                txt = _to_str(ans_row[model.get_col(field_name)])
                if isinstance(widget, QLineEdit):
                    widget.blockSignals(True)
                    widget.setText(txt)
                    widget.blockSignals(False)
                elif isinstance(widget, QPlainTextEdit):
                    widget.blockSignals(True)
                    if widget.toPlainText() != txt:
                        widget.setPlainText(txt)
                    widget.blockSignals(False)

            # Fill linked parameter rows table
            linked_cols = [
                "Displayed_Parameters",
                "Parameters",
                "Default_modelling_presets",
                "Message_for_Text",
                "Exclude_Answer_if_Default_modelling_presets",
                "Warning_message_Answer_if_Default_modelling_presets",
                "Exclude_Question_if_Default_modelling_presets",
            ]
            self._linked_param_row_map = list(group["linked_abs_idxs"])
            self.linked_params_table.blockSignals(True)
            self.linked_params_table.setRowCount(len(self._linked_param_row_map))
            for tr, abs_idx in enumerate(self._linked_param_row_map):
                row = model.rows[abs_idx]
                kind = model.classify_row(row, is_first=False)
                meta_vals = [str(model.excel_row_number(abs_idx)), kind]
                for tc, txt in enumerate(meta_vals):
                    item = self.linked_params_table.item(tr, tc)
                    if item is None:
                        item = QTableWidgetItem(txt)
                        self.linked_params_table.setItem(tr, tc, item)
                    else:
                        item.setText(txt)
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                for offset, field_name in enumerate(linked_cols, start=2):
                    txt = _to_str(row[model.get_col(field_name)])
                    item = self.linked_params_table.item(tr, offset)
                    if item is None:
                        item = QTableWidgetItem(txt)
                        self.linked_params_table.setItem(tr, offset, item)
                    else:
                        item.setText(txt)
                    item.setTextAlignment(Qt.AlignLeft | Qt.AlignTop)
                    # Visual hint for rows that are not parameter mappings but logic rows
                    if kind not in ("parameter-link", "continuation"):
                        item.setBackground(QColor("#f8fafc"))
            self.linked_params_table.blockSignals(False)
            self.linked_params_table.resizeRowsToContents()
            self._adjust_linked_table_height()
            self._populate_linked_row_cards(self._linked_param_row_map)

        def _adjust_linked_table_height(self):
            try:
                header_h = self.linked_params_table.horizontalHeader().height()
                row_count = self.linked_params_table.rowCount()
                row_heights = sum(self.linked_params_table.rowHeight(r) for r in range(row_count))
                frame = self.linked_params_table.frameWidth() * 2
                base = header_h + row_heights + frame + 6
                min_h = 120
                max_h = 520
                target = max(min_h, min(base, max_h))
                self.linked_params_table.setMinimumHeight(target)
                self.linked_params_table.setMaximumHeight(max_h)
            except Exception:
                self.linked_params_table.setMinimumHeight(120)

        def _clear_linked_row_cards(self):
            self._linked_card_field_widgets = {}
            if not hasattr(self, "linked_cards_layout"):
                return
            while self.linked_cards_layout.count():
                item = self.linked_cards_layout.takeAt(0)
                w = item.widget()
                if w is not None:
                    w.deleteLater()
            self.linked_cards_layout.addStretch(1)

        def _populate_linked_row_cards(self, linked_abs_idxs: List[int]):
            self._clear_linked_row_cards()
            if not self.model:
                return
            model = self.model
            if not linked_abs_idxs:
                empty = QLabel("No linked continuation rows for this answer. Use 'Add linked parameter row' to create one.")
                empty.setObjectName("HelperLabel")
                empty.setWordWrap(True)
                self.linked_cards_layout.insertWidget(0, empty)
                return
            editable_fields = [
                "Displayed_Parameters",
                "Parameters",
                "Default_modelling_presets",
                "Message_for_Text",
                "Type_of_answer",
                "Exclude_Answer_if_Default_modelling_presets",
                "Warning_message_Answer_if_Default_modelling_presets",
                "Exclude_Question_if_Default_modelling_presets",
            ]
            for idx, abs_idx in enumerate(linked_abs_idxs):
                row = model.rows[abs_idx]
                kind = model.classify_row(row, is_first=False)
                card = QWidget()
                card.setObjectName("AnswerDetailCard")
                card_layout = QVBoxLayout(card)
                card_layout.setContentsMargins(10, 10, 10, 10)
                card_layout.setSpacing(6)
                head = QHBoxLayout()
                head.setSpacing(6)
                head_label = QLabel(
                    f"Linked row {idx + 1}  |  Excel row {model.excel_row_number(abs_idx)}  |  {kind}"
                )
                head_label.setObjectName("SectionLabel")
                head.addWidget(head_label, 1)
                del_btn = QPushButton("Delete")
                del_btn.setProperty("variant", "danger")
                del_btn.clicked.connect(lambda _=False, target_abs=abs_idx: self.delete_linked_row_by_abs(target_abs))
                head.addWidget(del_btn)
                card_layout.addLayout(head)

                form = QFormLayout()
                form.setContentsMargins(0, 0, 0, 0)
                form.setSpacing(6)
                form.setHorizontalSpacing(12)
                form.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)
                form.setFormAlignment(Qt.AlignLeft | Qt.AlignTop)
                form.setLabelAlignment(Qt.AlignRight | Qt.AlignTop)

                for field_name in editable_fields:
                    txt = _to_str(row[model.get_col(field_name)])
                    if field_name in ("Message_for_Text", "Warning_message_Answer_if_Default_modelling_presets"):
                        w = CommitPlainTextEdit()
                        w.set_auto_height(min_lines=1, max_lines=4)
                        w.setPlainText(txt)
                        w.commitRequested.connect(
                            lambda target_abs=abs_idx, fn=field_name, widget=w: self._apply_linked_card_field(target_abs, fn, widget)
                        )
                    else:
                        w = QLineEdit(txt)
                        w.editingFinished.connect(
                            lambda target_abs=abs_idx, fn=field_name, widget=w: self._apply_linked_card_field(target_abs, fn, widget)
                        )
                    w.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
                    self._linked_card_field_widgets[(abs_idx, field_name)] = w
                    form.addRow(QLabel(field_name), w)
                card_layout.addLayout(form)
                self.linked_cards_layout.insertWidget(self.linked_cards_layout.count() - 1, card)

        def _apply_linked_card_field(self, abs_idx: int, field_name: str, widget: QWidget):
            if self._updating_ui or not self.model or self.current_block_index is None:
                return
            if isinstance(widget, QLineEdit):
                text = widget.text()
            elif isinstance(widget, QPlainTextEdit):
                text = widget.toPlainText()
            else:
                return
            current = _to_str(self.model.cell(abs_idx, field_name))
            if text != current:
                self._capture_undo_snapshot(f"edit linked row ({field_name})")
                self.model.set_cell(abs_idx, field_name, text if text != "" else None)
                self.model.recompute_blocks_and_validation()
                self.refresh_validation_panel()
                keep_group = self._selected_answer_group_idx
                self.populate_selected_block_views()
                if self.answers_table.rowCount() and keep_group is not None:
                    keep_group = max(0, min(keep_group, self.answers_table.rowCount() - 1))
                    self.answers_table.selectRow(keep_group)
                self._update_status_meta()

        def _refresh_previews_for_selected_block(self):
            if not self.model or self.current_block_index is None:
                return
            s = self.model.parsed_block_summary(self.current_block_index)
            html = []
            html.append(f"<h2>{self._escape(s['qid'])} - {self._escape(s['displayed_topic'] or '(No topic)')}</h2>")
            if s.get("info_topic"):
                html.append(f"<p><b>Information_on_Displayed_Topic</b><br>{self._fmt_multiline(s['info_topic'])}</p>")
            html.append(f"<p><b>Question</b><br>{self._fmt_multiline(s['question'])}</p>")
            html.append(f"<p><b>Type_of_answer:</b> {self._escape(s['type']) or '-'}</p>")
            if s.get("info_questionnaire"):
                html.append(f"<p><b>Information_on_questionnaire</b><br>{self._fmt_multiline(s['info_questionnaire'])}</p>")
            html.append("<h3>Rows in block</h3><ol>")
            for row in s["rows"]:
                parts = [f"<b>{self._escape(row['row_kind'])}</b> (Excel row {row['excel_row']})"]
                for f in BLOCK_TABLE_FIELDS:
                    v = row.get(f, "")
                    if v:
                        parts.append(f"{self._escape(f)} = {self._fmt_inline_multiline(v)}")
                html.append("<li>" + "<br>".join(parts) + "</li>")
            html.append("</ol>")
            html.append(f"<p><b>Next Q_ID candidates:</b> {', '.join(map(self._escape, s['next_qids'])) if s['next_qids'] else '-'}</p>")
            html.append(f"<p><b>Displayed parameters hit in block:</b> {', '.join(map(self._escape, s['displayed_parameters'])) if s['displayed_parameters'] else '-'}</p>")
            html.append(f"<p><b>Parameters set in block:</b> {', '.join(map(self._escape, s['parameters'])) if s['parameters'] else '-'}</p>")
            html.append("<p style='color:#92400e'><i>Preview is structural/parsing-oriented (not full app.py behavior simulation).</i></p>")
            self.preview_browser.setHtml("".join(html))

            if self.parsed_summary is not None:
                parsed = []
                parsed.append("<h3>Parsed summary</h3>")
                parsed.append(f"<p><b>Q_ID:</b> {self._escape(s['qid'])}<br><b>Type:</b> {self._escape(s['type'])}</p>")
                parsed.append("<h4>Topic jump map (first occurrence)</h4><ul>")
                for topic, qid in self.model.topic_index().items():
                    parsed.append(f"<li>{self._escape(topic)} → {self._escape(qid)}</li>")
                parsed.append("</ul>")
                self.parsed_summary.setHtml("".join(parsed))

        def _escape(self, txt: Any) -> str:
            s = _to_str(txt)
            return (
                s.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )

        def _fmt_multiline(self, txt: str) -> str:
            return self._escape(txt).replace("\n", "<br>")

        def _fmt_inline_multiline(self, txt: str) -> str:
            return self._escape(txt).replace("\n", "<br><span style='margin-left:12px'></span>")

        # ---- editing handlers ----
        def _apply_primary_field(self, field_name: str):
            if self._updating_ui or not self.model or self.current_block_index is None:
                return
            b = self.model.blocks[self.current_block_index]
            row_idx = b.start
            widget = self.field_widgets[field_name]
            if isinstance(widget, QLineEdit):
                value = widget.text()
            else:
                value = widget.toPlainText()
            current = _to_str(self.model.cell(row_idx, field_name))
            if value != current:
                self._capture_undo_snapshot(f"edit {field_name}")
                self.model.set_cell(row_idx, field_name, value if value != "" else None)
                self.model.recompute_blocks_and_validation()
                # If Q_ID / topic changed, navigator labels and mappings need refresh
                self.refresh_all_ui(select_block=self.current_block_index)

        def _on_block_rows_table_item_changed(self, item):
            if self._updating_ui or not self.model or self.current_block_index is None:
                return
            row = item.row()
            col = item.column()
            if col < 2:
                return
            rel_idx = self._answer_row_map[row]
            b = self.model.blocks[self.current_block_index]
            abs_idx = b.start + rel_idx
            field_name = BLOCK_TABLE_FIELDS[col - 2]
            text = item.text()
            current = _to_str(self.model.cell(abs_idx, field_name))
            if text != current:
                self._capture_undo_snapshot(f"edit block row ({field_name})")
                self.model.set_cell(abs_idx, field_name, text if text != "" else None)
                self.model.recompute_blocks_and_validation()
                self.refresh_validation_panel()
                self._populate_answer_manager()
                self._update_status_meta()

        def _on_raw_table_item_changed(self, item):
            if self._updating_ui or not self.model or self.current_block_index is None:
                return
            tr = item.row()
            tc = item.column()
            rel_idx = self._raw_row_map[tr]
            b = self.model.blocks[self.current_block_index]
            abs_idx = b.start + rel_idx
            header = self.model.headers[tc]
            text = item.text()
            current = _to_str(self.model.cell(abs_idx, header))
            if text != current:
                self._capture_undo_snapshot(f"edit raw row ({header})")
                self.model.set_cell(abs_idx, header, text if text != "" else None)
                self.model.recompute_blocks_and_validation()
                # Raw edits may affect block layout/Q_IDs, so refresh broadly
                self.refresh_all_ui(select_block=self.current_block_index)

        def _on_answer_selection_changed(self):
            if self._updating_ui:
                return
            rows = self.answers_table.selectionModel().selectedRows() if self.answers_table.selectionModel() else []
            if not rows:
                self._selected_answer_group_idx = None
                self._clear_answer_detail_panel()
                return
            self._selected_answer_group_idx = rows[0].row()
            self._populate_answer_detail_for_selected_group()

        def _apply_answer_detail_field(self, field_name: str):
            if self._updating_ui or not self.model or self.current_block_index is None or self._selected_answer_group_idx is None:
                return
            if self._selected_answer_group_idx < 0 or self._selected_answer_group_idx >= len(self._answer_groups):
                return
            widget = self.answer_detail_widgets[field_name]
            value = widget.text() if isinstance(widget, QLineEdit) else widget.toPlainText()
            ans_abs_idx = self._answer_groups[self._selected_answer_group_idx]["answer_abs_idx"]
            current = _to_str(self.model.cell(ans_abs_idx, field_name))
            if value != current:
                self._capture_undo_snapshot(f"edit answer ({field_name})")
                self.model.set_cell(ans_abs_idx, field_name, value if value != "" else None)
                self.model.recompute_blocks_and_validation()
                # Update summaries and tables while keeping selected answer if possible
                keep_group = self._selected_answer_group_idx
                self.refresh_validation_panel()
                self.populate_selected_block_views()
                if self.answers_table.rowCount() and keep_group is not None:
                    keep_group = max(0, min(keep_group, self.answers_table.rowCount() - 1))
                    self.answers_table.selectRow(keep_group)
                    self._selected_answer_group_idx = keep_group
                    self._populate_answer_detail_for_selected_group()
                self._update_status_meta()

        def _on_linked_params_item_changed(self, item):
            if self._updating_ui or not self.model or self.current_block_index is None:
                return
            tr = item.row()
            tc = item.column()
            if tc < 2 or tr < 0 or tr >= len(self._linked_param_row_map):
                return
            abs_idx = self._linked_param_row_map[tr]
            linked_cols = [
                "Displayed_Parameters",
                "Parameters",
                "Default_modelling_presets",
                "Message_for_Text",
                "Exclude_Answer_if_Default_modelling_presets",
                "Warning_message_Answer_if_Default_modelling_presets",
                "Exclude_Question_if_Default_modelling_presets",
            ]
            field_name = linked_cols[tc - 2]
            text = item.text()
            current = _to_str(self.model.cell(abs_idx, field_name))
            if text != current:
                self._capture_undo_snapshot(f"edit linked row ({field_name})")
                self.model.set_cell(abs_idx, field_name, text if text != "" else None)
                self.model.recompute_blocks_and_validation()
                self.refresh_validation_panel()
                # block rows + answer summaries may change
                self.populate_selected_block_views()
                self._update_status_meta()

        def add_answer_row(self):
            if not self.model or self.current_block_index is None:
                return
            self._capture_undo_snapshot("add answer row")
            self.model.add_answer_row(self.current_block_index)
            self.refresh_all_ui(select_block=self.current_block_index)

        def delete_selected_answer_group(self):
            if not self.model or self.current_block_index is None or self._selected_answer_group_idx is None:
                return
            if self._selected_answer_group_idx < 0 or self._selected_answer_group_idx >= len(self._answer_groups):
                return
            if QMessageBox.question(self, "Delete answer", "Delete the selected answer and all its linked rows?") != QMessageBox.Yes:
                return
            keep_group = max(0, self._selected_answer_group_idx - 1)
            self._capture_undo_snapshot("delete answer")
            self.model.delete_answer_group(self.current_block_index, self._selected_answer_group_idx)
            self.refresh_all_ui(select_block=self.current_block_index)
            if self.answers_table.rowCount():
                keep_group = min(keep_group, self.answers_table.rowCount() - 1)
                self.answers_table.selectRow(keep_group)

        def add_continuation_row(self):
            if not self.model or self.current_block_index is None:
                return
            self._capture_undo_snapshot("add continuation row")
            self.model.add_continuation_row(self.current_block_index)
            self.refresh_all_ui(select_block=self.current_block_index)

        def delete_selected_block_row(self):
            if not self.model or self.current_block_index is None:
                return
            row = self.block_rows_table.currentRow()
            if row < 0:
                return
            reply = QMessageBox.question(self, "Delete row", "Delete selected row from this question block?")
            if reply != QMessageBox.Yes:
                return
            rel_idx = self._answer_row_map[row]
            self._capture_undo_snapshot("delete block row")
            self.model.delete_block_row(self.current_block_index, rel_idx)
            self.refresh_all_ui(select_block=self.current_block_index)

        def add_linked_param_row(self):
            if not self.model or self.current_block_index is None or self._selected_answer_group_idx is None:
                return
            if self._selected_answer_group_idx < 0 or self._selected_answer_group_idx >= len(self._answer_groups):
                return
            group = self._answer_groups[self._selected_answer_group_idx]
            insert_after_abs = group["linked_abs_idxs"][-1] if group["linked_abs_idxs"] else group["answer_abs_idx"]
            self._capture_undo_snapshot("add linked parameter row")
            self.model.insert_continuation_row_after_abs(insert_after_abs)
            keep_group = self._selected_answer_group_idx
            self.refresh_all_ui(select_block=self.current_block_index)
            if self.answers_table.rowCount():
                keep_group = max(0, min(keep_group, self.answers_table.rowCount() - 1))
                self.answers_table.selectRow(keep_group)

        def delete_selected_linked_row(self):
            if not self.model or self.current_block_index is None:
                return
            row = self.linked_params_table.currentRow()
            if row < 0 or row >= len(self._linked_param_row_map):
                return
            abs_idx = self._linked_param_row_map[row]
            if QMessageBox.question(self, "Delete linked row", "Delete selected linked continuation row?") != QMessageBox.Yes:
                return
            b = self.model.blocks[self.current_block_index]
            rel_idx = abs_idx - b.start
            keep_group = self._selected_answer_group_idx
            self._capture_undo_snapshot("delete linked row")
            self.model.delete_block_row(self.current_block_index, rel_idx)
            self.refresh_all_ui(select_block=self.current_block_index)
            if self.answers_table.rowCount() and keep_group is not None:
                keep_group = max(0, min(keep_group, self.answers_table.rowCount() - 1))
                self.answers_table.selectRow(keep_group)

        def delete_linked_row_by_abs(self, abs_idx: int):
            if not self.model or self.current_block_index is None:
                return
            if QMessageBox.question(self, "Delete linked row", "Delete this linked continuation row?") != QMessageBox.Yes:
                return
            b = self.model.blocks[self.current_block_index]
            rel_idx = abs_idx - b.start
            if rel_idx < 0:
                return
            keep_group = self._selected_answer_group_idx
            self._capture_undo_snapshot("delete linked row")
            self.model.delete_block_row(self.current_block_index, rel_idx)
            self.refresh_all_ui(select_block=self.current_block_index)
            if self.answers_table.rowCount() and keep_group is not None:
                keep_group = max(0, min(keep_group, self.answers_table.rowCount() - 1))
                self.answers_table.selectRow(keep_group)

        # ---- validation panel ----
        def refresh_validation_panel(self):
            if not self.model:
                self.issue_list.clear()
                self.validation_summary.setText("Warnings: -")
                return
            self.model.recompute_blocks_and_validation()
            warnings = [i for i in self.model.issues if i.level == "warning"]
            infos = [i for i in self.model.issues if i.level != "warning"]
            self.validation_summary.setText(f"Warnings: {len(warnings)} | Infos: {len(infos)} (saving allowed)")
            self.issue_list.clear()
            for issue in self.model.issues:
                prefix = "[W]" if issue.level == "warning" else "[i]"
                row_txt = f" row {issue.row_number}" if issue.row_number else ""
                qid_txt = f" {issue.qid}" if issue.qid else ""
                item = QListWidgetItem(f"{prefix}{row_txt}{qid_txt} - {issue.message}")
                item.setData(Qt.UserRole, {"row_number": issue.row_number, "qid": issue.qid})
                if issue.level == "warning":
                    item.setForeground(QColor("#b45309"))
                self.issue_list.addItem(item)
            self._refresh_issue_list_item_heights()

        def _refresh_issue_list_item_heights(self):
            if not hasattr(self, "issue_list"):
                return
            try:
                width = max(220, self.issue_list.viewport().width() - 18)
                fm = self.issue_list.fontMetrics()
                for i in range(self.issue_list.count()):
                    item = self.issue_list.item(i)
                    text = item.text() if item else ""
                    # Approximate wrapped height; enough to keep text inside panel.
                    rect = fm.boundingRect(0, 0, width, 4000, Qt.TextWordWrap, text)
                    item.setSizeHint(QSize(width, max(26, rect.height() + 10)))
            except Exception:
                pass

        def _jump_to_issue(self, item):
            if not self.model:
                return
            data = item.data(Qt.UserRole) or {}
            qid = data.get("qid")
            row_number = data.get("row_number")
            target_block_idx = None
            if qid:
                for vis_row in range(self.block_list.count()):
                    idx = self.block_list.item(vis_row).data(Qt.UserRole)
                    if self.model.blocks[idx].qid == qid:
                        self.block_list.setCurrentRow(vis_row)
                        return
            if row_number:
                data_idx = row_number - 2
                for vis_row in range(self.block_list.count()):
                    idx = self.block_list.item(vis_row).data(Qt.UserRole)
                    b = self.model.blocks[idx]
                    if b.start <= data_idx <= b.end:
                        target_block_idx = vis_row
                        break
                if target_block_idx is not None:
                    self.block_list.setCurrentRow(target_block_idx)

        def _update_status_meta(self, extra: Optional[str] = None):
            if not self.model:
                return
            warn_count = len([i for i in self.model.issues if i.level == "warning"])
            saved = self.model.last_saved_at.strftime("%Y-%m-%d %H:%M:%S") if self.model.last_saved_at else "not saved yet"
            autosaved = self.model.last_autosave_at.strftime("%H:%M:%S") if self.model.last_autosave_at else "-"
            dirty = "dirty" if self.model.dirty else "clean"
            msg = f"{self.model.path.name} | {len(self.model.blocks)} questions | {warn_count} warnings | {dirty} | last save: {saved} | autosave: {autosaved}"
            if extra:
                msg += f" | {extra}"
            self.status.showMessage(msg)

    app = QApplication(sys.argv)
    win = EditorWindow(initial_path)
    win.show()
    return app.exec()


# -----------------------------------------------------------------------------
# CLI entry points for parser/validator smoke tests
# -----------------------------------------------------------------------------

def cli_validate(path: Path) -> int:
    model = QuestionnaireSheetModel(path)
    warnings = [i for i in model.issues if i.level == "warning"]
    print(f"Workbook: {path}")
    print(f"Sheet: {model.sheet_name}")
    print(f"Questions parsed: {len(model.blocks)}")
    print(f"Warnings: {len(warnings)}")
    for issue in model.issues:
        row = f" row {issue.row_number}" if issue.row_number else ""
        qid = f" {issue.qid}" if issue.qid else ""
        print(f"- [{issue.level}] {issue.code}{row}{qid}: {issue.message}")
    return 0


def cli_roundtrip(inp: Path, out: Path) -> int:
    model = QuestionnaireSheetModel(inp)
    model.write_to_workbook(out, make_backup=False)
    print(f"Round-trip saved to {out}")
    print(f"Questions parsed: {len(model.blocks)} | Warnings: {len([i for i in model.issues if i.level == 'warning'])}")
    return 0


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Questionnaire editor for Initial_set_of_questions")
    parser.add_argument("file", nargs="?", type=Path, help="Path to Questionnaire.xlsx")
    parser.add_argument("--validate", action="store_true", help="Validate workbook and print warnings (no UI)")
    parser.add_argument("--roundtrip", nargs=2, metavar=("IN", "OUT"), help="Load workbook and write structurally compatible copy")
    args = parser.parse_args(argv)

    if args.roundtrip:
        inp, out = map(Path, args.roundtrip)
        return cli_roundtrip(inp, out)

    if args.validate:
        if not args.file:
            parser.error("--validate requires FILE")
        return cli_validate(args.file)

    initial = args.file if args.file else None
    return launch_editor(initial)


if __name__ == "__main__":
    raise SystemExit(main())

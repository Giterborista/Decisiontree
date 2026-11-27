"""Display translations only. Questionnaire identifiers and stored values stay English."""
from __future__ import annotations

import json
import re
from pathlib import Path

from flask import has_request_context, session

SUPPORTED_LANGUAGES = ("en", "fr")
TRANSLATABLE_COLUMNS = frozenset({
    "Displayed_Topic", "Information_on_Displayed_Topic", "Question",
    "Possible_answer", "Warning_message_Answer_if_Default_modelling_presets",
    "Message_for_Text", "Information_on_questionnaire",
})
_CATALOG = json.loads((Path(__file__).parent / "ui_fr.json").read_text(encoding="utf-8"))


def get_language() -> str:
    language = session.get("language", "en") if has_request_context() else "en"
    return language if language in SUPPORTED_LANGUAGES else "en"


def translate(text: str, **values: object) -> str:
    result = _CATALOG.get(text, text) if get_language() == "fr" else text
    return result.format(**values) if values else result


def validate_workbook_pair(english: Path, french: Path) -> None:
    """Fail clearly at startup if a translated workbook could change the logic."""
    from openpyxl import load_workbook

    en = load_workbook(english, read_only=True, data_only=True)
    fr = load_workbook(french, read_only=True, data_only=True)
    try:
        if en.sheetnames != fr.sheetnames:
            raise ValueError("The EN/FR questionnaire sheet names or order differ.")
        for name in en.sheetnames:
            left, right = en[name], fr[name]
            if (left.max_row, left.max_column) != (right.max_row, right.max_column):
                raise ValueError(f"The EN/FR questionnaire dimensions differ in {name}.")
            left_rows, right_rows = left.iter_rows(values_only=True), right.iter_rows(values_only=True)
            headers, fr_headers = next(left_rows), next(right_rows)
            if headers != fr_headers:
                raise ValueError(f"The EN/FR questionnaire headers differ in {name}.")
            for row_number, (en_row, fr_row) in enumerate(zip(left_rows, right_rows), 2):
                for column, (en_value, fr_value) in enumerate(zip(en_row, fr_row)):
                    display_field = name == "Initial_set_of_questions" and headers[column] in TRANSLATABLE_COLUMNS
                    if not display_field and en_value != fr_value:
                        raise ValueError(f"EN/FR logic mismatch: {name}, row {row_number}, {headers[column]}.")
                    if display_field:
                        if bool(en_value) != bool(fr_value):
                            raise ValueError(f"EN/FR missing display text: {name}, row {row_number}, {headers[column]}.")
                        # Tokens are parameter keys or literal input markers, never translated.
                        tokens = lambda value: re.findall(r"\[([^\[\]]+)\]", str(value or ""))
                        if tokens(en_value) != tokens(fr_value):
                            raise ValueError(f"EN/FR placeholder mismatch: {name}, row {row_number}, {headers[column]}.")
    finally:
        en.close()
        fr.close()

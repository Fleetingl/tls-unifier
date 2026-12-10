import argparse
import os
import re
import sqlite3
from dataclasses import dataclass

import openpyxl
import pandas as pd


DEFAULT_EXCEL_OUTPUT = "records_consolidated.xlsx"
DEFAULT_DB_OUTPUT = "records.db"
RECORDS_TABLE = "records"
SUMMARY_VIEW = "records_summary"
SHEET_BLACKLIST = {"front", "dashboard", "template", "notes", "summary"}


@dataclass(frozen=True)
class ParserConfig:
    entity_markers: tuple[str, ...] = (
        "responsible name",
        "participant name",
        "owner name",
        "person name",
    )
    reviewer_markers: tuple[str, ...] = (
        "reviewer",
        "evaluator",
        "assessor",
        "supervisor",
    )
    cycle_pattern: str = r"\b(?:eval|assessment|round|cycle|wave)\s*\d+"
    question_column: int = 1
    text_column: int = 2
    score_columns: tuple[int, ...] = (7, 8, 9, 10)
    max_question: int = 100


DEFAULT_CONFIG = ParserConfig()


def clean_name_prefix(text, prefix_list):
    if not text:
        return ""
    text_str = str(text).strip()
    for prefix in prefix_list:
        if text_str.lower().startswith(prefix.lower()):
            text_str = text_str[len(prefix):].strip()
    return re.sub(r"^:\s*", "", text_str).strip()


def is_numeric(val):
    if val is None:
        return False
    if isinstance(val, (int, float)):
        return not pd.isna(val)
    val_str = str(val).strip()
    if val_str.startswith("#") or val_str == "":
        return False
    try:
        float(val_str.replace(",", "."))
        return True
    except ValueError:
        return False


def to_float(val):
    if isinstance(val, (int, float)):
        return float(val)
    return float(str(val).strip().replace(",", "."))


def _find_label_value(sheet, markers, prefixes, max_row=6, max_column=15):
    for row in range(1, min(max_row, sheet.max_row) + 1):
        for column in range(1, min(max_column, sheet.max_column) + 1):
            value = sheet.cell(row=row, column=column).value
            value_text = str(value).strip() if value is not None else ""
            value_lower = value_text.lower()
            if not value_text or not any(marker in value_lower for marker in markers):
                continue

            parts = re.split(r"[:\-]", value_text, maxsplit=1)
            if len(parts) > 1 and parts[1].strip() and not any(
                excluded in parts[1].lower()
                for excluded in ("department", "date", "team", "cycle")
            ):
                candidate = parts[1].strip()
                if not is_numeric(candidate):
                    return candidate

            for offset in (1, 2):
                if column + offset > sheet.max_column:
                    continue
                candidate = sheet.cell(row=row, column=column + offset).value
                candidate_text = str(candidate).strip() if candidate is not None else ""
                if candidate_text and not is_numeric(candidate_text):
                    return candidate_text
    return None


def parse_excel_file(file_path, base_dir=None, config=DEFAULT_CONFIG):
    display_name = os.path.relpath(file_path, base_dir) if base_dir else os.path.basename(file_path)
    print(f"Processing file: {display_name}")
    try:
        workbook = openpyxl.load_workbook(file_path, data_only=True)
    except Exception as exc:
        print(f"Could not open {file_path}: {exc}")
        return []

    file_rows = []
    for sheet_name in workbook.sheetnames:
        sheet_name_normalized = sheet_name.strip().lower()
        if sheet_name_normalized in {
            "front",
            "dashboard",
            "template",
            "notes",
            "summary",
        }:
            continue

        sheet = workbook[sheet_name]
        entity = _find_label_value(
            sheet,
            config.entity_markers,
            config.entity_markers,
            max_column=10,
        )
        if not entity or is_numeric(entity):
            has_questions = any(
                sheet.cell(row=row, column=config.question_column).value in (1, "1")
                for row in range(1, min(30, sheet.max_row) + 1)
            )
            if not has_questions:
                continue
            entity = sheet_name.strip()

        reviewer = _find_label_value(
            sheet,
            config.reviewer_markers,
            config.reviewer_markers,
        ) or "Unknown"

        cycles = {}
        for row in (2, 3):
            if row > sheet.max_row:
                continue
            for column in range(1, sheet.max_column + 1):
                value = sheet.cell(row=row, column=column).value
                if value and re.search(config.cycle_pattern, str(value), re.IGNORECASE):
                    cycles[column] = str(value).strip()
        if not cycles:
            cycles = {
                column: f"Cycle {index}"
                for index, column in enumerate(config.score_columns, start=1)
                if column <= sheet.max_column
            }

        questions_found = 0
        for row in range(1, sheet.max_row + 1):
            question_value = sheet.cell(row=row, column=config.question_column).value
            if isinstance(question_value, (int, float)) and not pd.isna(question_value):
                question_id = int(question_value)
            elif isinstance(question_value, str) and question_value.strip().isdigit():
                question_id = int(question_value.strip())
            else:
                continue

            if not 1 <= question_id <= config.max_question:
                continue

            question = sheet.cell(row=row, column=config.text_column).value
            question = str(question).strip() if question else f"Question {question_id}"
            for column, cycle in cycles.items():
                score_value = sheet.cell(row=row, column=column).value
                if is_numeric(score_value):
                    file_rows.append(
                        {
                            "Entity": entity,
                            "Reviewer": reviewer,
                            "Cycle": cycle,
                            "Question ID": question_id,
                            "Question": question,
                            "Score": to_float(score_value),
                            "Source File": display_name,
                            "Source Sheet": sheet_name,
                        }
                    )
            questions_found += 1

        print(
            f"  Sheet '{sheet_name}': entity '{entity}', "
            f"reviewer '{reviewer}', {questions_found} questions."
        )

    workbook.close()
    return file_rows


def consolidate_directory(
    directory_path,
    output_excel_name=DEFAULT_EXCEL_OUTPUT,
    output_db_name=DEFAULT_DB_OUTPUT,
    config=DEFAULT_CONFIG,
):
    excel_files = []
    for root, _, files in os.walk(directory_path):
        for file_name in files:
            if (
                file_name.endswith(".xlsx")
                and not file_name.startswith("~$")
                and file_name != output_excel_name
            ):
                excel_files.append(os.path.join(root, file_name))

    if not excel_files:
        print("No Excel files found in the selected directory.")
        return None

    all_records = []
    for file_path in excel_files:
        all_records.extend(parse_excel_file(file_path, base_dir=directory_path, config=config))

    if not all_records:
        print("No valid records were extracted.")
        return None

    frame = pd.DataFrame(all_records)
    sorted_frame = frame.sort_values(by=["Entity", "Cycle", "Question ID"])

    excel_out_path = os.path.join(directory_path, output_excel_name)
    sorted_frame.to_excel(excel_out_path, sheet_name="Records", index=False)
    print(f"Consolidated workbook saved to: {excel_out_path}")

    db_out_path = os.path.join(directory_path, output_db_name)
    connection = sqlite3.connect(db_out_path)
    try:
        sorted_frame.to_sql(RECORDS_TABLE, connection, if_exists="replace", index=False)
        connection.execute(
            f"""
            CREATE VIEW IF NOT EXISTS {SUMMARY_VIEW} AS
            SELECT
                "Entity" AS entity,
                "Reviewer" AS reviewer,
                "Cycle" AS cycle,
                AVG("Score") AS average_score,
                COUNT("Score") AS answered_questions
            FROM {RECORDS_TABLE}
            GROUP BY "Entity", "Reviewer", "Cycle"
            """
        )
        connection.commit()
    finally:
        connection.close()
    print(f"SQLite database saved to: {db_out_path}")
    return sorted_frame


def main():
    parser = argparse.ArgumentParser(description="Consolidate generic spreadsheet records.")
    parser.add_argument("directory", nargs="?", default=None)
    parser.add_argument("--output-excel", default=DEFAULT_EXCEL_OUTPUT)
    parser.add_argument("--output-db", default=DEFAULT_DB_OUTPUT)
    args = parser.parse_args()

    directory = args.directory or os.environ.get(
        "SCRAPER_DATA_DIR",
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "data"),
    )
    consolidate_directory(directory, args.output_excel, args.output_db)


if __name__ == "__main__":
    main()

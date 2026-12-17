#!/usr/bin/env python3
"""Build an anonymized monthly-payment star schema from the BMA workbook."""

from __future__ import annotations

import argparse
import json
import re
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_INPUT = ROOT / "data" / "BMA 2026.2027ORIGINAL.xlsx"
DEFAULT_OUTPUT = ROOT / "data" / "processed"
MONTHS = ["Sept.", "Oct.", "Nov.", "Jan.", "Feb.", "Mar.", "May", "Jun.", "Jul."]
MONTH_ORDER = {
    month: position for position, month in enumerate(MONTHS, start=1)
}
MONTH_TERMS = {
    "Sept.": "First Term",
    "Oct.": "First Term",
    "Nov.": "First Term",
    "Jan.": "Second Term",
    "Feb.": "Second Term",
    "Mar.": "Second Term",
    "May": "Third Term",
    "Jun.": "Third Term",
    "Jul.": "Third Term",
}
MONTH_HEADERS = {
    "SEPT": "Sept.",
    "OCT": "Oct.",
    "NOV": "Nov.",
    "JAN": "Jan.",
    "FEB": "Feb.",
    "MAR": "Mar.",
    "MAY": "May",
    "JUN": "Jun.",
    "JUL": "Jul.",
}
REQUIRED_HEADERS = {
    "STUDENT",
    "GENDER",
    "NATIONALITY",
    *MONTH_HEADERS,
}


def normalize_header(value: Any) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(value or "").strip().upper())


def clean_text(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def find_header(rows: list[tuple[Any, ...]]) -> tuple[int, dict[str, int]] | None:
    for row_index, row in enumerate(rows):
        headers: dict[str, int] = {}
        for column_index, value in enumerate(row):
            normalized = normalize_header(value)
            if normalized:
                headers.setdefault(normalized, column_index)
        if REQUIRED_HEADERS.issubset(headers):
            return row_index, headers
    return None


def normalize_gender(value: Any) -> str:
    gender = clean_text(value).upper()
    return gender if gender in {"M", "F"} else "NAO_INFORMADO"


def normalize_nationality(value: Any) -> str:
    nationality = clean_text(value).upper()
    allowed = {"ANGOLA", "NIGERIA", "LEBANESE"}
    return nationality if nationality in allowed else "NAO_INFORMADO"


def level_for_class(class_name: str) -> str:
    prefix = normalize_header(class_name)
    if prefix.startswith("CRECHE"):
        return "CRECHE"
    if prefix.startswith("KG"):
        return "KG"
    if prefix.startswith(("PRI", "PR")):
        return "PRIMARY"
    if prefix.startswith(("JSS", "JS")):
        return "JSS"
    raise ValueError(f"Cannot determine education level for worksheet {class_name!r}")


def get_cell(row: tuple[Any, ...], headers: dict[str, int], name: str) -> Any:
    index = headers.get(name)
    return row[index] if index is not None and index < len(row) else None


def payment_flag(value: Any, sheet_name: str, row_number: int, month: str) -> int:
    marker = clean_text(value).upper()
    if not marker:
        return 0
    if marker == "PAID":
        return 1
    raise ValueError(
        f"Unexpected payment marker in worksheet {sheet_name!r}, "
        f"row {row_number}, month {month}; expected PAID or blank."
    )


def build_star_schema(input_path: Path, output_dir: Path) -> dict[str, Any]:
    if not input_path.is_file():
        raise FileNotFoundError(f"Workbook not found: {input_path}")

    workbook = load_workbook(input_path, read_only=True, data_only=True)
    students: list[dict[str, Any]] = []
    classes: list[dict[str, Any]] = []
    payments: list[dict[str, int]] = []
    source_code_sheets: dict[str, set[str]] = defaultdict(set)
    records_per_class: dict[str, int] = {}
    dob_records = 0

    try:
        for worksheet in workbook.worksheets:
            class_name = " ".join(worksheet.title.split())
            level = level_for_class(class_name)
            rows = list(worksheet.iter_rows(values_only=True))
            found_header = find_header(rows)
            if found_header is None:
                raise ValueError(
                    f"Could not find the student/payment header in "
                    f"worksheet {class_name!r}."
                )

            header_index, headers = found_header
            turma_sk = len(classes) + 1
            classes.append(
                {
                    "turma_sk": turma_sk,
                    "nome_aba_limpo": class_name,
                    "turma": class_name,
                    "nivel_ensino": level,
                }
            )
            class_count = 0

            for row_index, row in enumerate(rows[header_index + 1 :], start=header_index + 2):
                source_code = clean_text(get_cell(row, headers, "STUDENT"))
                name_fields = [
                    clean_text(get_cell(row, headers, field))
                    for field in ("LASTNAME", "FIRSTNAME", "MIDDLENAME")
                ]
                if normalize_header(source_code) in REQUIRED_HEADERS:
                    continue
                if not source_code and not any(name_fields):
                    continue

                alumno_sk = len(students) + 1
                student_code = f"ALUNO{alumno_sk:04d}"
                raw_source_code = source_code.upper()
                if raw_source_code:
                    source_code_sheets[raw_source_code].add(class_name)

                gender = normalize_gender(get_cell(row, headers, "GENDER"))
                nationality = normalize_nationality(
                    get_cell(row, headers, "NATIONALITY")
                )
                phone = clean_text(get_cell(row, headers, "PPHONE"))
                students.append(
                    {
                        "aluno_sk": alumno_sk,
                        "student_code": student_code,
                        "genero": gender,
                        "nacionalidade": nationality,
                        "tem_telefone": int(bool(phone)),
                    }
                )
                if clean_text(get_cell(row, headers, "DOB")):
                    dob_records += 1

                for month_sk, month in enumerate(MONTHS, start=1):
                    month_header = normalize_header(month)
                    payments.append(
                        {
                            "aluno_sk": alumno_sk,
                            "turma_sk": turma_sk,
                            "mes_sk": month_sk,
                            "flag_paid": payment_flag(
                                get_cell(row, headers, month_header),
                                class_name,
                                row_index,
                                month,
                            ),
                        }
                    )
                class_count += 1

            records_per_class[class_name] = class_count
    finally:
        workbook.close()

    dim_month = pd.DataFrame(
        [
            {
                "mes_sk": position,
                "mes_nome": month,
                "ordem_letiva": position,
                "trimestre": MONTH_TERMS[month],
            }
            for position, month in enumerate(MONTHS, start=1)
        ]
    )
    dim_student = pd.DataFrame(students)
    dim_class = pd.DataFrame(classes)
    fact = pd.DataFrame(
        payments, columns=["aluno_sk", "turma_sk", "mes_sk", "flag_paid"]
    )

    output_dir.mkdir(parents=True, exist_ok=True)
    dim_student.to_csv(output_dir / "Dim_Aluno.csv", index=False)
    dim_class.to_csv(output_dir / "Dim_Turma.csv", index=False)
    dim_month.to_csv(output_dir / "Dim_Mes.csv", index=False)
    fact.to_csv(output_dir / "Fato_Pagamento_Mensal.csv", index=False)

    duplicate_source_codes = sum(
        1 for sheet_names in source_code_sheets.values() if len(sheet_names) > 1
    )
    report = {
        "workbook": input_path.name,
        "worksheets": len(classes),
        "alunos": len(students),
        "fact_rows": len(fact),
        "expected_alunos_from_spec": 499,
        "expected_fact_rows_from_spec": 4491,
        "spec_count_matches_workbook": len(students) == 499,
        "source_codes_reused_across_worksheets": duplicate_source_codes,
        "dob_populated_records": dob_records,
        "records_per_class": records_per_class,
        "privacy": {
            "names_exported": False,
            "phone_numbers_exported": False,
            "source_student_codes_exported": False,
            "student_code_is_generated": True,
        },
        "payment_semantics": (
            "PAID maps to 1; blank maps to 0 and is a missing/blank record, "
            "not a confirmed delinquency."
        ),
    }
    (output_dir / "relatorio_qualidade.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return report


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()

    report = build_star_schema(args.input, args.output_dir)
    print(
        f"Created {report['alunos']} anonymized student records and "
        f"{report['fact_rows']} monthly fact rows in {args.output_dir}."
    )
    if not report["spec_count_matches_workbook"]:
        print(
            "WARNING: the workbook record count differs from the specification "
            f"(actual {report['alunos']}, expected 499); see "
            f"{args.output_dir / 'relatorio_qualidade.json'}."
        )


if __name__ == "__main__":
    main()

import csv
import importlib.util
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

ETL_PATH = Path(__file__).resolve().parents[1] / "scripts" / "01_etl_anonimizar.py"
ETL_SPEC = importlib.util.spec_from_file_location("etl_anonimizar", ETL_PATH)
ETL_MODULE = importlib.util.module_from_spec(ETL_SPEC)
ETL_SPEC.loader.exec_module(ETL_MODULE)
build_star_schema = ETL_MODULE.build_star_schema
payment_flag = ETL_MODULE.payment_flag


class EtlTests(unittest.TestCase):
    def test_builds_monthly_star_schema_without_source_identifiers(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            temporary_path = Path(temporary_directory)
            workbook_path = temporary_path / "source.xlsx"
            output_path = temporary_path / "processed"

            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "KG 1 A"
            worksheet.append(["Report title"])
            worksheet.append(["Generated header"])
            worksheet.append(
                [
                    "STUDENT",
                    "LAST NAME",
                    "FIRST NAME",
                    "MIDDLE NAME",
                    "GENDER",
                    "DOB",
                    "AGE",
                    "NATIONALITY",
                    "P/PHONE",
                    "Sept.",
                    "Oct.",
                    "Nov.",
                    "Jan.",
                    "Feb.",
                    "Mar.",
                    "May",
                    "Jun.",
                    "Jul.",
                ]
            )
            worksheet.append(
                [
                    "PRIVATE001",
                    "ExampleSurname",
                    "ExampleName",
                    None,
                    "F",
                    None,
                    None,
                    "ANGOLA",
                    "923456789",
                    "PAID",
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                ]
            )
            worksheet.append(
                [
                    None,
                    "SecondSurname",
                    "SecondName",
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                ]
            )
            workbook.save(workbook_path)

            report = build_star_schema(workbook_path, output_path)

            self.assertEqual(report["alunos"], 2)
            self.assertEqual(report["fact_rows"], 18)
            with (output_path / "Fato_Pagamento_Mensal.csv").open(
                encoding="utf-8", newline=""
            ) as file:
                facts = list(csv.DictReader(file))
            self.assertEqual(
                sum(
                    row["flag_paid"] == "1"
                    for row in facts
                    if row["mes_sk"] == "1"
                ),
                1,
            )
            with (output_path / "Dim_Aluno.csv").open(
                encoding="utf-8", newline=""
            ) as file:
                students = list(csv.DictReader(file))
            self.assertEqual(students[0]["student_code"], "ALUNO0001")
            self.assertEqual(students[0]["genero"], "F")
            self.assertEqual(students[1]["genero"], "NAO_INFORMADO")

            exported = "\n".join(
                path.read_text(encoding="utf-8")
                for path in output_path.glob("*")
                if path.is_file()
            )
            for private_value in (
                "PRIVATE001",
                "ExampleSurname",
                "ExampleName",
                "923456789",
                "SecondSurname",
                "SecondName",
            ):
                self.assertNotIn(private_value, exported)

    def test_payment_markers_are_explicit(self):
        self.assertEqual(payment_flag(" PAID ", "KG 1 A", 5, "Sept."), 1)
        self.assertEqual(payment_flag(None, "KG 1 A", 5, "Sept."), 0)
        with self.assertRaisesRegex(ValueError, "expected PAID or blank"):
            payment_flag("PENDING", "KG 1 A", 5, "Sept.")


if __name__ == "__main__":
    unittest.main()

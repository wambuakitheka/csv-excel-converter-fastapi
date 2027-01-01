import csv
import io
import unittest

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook
from app import app


class ConverterTests(unittest.TestCase):
    def setUp(self):
        self.client = TestClient(
            app,
            base_url="http://127.0.0.1",
        )

    def workbook(self):
        book = Workbook()

        book.active.title = "First"
        book.active.append(["Name", "Value"])

        sheet = book.create_sheet("Second")
        sheet.append(["Code", "Expression"])
        sheet.append(["001", "=1+1"])
        sheet["B2"].data_type = "s"

        data = io.BytesIO()
        book.save(data)
        book.close()
        return data.getvalue()

    def test_pages(self):
        for route in [
            "/", "/csv-to-excel", "/excel-to-csv",
            "/inspect", "/help",
        ]:
            self.assertEqual(self.client.get(route).status_code, 200)

    def test_csv_to_excel(self):
        response = self.client.post(
            "/convert/csv-to-excel",
            files={
                "file": (
                    "input.csv",
                    b"Code,Formula\n001,=1+1\n",
                    "text/csv",
                ),
            },
        )

        self.assertEqual(response.status_code, 200)

        book = load_workbook(io.BytesIO(response.content))

        self.assertEqual(book.active["A2"].value, "001")
        self.assertEqual(book.active["B2"].value, "=1+1")
        self.assertEqual(book.active["B2"].data_type, "s")

        book.close()

    def test_excel_to_csv(self):
        response = self.client.post(
            "/convert/excel-to-csv",
            files={"file": ("input.xlsx", self.workbook())},
            data={"sheet": "2"},
        )

        self.assertEqual(response.status_code, 200)

        rows = list(csv.reader(io.StringIO(
            response.content.decode("utf-8-sig")
        )))

        self.assertEqual(rows[1], ["001", "'=1+1"])

    def test_preview(self):
        response = self.client.post(
            "/inspect",
            files={"file": ("input.csv", b"Name\nExample\n")},
        )

        self.assertEqual(response.status_code, 200)
        self.assertIn("Example", response.text)

    def test_invalid_workbook(self):
        response = self.client.post(
            "/convert/excel-to-csv",
            files={"file": ("bad.xlsx", b"invalid workbook")},
        )
        self.assertEqual(response.status_code, 400)

    def test_invalid_sheet(self):
        response = self.client.post(
            "/convert/excel-to-csv",
            files={"file": ("input.xlsx", self.workbook())},
            data={"sheet": "10"},
        )
        self.assertEqual(response.status_code, 400)

    def test_empty_file(self):
        response = self.client.post(
            "/convert/csv-to-excel",
            files={"file": ("empty.csv", b"")},
        )
        self.assertEqual(response.status_code, 400)


if __name__ == "__main__":
    unittest.main()

import csv
import io
import zipfile

from datetime import date, datetime, time
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell

MAX_BYTES = 5 * 1024 * 1024
MAX_ROWS = 10000
MAX_COLUMNS = 100
MAX_CELLS = 250000

DELIMITERS = {
    "comma": ",",
    "semicolon": ";",
    "tab": "\t",
}


class ConversionError(ValueError):
    pass


def delimiter_value(name):
    if name not in DELIMITERS:
        raise ConversionError("Unsupported CSV delimiter.")

    return DELIMITERS[name]


def check_rows(rows):
    if not rows or not any(rows):
        raise ConversionError("The file contains no data.")

    if len(rows) > MAX_ROWS:
        raise ConversionError("Maximum row count exceeded.")

    if max(map(len, rows)) > MAX_COLUMNS:
        raise ConversionError("Maximum column count exceeded.")

    if sum(map(len, rows)) > MAX_CELLS:
        raise ConversionError("Maximum cell count exceeded.")


def read_csv(raw, delimiter="comma"):
    separator = delimiter_value(delimiter)

    try:
        text = raw.decode("utf-8-sig")
        reader = csv.reader(
            io.StringIO(text, newline=""),
            delimiter=separator,
            strict=True,
        )

        rows = []
        cells = 0

        for row in reader:
            cells += len(row)

            if (
                len(rows) >= MAX_ROWS
                or len(row) > MAX_COLUMNS
                or cells > MAX_CELLS
            ):
                raise ConversionError("Spreadsheet exceeds supported dimensions.")

            if any(len(value) > 32767 for value in row):
                raise ConversionError("A cell exceeds the Excel text limit.")

            rows.append(row)

    except UnicodeDecodeError:
        raise ConversionError("CSV files must use UTF-8 encoding.") from None

    except csv.Error:
        raise ConversionError("Invalid CSV structure.") from None

    check_rows(rows)
    return rows


def check_archive(raw):
    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as archive:
            files = archive.infolist()

            if len(files) > 2000:
                raise ConversionError("Workbook contains too many archive entries.")

            if sum(item.file_size for item in files) > 30 * 1024 * 1024:
                raise ConversionError("Expanded workbook exceeds 30 MiB.")

            if any(item.flag_bits & 1 for item in files):
                raise ConversionError("Encrypted workbooks are unsupported.")

    except zipfile.BadZipFile:
        raise ConversionError("Invalid XLSX workbook.") from None


def read_excel(raw, sheet=1):
    check_archive(raw)

    try:
        workbook = load_workbook(
            io.BytesIO(raw),
            read_only=True,
            data_only=True,
            keep_links=False,
        )
    except Exception:
        raise ConversionError("Unable to open XLSX workbook.") from None

    try:
        sheets = workbook.sheetnames

        if not 1 <= sheet <= len(sheets):
            raise ConversionError(
                f"Worksheet must be between 1 and {len(sheets)}."
            )

        worksheet = workbook.worksheets[sheet - 1]

        if (
            (worksheet.max_row or 0) > MAX_ROWS
            or (worksheet.max_column or 0) > MAX_COLUMNS
        ):
            raise ConversionError("Worksheet exceeds supported dimensions.")

        rows = []
        cells = 0

        for row in worksheet.iter_rows(values_only=True):
            cells += len(row)

            if (
                len(rows) >= MAX_ROWS
                or len(row) > MAX_COLUMNS
                or cells > MAX_CELLS
            ):
                raise ConversionError("Worksheet exceeds supported dimensions.")

            rows.append(list(row))

        check_rows(rows)
        return rows, sheets

    except ConversionError:
        raise

    except Exception:
        raise ConversionError("Unable to read worksheet data.") from None

    finally:
        workbook.close()


def csv_to_excel(raw, delimiter="comma"):
    rows = read_csv(raw, delimiter)
    workbook = Workbook(write_only=True)
    worksheet = workbook.create_sheet("Data")

    try:
        for row in rows:
            cells = []

            for value in row:
                cell = WriteOnlyCell(worksheet, value=value)

                # Preserve text, including leading zeros and formula-like input.
                cell.data_type = "s"
                cells.append(cell)

            worksheet.append(cells)

        output = io.BytesIO()
        workbook.save(output)
        return output.getvalue()

    except (ValueError, TypeError):
        raise ConversionError("CSV contains unsupported cell values.") from None

    finally:
        workbook.close()


def safe_csv_value(value):
    if value is None:
        return ""

    if isinstance(value, (datetime, date, time)):
        return value.isoformat()

    if isinstance(value, str):
        if (
            value.lstrip().startswith(("=", "+", "-", "@"))
            or value.startswith(("\t", "\r", "\n"))
        ):
            return "'" + value

    return value


def excel_to_csv(raw, sheet=1, delimiter="comma"):
    rows, sheets = read_excel(raw, sheet)

    output = io.StringIO(newline="")
    writer = csv.writer(output, delimiter=delimiter_value(delimiter))

    writer.writerows([
        [safe_csv_value(value) for value in row]
        for row in rows
    ])

    return output.getvalue().encode("utf-8-sig")


def inspect_file(raw, extension, delimiter="comma", sheet=1):
    if extension == ".csv":
        rows = read_csv(raw, delimiter)
        sheets = []

    elif extension == ".xlsx":
        rows, sheets = read_excel(raw, sheet)

    else:
        raise ConversionError("Only CSV and XLSX files are supported.")

    return {
        "row_count": len(rows),
        "column_count": max(map(len, rows)),
        "sheets": sheets,
        "preview": [
            ["" if item is None else str(item) for item in row[:20]]
            for row in rows[:15]
        ],
    }

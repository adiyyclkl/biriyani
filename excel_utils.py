import csv
import io

from flask import Response
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill


def build_sample_excel(headers: list[str], sample_rows: list[list], filename: str, sheet_name: str = "Data") -> Response:
    """Generate a formatted .xlsx file (sample or export) and return it as a Flask Response."""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    ws.append(headers)
    header_fill = PatternFill(start_color="15803D", end_color="15803D", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font

    for row in sample_rows:
        ws.append(row)

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 14), 38)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return Response(
        output.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


def build_multi_sheet_excel_fast(sheets: list[tuple[str, list[str], list[list]]], filename: str) -> Response:
    """
    Build a multi-sheet .xlsx workbook using openpyxl write_only=True mode.
    Uses minimal CPU and RAM even with 10,000+ rows (no per-cell style objects or column scans).
    """
    wb = Workbook(write_only=True)
    for sheet_title, headers, rows in sheets:
        ws = wb.create_sheet(title=sheet_title[:31])
        ws.append(headers)
        for row in rows:
            ws.append(row)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return Response(
        output.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


def read_spreadsheet_rows(file_storage) -> list[dict]:
    """
    Parse an uploaded .xlsx or .csv file into a list of dicts with lowercase stripped keys.
    Raises ValueError for unsupported file types or empty/invalid files.
    """
    filename = (file_storage.filename or "").lower()
    raw_bytes = file_storage.read()
    if not raw_bytes:
        raise ValueError("Uploaded file is empty.")

    if filename.endswith(".csv"):
        text = raw_bytes.decode("utf-8-sig", errors="replace")
        reader = csv.DictReader(io.StringIO(text))
        rows = []
        for r in reader:
            cleaned = {(k or "").strip().lower(): (v or "").strip() for k, v in r.items() if k}
            if any(cleaned.values()):
                rows.append(cleaned)
        return rows

    if filename.endswith(".xlsx"):
        wb = load_workbook(io.BytesIO(raw_bytes), data_only=True)
        ws = wb.active
        all_rows = list(ws.iter_rows(values_only=True))
        if not all_rows:
            return []
        headers = [str(h or "").strip().lower() for h in all_rows[0]]
        rows = []
        for raw in all_rows[1:]:
            row_dict = {}
            for idx, h in enumerate(headers):
                if not h:
                    continue
                val = raw[idx] if idx < len(raw) else ""
                row_dict[h] = "" if val is None else str(val).strip()
            if any(row_dict.values()):
                rows.append(row_dict)
        return rows

    raise ValueError("Unsupported file format. Please upload an .xlsx or .csv file.")

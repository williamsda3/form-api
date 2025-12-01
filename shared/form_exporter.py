"""
Form export logic for Teams bot
Extracted from export_form_responses.py
"""
import io
from typing import List, Dict
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo


def auto_detect_field_map(columns: List[Dict]) -> Dict[str, str]:
    """Auto-generate field map from column definitions"""
    field_map = {}

    for col in columns:
        internal_name = col.get("name")
        display_name = col.get("displayName", internal_name)

        if internal_name and display_name:
            field_map[internal_name] = display_name

    return field_map


def build_matrix(items: List[Dict], field_map: Dict[str, str]) -> List[List[str]]:
    """
    Build a matrix:
        Row 0: ["Question", "Response 1", "Response 2", ...]
        Row i>0: [QuestionText, answer_for_submission1, answer_for_submission2, ...]
    """
    # Sort items by created date or ID to keep order stable
    sorted_items = sorted(items, key=lambda it: it.get("id", 0))

    # Header row
    header = ["Question"]
    for idx, item in enumerate(sorted_items, start=1):
        fields = item.get("fields", {})
        label = fields.get("Title") or fields.get("id") or f"Response {idx}"
        header.append(str(label))

    matrix: List[List[str]] = [header]

    # For each question (field in field_map), build a row
    for internal_name, question_text in field_map.items():
        row = [question_text]
        for item in sorted_items:
            fields = item.get("fields", {})
            value = fields.get(internal_name, "")
            # Convert non-string types to string
            if value is None:
                value = ""
            row.append(str(value))
        matrix.append(row)

    return matrix


def get_excel_column_letter(col_num: int) -> str:
    """Convert column number to Excel letter (1=A, 27=AA, etc.)"""
    result = ""
    while col_num > 0:
        col_num -= 1
        result = chr(65 + (col_num % 26)) + result
        col_num //= 26
    return result


def matrix_to_excel_bytes(matrix: List[List[str]], table_name: str) -> bytes:
    """Convert matrix to Excel file with table formatting"""
    wb = Workbook()
    ws = wb.active
    ws.title = "ResponsesMatrix"

    # Add all rows to worksheet
    for r in matrix:
        ws.append(r)

    # Create a table from the data
    if len(matrix) > 0:
        num_rows = len(matrix)
        num_cols = len(matrix[0]) if matrix else 0

        if num_rows > 0 and num_cols > 0:
            last_col = get_excel_column_letter(num_cols)
            table_ref = f"A1:{last_col}{num_rows}"

            # Clean table name (remove special chars)
            clean_table_name = "".join(c for c in table_name if c.isalnum())[:50]

            # Create table
            tab = Table(displayName=clean_table_name, ref=table_ref)

            # Add a table style
            style = TableStyleInfo(
                name="TableStyleMedium2",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False
            )
            tab.tableStyleInfo = style

            # Add the table to the worksheet
            ws.add_table(tab)

    # Save to bytes
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.read()


def export_form_to_excel(
    sp_client,
    list_id: str,
    list_name: str,
    drive_id: str,
    exports_folder: str
) -> Dict:
    """
    Export a SharePoint list to Excel in matrix format
    Returns dict with file info
    """
    # Get list items
    items = sp_client.get_list_items(list_id)

    if not items:
        raise ValueError("No responses found in this list")

    # Get columns and auto-detect field map
    columns = sp_client.get_list_columns(list_id)
    field_map = auto_detect_field_map(columns)

    # Build matrix
    matrix = build_matrix(items, field_map)

    # Generate Excel file
    excel_bytes = matrix_to_excel_bytes(matrix, list_name)

    # Generate filename
    safe_name = "".join(c for c in list_name if c.isalnum() or c in (' ', '-', '_')).strip()
    safe_name = safe_name.replace(' ', '')
    file_name = f"{safe_name}.xlsx"

    # Upload to SharePoint
    web_url = sp_client.upload_file_bytes(
        drive_id,
        exports_folder,
        file_name,
        excel_bytes
    )

    return {
        "file_name": file_name,
        "web_url": web_url,
        "num_responses": len(items),
        "num_fields": len(field_map)
    }

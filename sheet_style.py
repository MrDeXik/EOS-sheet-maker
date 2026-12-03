import openpyxl
from openpyxl.styles import Alignment, PatternFill
from openpyxl.utils import get_column_letter

def style_excel_file(filename: str, agecatKey: str) -> None:
    wb = openpyxl.load_workbook(filename)
    ws = wb.active
    if ws is None:
        raise ValueError("Error: No active worksheet found in the Excel file.")

    ws.freeze_panes = "B2"

    # 1. Auto-adjust column widths based on header (key) names or content length
    for col in ws.columns:
        max_len = 0
        col_idx = col[0].column
        if col_idx is None:
            continue
        col_letter = get_column_letter(col_idx)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        # Set width with some padding (minimum width of 12)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

    # 2. Center-align all cells in the worksheet except for the first column
    center_aligned = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=2, max_col=ws.max_column):
        for cell in row:
            cell.alignment = center_aligned

    cat_col_idx = None
    for col_idx, cell in enumerate(ws[1], start=1):
        if cell.value == agecatKey:
            cat_col_idx = col_idx
            break

    # Define color fills based on age category
    fill_u8 = PatternFill(start_color="616161", end_color="616161", fill_type="solid")  # Soft gray
    fill_u10 = PatternFill(start_color="C6E0F0", end_color="C6E0F0", fill_type="solid")  # Soft blue
    fill_u12 = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")  # Soft yellow
    fill_u14 = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")  # Soft green
    fill_u16 = PatternFill(start_color="FCE5CD", end_color="FCE5CD", fill_type="solid")  # Soft orange
    fill_u18 = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")  # Soft red
    fill_u21 = PatternFill(start_color="E1D5E7", end_color="E1D5E7", fill_type="solid")  # Soft purple
    fill_sen = PatternFill(start_color="fa2df0", end_color="fa2df0", fill_type="solid")  # Soft pink

    # 2. Apply background colors row-by-row based on the category column value
    if cat_col_idx is not None:
        for row in range(2, ws.max_row + 1):  # Start from 2 to skip header row
            cat_value = str(ws.cell(row=row, column=cat_col_idx).value)

            target_fill = None
            if "U8" in cat_value:
                target_fill = fill_u8
            elif "U10" in cat_value:
                target_fill = fill_u10
            elif "U12" in cat_value:
                target_fill = fill_u12
            elif "U14" in cat_value:
                target_fill = fill_u14
            elif "U16" in cat_value:
                target_fill = fill_u16
            elif "U18" in cat_value:
                target_fill = fill_u18
            elif "U21" in cat_value:
                target_fill = fill_u21
            elif "Sen" in cat_value:
                target_fill = fill_sen

            if target_fill:
                for col in range(1, ws.max_column + 1):
                    ws.cell(row=row, column=col).fill = target_fill

    wb.save(filename)
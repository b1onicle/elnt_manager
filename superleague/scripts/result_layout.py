"""Tour result columns shared by the draw, group tables and finals."""

from copy import copy

from openpyxl.utils import get_column_letter


HEADER_ROWS = (6, 21, 36, 51)
RATIO_COLUMNS = (23, 24, 25)
PLACE_COLUMN = 26
LEGACY_PLACE_COLUMN = 24


def place_column(ws):
    """Previous tour files may still store the place in X."""
    return PLACE_COLUMN if ws["Z6"].value == "М" else LEGACY_PLACE_COLUMN


def ensure_result_layout(ws):
    """Upgrade the original four tables in place, preserving typed places."""
    if place_column(ws) == PLACE_COLUMN:
        return False
    if ws["X6"].value != "М" or ws["W6"].value != "С":
        raise ValueError("Неизвестный формат таблицы тура. Проверьте заголовки W6 и X6.")
    if any(cell.value is not None for row in ws["Y1:Z63"] for cell in row):
        raise ValueError("В столбцах Y и Z уже есть данные. Проверьте таблицу тура.")

    for row in (1, 2, 3):
        if f"A{row}:X{row}" in ws.merged_cells:
            ws.unmerge_cells(f"A{row}:X{row}")
            ws.merge_cells(f"A{row}:Z{row}")

    for header in HEADER_ROWS:
        ws[f"Z{header}"]._style = copy(ws[f"X{header}"]._style)
        ws[f"Z{header}"] = "М"
        for column, label in zip(RATIO_COLUMNS, ("Коэф. встреч", "Коэф. партий", "Коэф. очков")):
            cell = ws.cell(header, column)
            cell._style = copy(ws[f"W{header}"]._style)
            cell.value = label

        for row in range(header + 1, header + 13, 2):
            old_place = ws[f"X{row}"]
            new_place = ws[f"Z{row}"]
            new_place._style = copy(old_place._style)
            new_place.value = old_place.value
            ws.merge_cells(f"Z{row}:Z{row+1}")
            ws.merge_cells(f"Y{row}:Y{row+1}")
            for column in RATIO_COLUMNS:
                cell = ws.cell(row, column)
                cell._style = copy(ws[f"W{row}"]._style)
                # Old templates have placeholder formulas in W referencing empty cells.
                if column != RATIO_COLUMNS[0] or cell.data_type == "f":
                    cell.value = None
                cell.number_format = "0.000"

    for row in range(37, 64):
        cell = ws[f"C{row}"]
        if cell.data_type == "f" and "$X$" in cell.value:
            cell.value = cell.value.replace("$X$", "$Z$")
    for column in RATIO_COLUMNS:
        ws.column_dimensions[get_column_letter(column)].width = 15
    ws.column_dimensions["Z"].width = 6
    return True

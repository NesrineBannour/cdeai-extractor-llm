import argparse
import re
import unicodedata
from copy import copy
from openpyxl import load_workbook, Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIGURATION
# ============================================================
def parse_args():
    parser = argparse.ArgumentParser(
        description="Merge of two Excel files per report_name"
    )

    parser.add_argument(
        "file1",
        help="First Excel file"
    )

    parser.add_argument(
        "file2",
        help="Second Excel file"
    )

    parser.add_argument(
        "-o",
        "--output",
        default="merged.xlsx",
        help="Fichier Excel de sortie"
    )

    return parser.parse_args()


def normalize_report_name(value):
    """
    Normalise the report_name only for the comparison.
    The original value in the Excel is not modified.
    """

    if value is None:
        return ""

    value = str(value).strip()

    value = unicodedata.normalize("NFD", value)
    value = "".join(
        c for c in value
        if unicodedata.category(c) != "Mn"
    )

    value = value.lower()

    # Words to ignore for the comparaison
    words_to_remove = [
        "corrige",
        "corrigé",
        "prénom présent",
        ".txt"

    ]

    for word in words_to_remove:
        value = re.sub(
            rf"\b{re.escape(word)}\b",
            "",
            value,
            flags=re.IGNORECASE
        ).strip()

    return value


def copy_cell(source_cell, target_cell):
    """
    Copie the value + all the visual foramt of a cell.
    """
    if source_cell.data_type == "f":
        # On conserve la formule telle quelle
        target_cell.value = source_cell.value
    else:
        target_cell.value = source_cell.value

    if source_cell.has_style:
        target_cell._style = copy(source_cell._style)

    if source_cell.number_format:
        target_cell.number_format = source_cell.number_format

    if source_cell.alignment:
        target_cell.alignment = copy(source_cell.alignment)

    if source_cell.protection:
        target_cell.protection = copy(source_cell.protection)

    if source_cell.font:
        target_cell.font = copy(source_cell.font)

    if source_cell.fill:
        target_cell.fill = copy(source_cell.fill)

    if source_cell.border:
        target_cell.border = copy(source_cell.border)


def copy_row(source_ws, source_row, target_ws, target_row):
    """
    Copie a complete raw with the styling.
    """
    for col in range(1, source_ws.max_column + 1):
        source_cell = source_ws.cell(source_row, col)
        target_cell = target_ws.cell(target_row, col)

        copy_cell(source_cell, target_cell)

    if source_ws.row_dimensions[source_row].height is not None:
        target_ws.row_dimensions[target_row].height = (
            source_ws.row_dimensions[source_row].height
        )

    target_ws.row_dimensions[target_row].hidden = (
        source_ws.row_dimensions[source_row].hidden
    )


def get_report_blocks(ws):
    """
    Detect the blocs of rows belonging to each report_name.

    Example :

    report_name | Variables
    ------------|----------
    REPORT_A    | var1
                | var2
                | var3
    REPORT_B    | var4
                | var5

    return :

    {
        "REPORT_A": (2, 4),
        "REPORT_B": (5, 6)
    }
    """

    blocks = {}

    current_report = None
    start_row = None

    for row in range(1, ws.max_row + 1):

        value = ws.cell(row, 1).value

        if value is not None and str(value).strip() != "":
            original_report = str(value).strip()

            # Ignore heading
            if original_report.lower() == "report_name":
                continue

            normalized_report = normalize_report_name(original_report)

            if current_report is not None:
                blocks[current_report] = (
                    start_row,
                    row - 1
                )

            current_report = normalized_report
            start_row = row

    # Last bloc
    if current_report is not None:
        blocks[current_report] = (
            start_row,
            ws.max_row
        )

    # Remove completely empty rows at the end of each block
    cleaned_blocks = {}

    for report, (start, end) in blocks.items():

        while end >= start:

            if all(
                ws.cell(end, col).value is None
                or str(ws.cell(end, col).value).strip() == ""
                for col in range(1, ws.max_column + 1)
            ):
                end -= 1
            else:
                break

        cleaned_blocks[report] = (start, end)

    return cleaned_blocks


def copy_sheet_properties(source_ws, target_ws):

    for col_letter, dimension in source_ws.column_dimensions.items():
        target_ws.column_dimensions[col_letter].width = dimension.width
        target_ws.column_dimensions[col_letter].hidden = dimension.hidden

    for row_num, dimension in source_ws.row_dimensions.items():
        target_ws.row_dimensions[row_num].height = dimension.height
        target_ws.row_dimensions[row_num].hidden = dimension.hidden

    # Freeze panes
    target_ws.freeze_panes = source_ws.freeze_panes

    # Auto filter
    if source_ws.auto_filter.ref:
        target_ws.auto_filter.ref = source_ws.auto_filter.ref

    # Print settings
    target_ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines

    target_ws.page_setup.orientation = source_ws.page_setup.orientation
    target_ws.page_setup.paperSize = source_ws.page_setup.paperSize
    target_ws.page_setup.fitToWidth = source_ws.page_setup.fitToWidth
    target_ws.page_setup.fitToHeight = source_ws.page_setup.fitToHeight

    target_ws.page_margins.left = source_ws.page_margins.left
    target_ws.page_margins.right = source_ws.page_margins.right
    target_ws.page_margins.top = source_ws.page_margins.top
    target_ws.page_margins.bottom = source_ws.page_margins.bottom


def copy_merged_cells(source_ws, target_ws):

    for merged_range in source_ws.merged_cells.ranges:
        try:
            target_ws.merge_cells(str(merged_range))
        except Exception:
            pass


def copy_data_validations(source_ws, target_ws, row_mapping):
    """
    Copy Data Validations.
    """

    for source_dv in source_ws.data_validations.dataValidation:

        new_dv = DataValidation(
            type=source_dv.type,
            formula1=source_dv.formula1,
            formula2=source_dv.formula2,
            allow_blank=source_dv.allow_blank
        )

        # Copy dropdown
        new_dv.error = source_dv.error
        new_dv.errorTitle = source_dv.errorTitle
        new_dv.prompt = source_dv.prompt
        new_dv.promptTitle = source_dv.promptTitle
        new_dv.showErrorMessage = source_dv.showErrorMessage
        new_dv.showInputMessage = source_dv.showInputMessage
        new_dv.showDropDown = source_dv.showDropDown

        target_ws.add_data_validation(new_dv)

        for sqref in source_dv.sqref.ranges:

            min_col = sqref.min_col
            max_col = sqref.max_col
            min_row = sqref.min_row
            max_row = sqref.max_row

            mapped_rows = []

            for r in range(min_row, max_row + 1):
                if r in row_mapping:
                    mapped_rows.append(row_mapping[r])

            if not mapped_rows:
                continue

            for target_row in mapped_rows:

                if min_col == max_col:
                    cell_range = (
                        f"{get_column_letter(min_col)}{target_row}"
                    )
                else:
                    cell_range = (
                        f"{get_column_letter(min_col)}{target_row}:"
                        f"{get_column_letter(max_col)}{target_row}"
                    )

                new_dv.add(cell_range)


def check_merged_variable_counts(
    ws,
    variable_col=2,
    report_col=1
):
    """
    Verify that after the merge all reports
    have the same number of variables.
    """

    report_counts = {}
    current_report = None

    for row in range(2, ws.max_row + 1):

        report_value = ws.cell(row, report_col).value
        variable_value = ws.cell(row, variable_col).value

        if report_value is not None:
            report_value = str(report_value).strip()

            if report_value:
                current_report = report_value

                if current_report not in report_counts:
                    report_counts[current_report] = 0

        if (
            current_report is not None
            and variable_value is not None
            and str(variable_value).strip() != ""
        ):
            report_counts[current_report] += 1

    if not report_counts:
        raise ValueError(
            "No report_name found in the final file."
        )

    reference_report = next(iter(report_counts))
    expected_count = report_counts[reference_report]

    print()
    print("=" * 70)
    print("POST-FUSION")
    print("=" * 70)

    print(
        f"Reference : {reference_report} "
        f"→ {expected_count} variables"
    )

    errors = []

    for report, count in report_counts.items():

        if count == expected_count:

            print(
                f"OK       {report}: "
                f"{count} variables"
            )

        else:

            print(
                f"WARNING  {report}: "
                f"{count} variables "
                f"(attendu : {expected_count})"
            )

            errors.append(
                {
                    "report_name": report,
                    "actual": count,
                    "expected": expected_count
                }
            )

    print("-" * 70)

    if errors:

        print(
            f"ERROR : {len(errors)} report(s) "
            "have a different number of variables."
        )

        return False

    print(
        f"OK : All the {len(report_counts)} reports "
        f"have {expected_count} variables."
    )

    print("=" * 70)

    return True


def main():

    args = parse_args()

    print("File1 :", args.file1)
    print("File 2 :", args.file2)
    print("Output    :", args.output)

    wb1 = load_workbook(args.file1)
    wb2 = load_workbook(args.file2)

    ws1 = wb1.worksheets[0]

    ws2 = wb2.worksheets[0]

    wb_out = Workbook()

    ws_out = wb_out.active
    ws_out.title = ws1.title

    copy_sheet_properties(ws1, ws_out)

    # --------------------------------------------------------
    # Header
    # --------------------------------------------------------

    for col in range(1, ws1.max_column + 1):

        copy_cell(
            ws1.cell(1, col),
            ws_out.cell(1, col)
        )

    # --------------------------------------------------------
    # Blocs
    # --------------------------------------------------------

    blocks1 = get_report_blocks(
        ws1,
    )

    blocks2 = get_report_blocks(
        ws2,
    )

    reports = list(blocks1.keys())

    for report in blocks2:

        if report not in reports:
            reports.append(report)

    # --------------------------------------------------------
    # Fusion
    # --------------------------------------------------------

    current_row = 2

    mapping1 = {}
    mapping2 = {}

    for report in reports:

        # ===== FILE 1 =====

        if report in blocks1:

            start, end = blocks1[report]

            for source_row in range(start, end + 1):

                target_row = current_row

                copy_row(
                    ws1,
                    source_row,
                    ws_out,
                    target_row
                )

                mapping1[source_row] = target_row

                current_row += 1

        # ===== FILE 2 =====

        if report in blocks2:

            start, end = blocks2[report]

            for source_row in range(start, end + 1):

                target_row = current_row

                copy_row(
                    ws2,
                    source_row,
                    ws_out,
                    target_row
                )

                # Report_name is shown only once
                ws_out.cell(target_row, 1).value = None

                mapping2[source_row] = target_row

                current_row += 1

    # --------------------------------------------------------
    # Dropdowns
    # --------------------------------------------------------

    copy_data_validations(
        ws1,
        ws_out,
        mapping1
    )

    copy_data_validations(
        ws2,
        ws_out,
        mapping2
    )

    # --------------------------------------------------------
    # Filter
    # --------------------------------------------------------

    max_col = get_column_letter(ws_out.max_column)

    ws_out.auto_filter.ref = (
        f"A1:{max_col}{ws_out.max_row}"
    )

    is_valid = check_merged_variable_counts(ws_out)

    if not is_valid:
        print()
        print("❌ File not saved.")
        raise SystemExit(1)

    # --------------------------------------------------------
    # Save
    # --------------------------------------------------------

    wb_out.save(args.output)

    print()
    print("Fusion completed.")
    print("File created :", args.output)


if __name__ == "__main__":
    main()

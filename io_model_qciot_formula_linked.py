from __future__ import annotations

from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from io_model_qciot_aggregated import (
    AGGREGATE_LABEL_OVERRIDE,
    AGGREGATION_PATH,
    WORKBOOK_PATH,
    aggregate_system,
    build_diagnostics,
    build_matrix_labels,
    load_aggregation_scheme,
    load_detailed_system,
)


OUTPUT_PATH = Path(__file__).with_name("QCIOT_formula_linked_95.xlsx")

METHOD_SHEET = "Linked_Method"
MAP_LINKED_SHEET = "Agg_Map_Linked"
CATEGORIES_LINKED_SHEET = "Agg_Categories_Linked"
ROW_AGG_SHEET = "Agg_RowAgg"
CC_LINKED_SHEET = "Agg_C-C_Linked"
A_LINKED_SHEET = "Agg_A_Linked"
I_LINKED_SHEET = "Agg_I_Linked"
I_MINUS_A_LINKED_SHEET = "Agg_I-A_Linked"
LEONTIEF_FALLBACK_SHEET = "Agg_Leontief_Fallback"
LEONTIEF_LINKED_SHEET = "Agg_Leontief_Linked"
BALANCING_LINKED_SHEET = "Agg_Balancing_Linked"
DIAGNOSTICS_LINKED_SHEET = "Agg_Diagnostics_Linked"

HEADER_FILL = PatternFill(fill_type="solid", fgColor="D9EAF7")
HEADER_FONT = Font(bold=True)

MAP_HEADER_ROW = 1
MAP_DATA_START_ROW = 2
MATRIX_HEADER_CODE_ROW = 1
MATRIX_HEADER_NAME_ROW = 2
MATRIX_DATA_START_ROW = 3
MATRIX_LABEL_COLS = 2
MATRIX_DATA_START_COL = 3

DETAIL_SOURCE_DATA_START_ROW = 5
DETAIL_SOURCE_DATA_END_ROW = 477
DETAIL_SOURCE_Z_START_COL = 3
DETAIL_SOURCE_INTCON_COL = 476
DETAIL_SOURCE_FINAL_USE_START_COL = 477
DETAIL_SOURCE_FINAL_USE_END_COL = 781
DETAIL_SOURCE_IPTEX_COL = 782
DETAIL_SOURCE_TOTUSE_COL = 783
DETAIL_SOURCE_GDP_COL = 784
DETAIL_SOURCE_Z_END_COL = DETAIL_SOURCE_INTCON_COL - 1


def qsheet(name: str) -> str:
    return "'" + name.replace("'", "''") + "'"


def copy_sheet_contents(source_ws: Worksheet, target_ws: Worksheet) -> None:
    for row in source_ws.iter_rows():
        for cell in row:
            target = target_ws[cell.coordinate]
            target.value = cell.value
            if cell.has_style:
                target.font = copy(cell.font)
                target.fill = copy(cell.fill)
                target.border = copy(cell.border)
                target.alignment = copy(cell.alignment)
                target.protection = copy(cell.protection)
                target.number_format = cell.number_format
            if cell.hyperlink:
                target._hyperlink = copy(cell.hyperlink)
            if cell.comment:
                target.comment = copy(cell.comment)

    for column_letter, dimension in source_ws.column_dimensions.items():
        target_ws.column_dimensions[column_letter].width = dimension.width
        target_ws.column_dimensions[column_letter].hidden = dimension.hidden
        target_ws.column_dimensions[column_letter].bestFit = dimension.bestFit

    for row_index, dimension in source_ws.row_dimensions.items():
        target_ws.row_dimensions[row_index].height = dimension.height
        target_ws.row_dimensions[row_index].hidden = dimension.hidden

    for merged_range in source_ws.merged_cells.ranges:
        target_ws.merge_cells(str(merged_range))

    target_ws.freeze_panes = source_ws.freeze_panes
    target_ws.sheet_view.zoomScale = source_ws.sheet_view.zoomScale
    target_ws.sheet_format.defaultColWidth = source_ws.sheet_format.defaultColWidth
    target_ws.sheet_format.defaultRowHeight = source_ws.sheet_format.defaultRowHeight
    target_ws.auto_filter.ref = source_ws.auto_filter.ref


def format_header_rows(ws: Worksheet, header_rows: int) -> None:
    for row_index in range(1, header_rows + 1):
        for cell in ws[row_index]:
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = Alignment(wrap_text=True, vertical="top")


def format_formula_sheet(
    ws: Worksheet,
    *,
    header_rows: int,
    freeze_panes: str,
    first_col_width: float = 14,
    second_col_width: float = 42,
    other_col_width: float = 16,
) -> None:
    format_header_rows(ws, header_rows)
    ws.freeze_panes = freeze_panes
    ws.auto_filter.ref = ws.dimensions
    ws.column_dimensions["A"].width = first_col_width
    ws.column_dimensions["B"].width = second_col_width
    for col_idx in range(3, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = other_col_width


def set_calc_mode(workbook) -> None:
    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True


def write_method_sheet(ws: Worksheet) -> None:
    rows = [
        ("Item", "Value"),
        ("Source workbook", WORKBOOK_PATH.name),
        ("Aggregation workbook", AGGREGATION_PATH.name),
        ("Output workbook", OUTPUT_PATH.name),
        ("Design", "Original QC workbook plus linked aggregation/formula sheets"),
        ("Formula chain", "sorting/categories -> Agg_Map_Linked -> Agg_RowAgg -> Agg_C-C_Linked -> Agg_A/I/I-A -> Agg_Leontief_Linked -> Agg_Balancing_Linked"),
        ("Aggregate 26 label", AGGREGATE_LABEL_OVERRIDE[26]),
        ("Leontief handling", "Agg_Leontief_Linked tries MINVERSE on Agg_I-A_Linked and falls back to precomputed values if Excel returns an error"),
        ("Memo subtotal", "IPTEX000 is visible and linked, but excluded from the C-C balance identity"),
    ]
    for row_idx, row in enumerate(rows, start=1):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)

    format_formula_sheet(ws, header_rows=1, freeze_panes="A2", first_col_width=18, second_col_width=72)


def write_linked_categories(ws, aggregated_count: int) -> None:
    headers = ["Agg_ID", "Agg_Sector_Normalized", "Detailed_Code_Count"]
    for col_idx, value in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=value)

    categories_sheet = qsheet("categories")
    for idx in range(aggregated_count):
        row = idx + 2
        source_row = idx + 2
        ws.cell(row=row, column=1, value=f"={categories_sheet}!A{source_row}")
        ws.cell(
            row=row,
            column=2,
            value=f'=IF(A{row}=26,"{AGGREGATE_LABEL_OVERRIDE[26]}",{categories_sheet}!B{source_row})',
        )
        ws.cell(
            row=row,
            column=3,
            value=f'=COUNTIF({qsheet(MAP_LINKED_SHEET)}!$D$2:$D$474,A{row})',
        )

    format_formula_sheet(ws, header_rows=1, freeze_panes="A2")


def write_linked_map(ws, detail_count: int) -> None:
    headers = [
        "Detail_Order",
        "Detail_Code",
        "Sorting_Sector",
        "Agg_ID",
        "Agg_Sector_Normalized",
        "QC_Code_Check",
        "QC_Sector_From_C-C",
        "Agg_Label_Check",
    ]
    for col_idx, value in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=value)

    sorting_sheet = qsheet("sorting")
    cc_sheet = qsheet("C-C MATRIX")
    categories_linked_sheet = qsheet(CATEGORIES_LINKED_SHEET)
    detail_code_end_letter = get_column_letter(DETAIL_SOURCE_Z_END_COL)
    for idx in range(detail_count):
        row = idx + 2
        source_row = idx + 2
        ws.cell(row=row, column=1, value=f"=ROW()-1")
        ws.cell(row=row, column=2, value=f"={sorting_sheet}!A{source_row}")
        ws.cell(row=row, column=3, value=f"={sorting_sheet}!B{source_row}")
        ws.cell(row=row, column=4, value=f"={sorting_sheet}!C{source_row}")
        ws.cell(
            row=row,
            column=5,
            value=f'=IF(D{row}=26,"{AGGREGATE_LABEL_OVERRIDE[26]}",{sorting_sheet}!D{source_row})',
        )
        ws.cell(
            row=row,
            column=6,
            value=(
                f'=IF(B{row}=INDEX({cc_sheet}!$C$2:${detail_code_end_letter}$2,'
                f"ROW()-1),\"OK\",\"CHECK\")"
            ),
        )
        ws.cell(
            row=row,
            column=7,
            value=f'=INDEX({cc_sheet}!$C$3:${detail_code_end_letter}$3,ROW()-1)',
        )
        ws.cell(
            row=row,
            column=8,
            value=(
                f'=IF(E{row}=INDEX({categories_linked_sheet}!$B$2:$B$96,'
                f'MATCH(D{row},{categories_linked_sheet}!$A$2:$A$96,0)),"OK","CHECK")'
            ),
        )

    format_formula_sheet(ws, header_rows=1, freeze_panes="A2", second_col_width=34, other_col_width=20)


def write_matrix_headers(ws: Worksheet, codes: list[str | int], names: list[str]) -> None:
    for idx, code in enumerate(codes, start=MATRIX_DATA_START_COL):
        ws.cell(row=MATRIX_HEADER_CODE_ROW, column=idx, value=code)
    for idx, name in enumerate(names, start=MATRIX_DATA_START_COL):
        ws.cell(row=MATRIX_HEADER_NAME_ROW, column=idx, value=name)


def write_row_labels(ws: Worksheet, categories_count: int) -> None:
    categories_sheet = qsheet(CATEGORIES_LINKED_SHEET)
    ws["A1"] = "Agg_ID"
    ws["B1"] = "Agg_Sector"
    ws["A2"] = "Agg_ID"
    ws["B2"] = "Agg_Sector"
    for idx in range(categories_count):
        matrix_row = idx + MATRIX_DATA_START_ROW
        source_row = idx + 2
        ws.cell(row=matrix_row, column=1, value=f"={categories_sheet}!A{source_row}")
        ws.cell(row=matrix_row, column=2, value=f"={categories_sheet}!B{source_row}")


def write_row_aggregator(ws, detail, aggregated) -> None:
    data_codes = (
        detail.codes
        + ["INTCON"]
        + detail.final_use_codes
        + ["IPTEX000", "TOTUSE", "GDPMKT"]
    )
    data_names = (
        detail.names
        + ["Intermediate consumption"]
        + detail.final_use_names
        + [
            "Interprovincial exports (memo subtotal)",
            "Total use",
            "Gross domestic product (GDP) at market prices",
        ]
    )
    source_cols = (
        list(range(DETAIL_SOURCE_Z_START_COL, DETAIL_SOURCE_INTCON_COL))
        + [DETAIL_SOURCE_INTCON_COL]
        + list(range(DETAIL_SOURCE_FINAL_USE_START_COL, DETAIL_SOURCE_FINAL_USE_END_COL + 1))
        + [DETAIL_SOURCE_IPTEX_COL, DETAIL_SOURCE_TOTUSE_COL, DETAIL_SOURCE_GDP_COL]
    )

    write_matrix_headers(ws, data_codes, data_names)
    write_row_labels(ws, len(aggregated.agg_ids))

    criteria_range = f"{qsheet(MAP_LINKED_SHEET)}!$D$2:$D$474"
    cc_sheet = qsheet("C-C MATRIX")
    for row in range(MATRIX_DATA_START_ROW, MATRIX_DATA_START_ROW + len(aggregated.agg_ids)):
        for offset, source_col in enumerate(source_cols):
            target_col = MATRIX_DATA_START_COL + offset
            source_letter = get_column_letter(source_col)
            ws.cell(
                row=row,
                column=target_col,
                value=(
                    f"=SUMIF({criteria_range},$A{row},"
                    f"{cc_sheet}!${source_letter}${DETAIL_SOURCE_DATA_START_ROW}:"
                    f"${source_letter}${DETAIL_SOURCE_DATA_END_ROW})"
                ),
            )

    format_formula_sheet(ws, header_rows=2, freeze_panes="C3")


def write_linked_cc_matrix(ws, detail, aggregated) -> None:
    agg_ids = aggregated.agg_ids
    agg_names = aggregated.agg_names
    write_matrix_headers(
        ws,
        agg_ids + ["INTCON"] + detail.final_use_codes + ["IPTEX000", "TOTUSE", "GDPMKT"],
        agg_names
        + ["Intermediate consumption"]
        + detail.final_use_names
        + [
            "Interprovincial exports (memo subtotal)",
            "Total use",
            "Gross domestic product (GDP) at market prices",
        ],
    )
    write_row_labels(ws, len(agg_ids))

    rowagg_sheet = qsheet(ROW_AGG_SHEET)
    criteria_range = f"{qsheet(MAP_LINKED_SHEET)}!$D$2:$D$474"

    agg_z_start_col = MATRIX_DATA_START_COL
    agg_z_end_col = agg_z_start_col + len(agg_ids) - 1
    intcon_col = agg_z_end_col + 1
    final_use_start_col = intcon_col + 1
    iptex_col = final_use_start_col + len(detail.final_use_codes)
    totuse_col = iptex_col + 1
    gdp_col = totuse_col + 1

    rowagg_detail_start_col = MATRIX_DATA_START_COL
    rowagg_detail_end_col = rowagg_detail_start_col + len(detail.codes) - 1
    rowagg_final_use_start_col = rowagg_detail_end_col + 2
    rowagg_iptex_col = rowagg_final_use_start_col + len(detail.final_use_codes)
    rowagg_totuse_col = rowagg_iptex_col + 1
    rowagg_gdp_col = rowagg_totuse_col + 1

    rowagg_detail_range_start = get_column_letter(rowagg_detail_start_col)
    rowagg_detail_range_end = get_column_letter(rowagg_detail_end_col)

    for row in range(MATRIX_DATA_START_ROW, MATRIX_DATA_START_ROW + len(agg_ids)):
        for col in range(agg_z_start_col, agg_z_end_col + 1):
            header_ref = f"{get_column_letter(col)}$1"
            ws.cell(
                row=row,
                column=col,
                value=(
                    f"=SUMIF({criteria_range},{header_ref},"
                    f"{rowagg_sheet}!${rowagg_detail_range_start}{row}:"
                    f"${rowagg_detail_range_end}{row})"
                ),
            )

        agg_range_start = get_column_letter(agg_z_start_col)
        agg_range_end = get_column_letter(agg_z_end_col)
        ws.cell(row=row, column=intcon_col, value=f"=SUM({agg_range_start}{row}:{agg_range_end}{row})")

        for idx in range(len(detail.final_use_codes)):
            target_col = final_use_start_col + idx
            source_col = rowagg_final_use_start_col + idx
            ws.cell(
                row=row,
                column=target_col,
                value=f"={rowagg_sheet}!{get_column_letter(source_col)}{row}",
            )

        ws.cell(row=row, column=iptex_col, value=f"={rowagg_sheet}!{get_column_letter(rowagg_iptex_col)}{row}")
        ws.cell(row=row, column=totuse_col, value=f"={rowagg_sheet}!{get_column_letter(rowagg_totuse_col)}{row}")
        ws.cell(row=row, column=gdp_col, value=f"={rowagg_sheet}!{get_column_letter(rowagg_gdp_col)}{row}")

    format_formula_sheet(ws, header_rows=2, freeze_panes="C3")


def write_linked_a(ws, aggregated_count: int, cc_totuse_col: int) -> None:
    write_matrix_headers(ws, list(range(1, aggregated_count + 1)), [""] * aggregated_count)
    categories_sheet = qsheet(CATEGORIES_LINKED_SHEET)
    for idx in range(aggregated_count):
        header_col = MATRIX_DATA_START_COL + idx
        source_row = idx + 2
        ws.cell(row=MATRIX_HEADER_CODE_ROW, column=header_col, value=f"={categories_sheet}!A{source_row}")
        ws.cell(row=MATRIX_HEADER_NAME_ROW, column=header_col, value=f"={categories_sheet}!B{source_row}")

    write_row_labels(ws, aggregated_count)

    for row_idx in range(aggregated_count):
        matrix_row = MATRIX_DATA_START_ROW + row_idx
        for col_idx in range(aggregated_count):
            matrix_col = MATRIX_DATA_START_COL + col_idx
            cc_ref = f"{qsheet(CC_LINKED_SHEET)}!{get_column_letter(matrix_col)}{matrix_row}"
            denominator_row = MATRIX_DATA_START_ROW + col_idx
            denominator_ref = (
                f"{qsheet(CC_LINKED_SHEET)}!{get_column_letter(cc_totuse_col)}{denominator_row}"
            )
            ws.cell(row=matrix_row, column=matrix_col, value=f"=IFERROR({cc_ref}/{denominator_ref},0)")

    format_formula_sheet(ws, header_rows=2, freeze_panes="C3")


def write_linked_i(ws, aggregated_count: int) -> None:
    categories_sheet = qsheet(CATEGORIES_LINKED_SHEET)
    for idx in range(aggregated_count):
        header_col = MATRIX_DATA_START_COL + idx
        source_row = idx + 2
        ws.cell(row=MATRIX_HEADER_CODE_ROW, column=header_col, value=f"={categories_sheet}!A{source_row}")
        ws.cell(row=MATRIX_HEADER_NAME_ROW, column=header_col, value=f"={categories_sheet}!B{source_row}")

    write_row_labels(ws, aggregated_count)
    for row in range(MATRIX_DATA_START_ROW, MATRIX_DATA_START_ROW + aggregated_count):
        for col in range(MATRIX_DATA_START_COL, MATRIX_DATA_START_COL + aggregated_count):
            ws.cell(
                row=row,
                column=col,
                value=f"=IF($A{row}={get_column_letter(col)}$1,1,0)",
            )

    format_formula_sheet(ws, header_rows=2, freeze_panes="C3")


def write_linked_i_minus_a(ws, aggregated_count: int) -> None:
    categories_sheet = qsheet(CATEGORIES_LINKED_SHEET)
    for idx in range(aggregated_count):
        header_col = MATRIX_DATA_START_COL + idx
        source_row = idx + 2
        ws.cell(row=MATRIX_HEADER_CODE_ROW, column=header_col, value=f"={categories_sheet}!A{source_row}")
        ws.cell(row=MATRIX_HEADER_NAME_ROW, column=header_col, value=f"={categories_sheet}!B{source_row}")

    write_row_labels(ws, aggregated_count)
    for row in range(MATRIX_DATA_START_ROW, MATRIX_DATA_START_ROW + aggregated_count):
        for col in range(MATRIX_DATA_START_COL, MATRIX_DATA_START_COL + aggregated_count):
            coord = f"{get_column_letter(col)}{row}"
            ws.cell(
                row=row,
                column=col,
                value=f"={qsheet(I_LINKED_SHEET)}!{coord}-{qsheet(A_LINKED_SHEET)}!{coord}",
            )

    format_formula_sheet(ws, header_rows=2, freeze_panes="C3")


def write_leontief_fallback(ws, aggregated) -> None:
    write_matrix_headers(ws, aggregated.agg_ids, aggregated.agg_names)
    write_row_labels(ws, len(aggregated.agg_ids))
    for row_idx, row_values in enumerate(aggregated.leontief, start=MATRIX_DATA_START_ROW):
        for col_idx, value in enumerate(row_values, start=MATRIX_DATA_START_COL):
            ws.cell(row=row_idx, column=col_idx, value=float(value))

    format_formula_sheet(ws, header_rows=2, freeze_panes="C3")


def write_leontief_linked(ws, aggregated_count: int) -> None:
    categories_sheet = qsheet(CATEGORIES_LINKED_SHEET)
    for idx in range(aggregated_count):
        header_col = MATRIX_DATA_START_COL + idx
        source_row = idx + 2
        ws.cell(row=MATRIX_HEADER_CODE_ROW, column=header_col, value=f"={categories_sheet}!A{source_row}")
        ws.cell(row=MATRIX_HEADER_NAME_ROW, column=header_col, value=f"={categories_sheet}!B{source_row}")

    write_row_labels(ws, aggregated_count)

    start_col_letter = get_column_letter(MATRIX_DATA_START_COL)
    end_col_letter = get_column_letter(MATRIX_DATA_START_COL + aggregated_count - 1)
    minverse_range = (
        f"{qsheet(I_MINUS_A_LINKED_SHEET)}!"
        f"${start_col_letter}${MATRIX_DATA_START_ROW}:${end_col_letter}${MATRIX_DATA_START_ROW + aggregated_count - 1}"
    )
    fallback_range = (
        f"{qsheet(LEONTIEF_FALLBACK_SHEET)}!"
        f"${start_col_letter}${MATRIX_DATA_START_ROW}:${end_col_letter}${MATRIX_DATA_START_ROW + aggregated_count - 1}"
    )
    uniform_formula = (
        f"=IFERROR(INDEX(MINVERSE({minverse_range}),ROW()-2,COLUMN()-2),"
        f"INDEX({fallback_range},ROW()-2,COLUMN()-2))"
    )

    for row in range(MATRIX_DATA_START_ROW, MATRIX_DATA_START_ROW + aggregated_count):
        for col in range(MATRIX_DATA_START_COL, MATRIX_DATA_START_COL + aggregated_count):
            ws.cell(row=row, column=col, value=uniform_formula)

    format_formula_sheet(ws, header_rows=2, freeze_panes="C3")


def write_balancing_linked(ws, aggregated_count: int, cc_intcon_col: int, cc_totuse_col: int) -> None:
    headers = [
        "Agg_ID",
        "Agg_Sector",
        "Final_Demand_Balanced",
        "Leontief_Output",
        "Total_Output",
        "Balancing_Diff",
    ]
    for col_idx, value in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=value)

    for idx in range(aggregated_count):
        row = idx + 2
        matrix_row = idx + MATRIX_DATA_START_ROW
        categories_row = idx + 2
        ws.cell(row=row, column=1, value=f"={qsheet(CATEGORIES_LINKED_SHEET)}!A{categories_row}")
        ws.cell(row=row, column=2, value=f"={qsheet(CATEGORIES_LINKED_SHEET)}!B{categories_row}")
        ws.cell(
            row=row,
            column=3,
            value=(
                f"={qsheet(CC_LINKED_SHEET)}!{get_column_letter(cc_totuse_col)}{matrix_row}"
                f"-{qsheet(CC_LINKED_SHEET)}!{get_column_letter(cc_intcon_col)}{matrix_row}"
            ),
        )
        leontief_row_range = (
            f"{qsheet(LEONTIEF_LINKED_SHEET)}!$C{matrix_row}:"
            f"${get_column_letter(MATRIX_DATA_START_COL + aggregated_count - 1)}${matrix_row}"
        )
        ws.cell(
            row=row,
            column=4,
            value=f"=SUMPRODUCT({leontief_row_range},$C$2:$C${aggregated_count + 1})",
        )
        ws.cell(
            row=row,
            column=5,
            value=f"={qsheet(CC_LINKED_SHEET)}!{get_column_letter(cc_totuse_col)}{matrix_row}",
        )
        ws.cell(row=row, column=6, value=f"=D{row}-E{row}")

    format_formula_sheet(ws, header_rows=1, freeze_panes="A2")


def write_diagnostics_linked(ws, aggregated_count: int) -> None:
    rows = [
        ("Metric", "Formula"),
        ("Map row count", f"=COUNTA({qsheet(MAP_LINKED_SHEET)}!B2:B474)"),
        ("Aggregate count", f"=COUNTA({qsheet(CATEGORIES_LINKED_SHEET)}!A2:A96)"),
        ("Map QC code mismatches", f'=COUNTIF({qsheet(MAP_LINKED_SHEET)}!F2:F474,"<>OK")'),
        ("Map label mismatches", f'=COUNTIF({qsheet(MAP_LINKED_SHEET)}!H2:H474,"<>OK")'),
        (
            "Max abs balancing diff",
            f"=MAX(MAX({qsheet(BALANCING_LINKED_SHEET)}!F2:F{aggregated_count + 1}),"
            f"-MIN({qsheet(BALANCING_LINKED_SHEET)}!F2:F{aggregated_count + 1}))",
        ),
        (
            "Aggregate 26 normalized",
            f'=IF(INDEX({qsheet(CATEGORIES_LINKED_SHEET)}!B2:B96,MATCH(26,{qsheet(CATEGORIES_LINKED_SHEET)}!A2:A96,0))="{AGGREGATE_LABEL_OVERRIDE[26]}","TRUE","FALSE")',
        ),
    ]
    for row_idx, row in enumerate(rows, start=1):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)

    format_formula_sheet(ws, header_rows=1, freeze_panes="A2", first_col_width=26, second_col_width=70)


def main() -> None:
    detail = load_detailed_system(WORKBOOK_PATH)
    scheme = load_aggregation_scheme(AGGREGATION_PATH, detail.codes, detail.names)
    aggregated = aggregate_system(detail, scheme)
    diagnostics = build_diagnostics(detail, scheme, aggregated)

    workbook = load_workbook(WORKBOOK_PATH, data_only=False)
    aggregation_workbook = load_workbook(AGGREGATION_PATH, data_only=False)

    for sheet_name in aggregation_workbook.sheetnames:
        source_ws = aggregation_workbook[sheet_name]
        target_ws = workbook.create_sheet(sheet_name)
        copy_sheet_contents(source_ws, target_ws)

    write_method_sheet(workbook.create_sheet(METHOD_SHEET))
    write_linked_categories(workbook.create_sheet(CATEGORIES_LINKED_SHEET), len(aggregated.agg_ids))
    write_linked_map(workbook.create_sheet(MAP_LINKED_SHEET), len(detail.codes))
    write_row_aggregator(workbook.create_sheet(ROW_AGG_SHEET), detail, aggregated)
    write_linked_cc_matrix(workbook.create_sheet(CC_LINKED_SHEET), detail, aggregated)

    agg_count = len(aggregated.agg_ids)
    agg_z_end_col = MATRIX_DATA_START_COL + agg_count - 1
    cc_intcon_col = agg_z_end_col + 1
    cc_totuse_col = cc_intcon_col + 1 + len(detail.final_use_codes) + 1

    write_linked_a(workbook.create_sheet(A_LINKED_SHEET), agg_count, cc_totuse_col)
    write_linked_i(workbook.create_sheet(I_LINKED_SHEET), agg_count)
    write_linked_i_minus_a(workbook.create_sheet(I_MINUS_A_LINKED_SHEET), agg_count)
    write_leontief_fallback(workbook.create_sheet(LEONTIEF_FALLBACK_SHEET), aggregated)
    write_leontief_linked(workbook.create_sheet(LEONTIEF_LINKED_SHEET), agg_count)
    write_balancing_linked(workbook.create_sheet(BALANCING_LINKED_SHEET), agg_count, cc_intcon_col, cc_totuse_col)
    write_diagnostics_linked(workbook.create_sheet(DIAGNOSTICS_LINKED_SHEET), agg_count)

    set_calc_mode(workbook)
    workbook.save(OUTPUT_PATH)

    print(f"Saved formula-linked workbook: {OUTPUT_PATH}")
    print(f"Detailed A max diff: {diagnostics.detail_a_max_diff:.6e}")
    print(f"Detailed Leontief max diff: {diagnostics.detail_leontief_max_diff:.6e}")
    print(f"Aggregated balancing max diff: {diagnostics.aggregated_balancing_max_diff:.6e}")
    print(f"Aggregated Leontief max diff: {diagnostics.aggregated_leontief_max_diff:.6e}")


if __name__ == "__main__":
    main()

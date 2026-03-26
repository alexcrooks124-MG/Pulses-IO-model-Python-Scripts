from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet


WORKBOOK_PATH = Path(__file__).with_name("QCIOT.xlsx")
AGGREGATION_PATH = Path(__file__).with_name("QC Aggregation.xlsx")
OUTPUT_PATH = Path(__file__).with_name("QCIOT_aggregated_95.xlsx")

CC_MATRIX_SHEET = "C-C MATRIX"
LEONTIEF_SHEET = "Leontief inverse"
BALANCING_SHEET = "Balancing"
SORTING_SHEET = "sorting"
CATEGORIES_SHEET = "categories"

AGGREGATE_LABEL_OVERRIDE = {26: "Animal feed (incl. imputed feed)"}
EXPECTED_DETAILED_COUNT = 473
EXPECTED_AGGREGATED_COUNT = 95
VALIDATION_TOLERANCE = 1e-6
PROVINCIAL_EXPORT_CODES = {
    "NL",
    "PE",
    "NS",
    "NB",
    "QC",
    "ON",
    "MB",
    "SK",
    "AB",
    "BC",
    "YT",
    "NT",
    "NU",
    "CE",
}


@dataclass(frozen=True)
class AggregationScheme:
    categories: pd.DataFrame
    mapping: pd.DataFrame


@dataclass(frozen=True)
class DetailedSystem:
    codes: list[str]
    names: list[str]
    z: np.ndarray
    intermediate_consumption: np.ndarray
    final_use: np.ndarray
    final_use_codes: list[str]
    final_use_names: list[str]
    iptex: np.ndarray
    total_use: np.ndarray
    gdp: np.ndarray
    a: np.ndarray
    identity: np.ndarray
    i_minus_a: np.ndarray
    leontief: np.ndarray
    balancing_final_demand: np.ndarray


@dataclass(frozen=True)
class AggregatedSystem:
    agg_ids: list[int]
    agg_names: list[str]
    detail_counts: np.ndarray
    z: np.ndarray
    intermediate_consumption: np.ndarray
    final_use: np.ndarray
    iptex: np.ndarray
    total_use: np.ndarray
    gdp: np.ndarray
    balanced_final_demand: np.ndarray
    a: np.ndarray
    identity: np.ndarray
    i_minus_a: np.ndarray
    leontief: np.ndarray


@dataclass(frozen=True)
class Diagnostics:
    crosswalk_detailed_count: int
    crosswalk_aggregated_count: int
    crosswalk_missing_codes: int
    crosswalk_extra_codes: int
    crosswalk_duplicate_codes: int
    detail_a_max_diff: float
    detail_identity_max_diff: float
    detail_i_minus_a_max_diff: float
    detail_leontief_max_diff: float
    detail_balancing_max_diff: float
    detail_cc_balance_max_diff: float
    detail_iptex_max_diff: float
    aggregated_balancing_max_diff: float
    aggregated_leontief_max_diff: float
    aggregated_cc_balance_max_diff: float
    aggregated_iptex_max_diff: float
    total_output_diff: float
    total_gdp_diff: float
    total_final_demand_diff: float
    aggregate_26_label_ok: bool


def require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def as_str_list(values: pd.Series) -> list[str]:
    return values.fillna("").astype(str).str.strip().tolist()


def as_numeric_array(frame: pd.DataFrame | pd.Series) -> np.ndarray:
    if isinstance(frame, pd.Series):
        values = pd.to_numeric(frame, errors="coerce").to_numpy(dtype=float)
    else:
        values = frame.apply(pd.to_numeric, errors="coerce").to_numpy(dtype=float)
    if np.isnan(values).any():
        raise ValueError("Encountered non-numeric values in a numeric block.")
    return values


def build_matrix_labels(codes: list[str | int], names: list[str]) -> list[str]:
    labels: list[str] = []
    for code, name in zip(codes, names, strict=True):
        code_text = str(code).strip()
        name_text = str(name).strip()
        if code_text and name_text:
            labels.append(f"{code_text} | {name_text}")
        elif name_text:
            labels.append(name_text)
        else:
            labels.append(code_text)
    return labels


def extract_named_square_block(
    raw: pd.DataFrame,
    label: str,
    expected_codes: list[str],
) -> np.ndarray:
    marker_rows = raw.index[raw.iloc[:, 0].astype(str).str.strip().eq(label)]
    require(not marker_rows.empty, f"Could not find '{label}' in '{LEONTIEF_SHEET}'.")

    marker_row = int(marker_rows[0])
    size = len(expected_codes)
    header_codes = as_str_list(raw.iloc[marker_row + 1, 2 : 2 + size])
    require(
        header_codes == expected_codes,
        f"Column codes for '{label}' do not align with the detailed QC codes.",
    )

    start_row = marker_row + 3
    end_row = start_row + size
    block = raw.iloc[start_row:end_row, : 2 + size].copy()
    row_codes = as_str_list(block.iloc[:, 0])
    require(
        row_codes == expected_codes,
        f"Row codes for '{label}' do not align with the detailed QC codes.",
    )
    return as_numeric_array(block.iloc[:, 2:])


def load_aggregation_scheme(path: Path, detailed_codes: list[str], detailed_names: list[str]) -> AggregationScheme:
    sorting = pd.read_excel(path, sheet_name=SORTING_SHEET)[
        ["code", "sector", "new_agg_id", "new_agg_sector"]
    ].copy()
    categories = pd.read_excel(path, sheet_name=CATEGORIES_SHEET)[
        ["agg_ID", "New_sector"]
    ].copy()

    sorting.columns = ["Detail_Code", "Detail_Sector", "Agg_ID", "Agg_Sector"]
    categories.columns = ["Agg_ID", "Agg_Sector"]

    sorting["Detail_Code"] = sorting["Detail_Code"].fillna("").astype(str).str.strip()
    sorting["Detail_Sector"] = sorting["Detail_Sector"].fillna("").astype(str).str.strip()
    sorting["Agg_ID"] = pd.to_numeric(sorting["Agg_ID"], errors="raise").astype(int)
    sorting["Agg_Sector"] = sorting["Agg_Sector"].fillna("").astype(str).str.strip()

    categories["Agg_ID"] = pd.to_numeric(categories["Agg_ID"], errors="raise").astype(int)
    categories["Agg_Sector"] = categories["Agg_Sector"].fillna("").astype(str).str.strip()

    for agg_id, agg_label in AGGREGATE_LABEL_OVERRIDE.items():
        sorting.loc[sorting["Agg_ID"] == agg_id, "Agg_Sector"] = agg_label
        categories.loc[categories["Agg_ID"] == agg_id, "Agg_Sector"] = agg_label

    require(
        not sorting["Detail_Code"].duplicated().any(),
        "Duplicate detailed codes found in the aggregation sorting sheet.",
    )
    require(
        not categories["Agg_ID"].duplicated().any(),
        "Duplicate aggregate IDs found in the aggregation categories sheet.",
    )
    require(
        sorting["Agg_ID"].nunique() == EXPECTED_AGGREGATED_COUNT,
        f"Expected {EXPECTED_AGGREGATED_COUNT} aggregate IDs in sorting, "
        f"found {sorting['Agg_ID'].nunique()}.",
    )
    require(
        categories["Agg_ID"].nunique() == EXPECTED_AGGREGATED_COUNT,
        f"Expected {EXPECTED_AGGREGATED_COUNT} aggregate IDs in categories, "
        f"found {categories['Agg_ID'].nunique()}.",
    )

    label_alignment = (
        sorting[["Agg_ID", "Agg_Sector"]]
        .drop_duplicates()
        .merge(categories, on="Agg_ID", how="outer", suffixes=("_sorting", "_categories"))
    )
    mismatched_labels = label_alignment[
        label_alignment["Agg_Sector_sorting"].fillna("")
        != label_alignment["Agg_Sector_categories"].fillna("")
    ]
    require(
        mismatched_labels.empty,
        "Aggregation sheet labels are inconsistent after applying overrides.",
    )

    detailed_lookup = pd.DataFrame(
        {"Detail_Code": detailed_codes, "QC_Detail_Sector": detailed_names}
    )
    mapping = sorting.merge(detailed_lookup, on="Detail_Code", how="right")
    require(
        not mapping["Agg_ID"].isna().any(),
        "At least one detailed QC code is missing from the aggregation scheme.",
    )

    extra_codes = sorted(set(sorting["Detail_Code"]) - set(detailed_codes))
    require(
        not extra_codes,
        "The aggregation scheme contains codes not present in the QC C-C matrix.",
    )
    require(
        len(mapping) == EXPECTED_DETAILED_COUNT,
        f"Expected {EXPECTED_DETAILED_COUNT} mapped detailed rows, found {len(mapping)}.",
    )

    aligned_mapping = (
        mapping.set_index("Detail_Code")
        .loc[detailed_codes]
        .reset_index()
        .rename(columns={"QC_Detail_Sector": "QC_Detail_Sector_Source"})
    )
    aligned_mapping["Agg_ID"] = aligned_mapping["Agg_ID"].astype(int)

    categories = categories.sort_values("Agg_ID").reset_index(drop=True)
    return AggregationScheme(categories=categories, mapping=aligned_mapping)


def load_detailed_system(path: Path) -> DetailedSystem:
    cc_raw = pd.read_excel(path, sheet_name=CC_MATRIX_SHEET, header=None)

    codes = as_str_list(cc_raw.iloc[1, 2:475])
    names = as_str_list(cc_raw.iloc[2, 2:475])
    require(
        len(codes) == EXPECTED_DETAILED_COUNT,
        f"Expected {EXPECTED_DETAILED_COUNT} detailed QC codes, found {len(codes)}.",
    )

    data_start = 4
    data_end = data_start + len(codes)
    z = as_numeric_array(cc_raw.iloc[data_start:data_end, 2:475])
    intermediate_consumption = as_numeric_array(cc_raw.iloc[data_start:data_end, 475])
    final_use = as_numeric_array(cc_raw.iloc[data_start:data_end, 476:781])
    final_use_codes = as_str_list(cc_raw.iloc[3, 476:781])
    final_use_names = as_str_list(cc_raw.iloc[2, 476:781])
    iptex = as_numeric_array(cc_raw.iloc[data_start:data_end, 781])
    total_use = as_numeric_array(cc_raw.iloc[data_start:data_end, 782])
    gdp = as_numeric_array(cc_raw.iloc[data_start:data_end, 783])

    require(
        np.max(np.abs(z.sum(axis=1) - intermediate_consumption)) <= VALIDATION_TOLERANCE,
        "Detailed intermediate consumption column does not match row sums of Z.",
    )
    require(
        np.max(np.abs(total_use - (intermediate_consumption + final_use.sum(axis=1))))
        <= VALIDATION_TOLERANCE,
        "Detailed C-C matrix does not balance when IPTEX000 is treated as a memo subtotal.",
    )

    province_mask = np.array([code in PROVINCIAL_EXPORT_CODES for code in final_use_codes], dtype=bool)
    require(
        province_mask.sum() == len(PROVINCIAL_EXPORT_CODES),
        "Could not identify the full set of province/territory export columns in the QC C-C matrix.",
    )
    require(
        np.max(np.abs(iptex - final_use[:, province_mask].sum(axis=1))) <= VALIDATION_TOLERANCE,
        "Detailed IPTEX000 column does not match the summed province/territory export columns.",
    )

    leontief_raw = pd.read_excel(path, sheet_name=LEONTIEF_SHEET, header=None)
    a = as_numeric_array(leontief_raw.iloc[2 : 2 + len(codes), 2 : 2 + len(codes)])
    top_codes = as_str_list(leontief_raw.iloc[0, 2 : 2 + len(codes)])
    require(top_codes == codes, "Top Leontief block codes do not align with detailed QC codes.")

    identity = extract_named_square_block(leontief_raw, "Identity", codes)
    i_minus_a = extract_named_square_block(leontief_raw, "I-A", codes)
    leontief = extract_named_square_block(leontief_raw, "I-A inverse", codes)

    balancing_raw = pd.read_excel(path, sheet_name=BALANCING_SHEET, header=None)
    balancing_codes = as_str_list(balancing_raw.iloc[2 : 2 + len(codes), 0])
    require(
        balancing_codes == codes,
        "Balancing sheet codes do not align with detailed QC codes.",
    )
    balancing_final_demand = as_numeric_array(balancing_raw.iloc[2 : 2 + len(codes), 2])

    return DetailedSystem(
        codes=codes,
        names=names,
        z=z,
        intermediate_consumption=intermediate_consumption,
        final_use=final_use,
        final_use_codes=final_use_codes,
        final_use_names=final_use_names,
        iptex=iptex,
        total_use=total_use,
        gdp=gdp,
        a=a,
        identity=identity,
        i_minus_a=i_minus_a,
        leontief=leontief,
        balancing_final_demand=balancing_final_demand,
    )


def aggregate_system(detail: DetailedSystem, scheme: AggregationScheme) -> AggregatedSystem:
    agg_ids = scheme.categories["Agg_ID"].tolist()
    agg_names = scheme.categories["Agg_Sector"].tolist()
    code_counts = (
        scheme.mapping.groupby("Agg_ID").size().reindex(agg_ids, fill_value=0).to_numpy(dtype=int)
    )

    position_by_id = {agg_id: index for index, agg_id in enumerate(agg_ids)}
    indicator = np.zeros((len(detail.codes), len(agg_ids)), dtype=float)
    for row_index, agg_id in enumerate(scheme.mapping["Agg_ID"].astype(int).tolist()):
        indicator[row_index, position_by_id[agg_id]] = 1.0

    z = indicator.T @ detail.z @ indicator
    final_use = indicator.T @ detail.final_use
    iptex = indicator.T @ detail.iptex
    total_use = indicator.T @ detail.total_use
    gdp = indicator.T @ detail.gdp
    intermediate_consumption = z.sum(axis=1)
    balanced_final_demand = total_use - intermediate_consumption
    a = np.divide(
        z,
        total_use[np.newaxis, :],
        out=np.zeros_like(z),
        where=total_use[np.newaxis, :] != 0,
    )
    identity = np.eye(len(agg_ids))
    i_minus_a = identity - a
    leontief = np.linalg.inv(i_minus_a)

    return AggregatedSystem(
        agg_ids=agg_ids,
        agg_names=agg_names,
        detail_counts=code_counts,
        z=z,
        intermediate_consumption=intermediate_consumption,
        final_use=final_use,
        iptex=iptex,
        total_use=total_use,
        gdp=gdp,
        balanced_final_demand=balanced_final_demand,
        a=a,
        identity=identity,
        i_minus_a=i_minus_a,
        leontief=leontief,
    )


def build_diagnostics(
    detail: DetailedSystem,
    scheme: AggregationScheme,
    aggregated: AggregatedSystem,
) -> Diagnostics:
    detail_a_from_cc = np.divide(
        detail.z,
        detail.total_use[np.newaxis, :],
        out=np.zeros_like(detail.z),
        where=detail.total_use[np.newaxis, :] != 0,
    )
    detail_balancing_from_cc = detail.total_use - detail.z.sum(axis=1)
    detailed_province_mask = np.array(
        [code in PROVINCIAL_EXPORT_CODES for code in detail.final_use_codes],
        dtype=bool,
    )
    grouped_detail_balancing = (
        scheme.mapping.assign(Balanced_Final_Demand=detail.balancing_final_demand)
        .groupby("Agg_ID")["Balanced_Final_Demand"]
        .sum()
        .reindex(aggregated.agg_ids)
        .to_numpy(dtype=float)
    )

    return Diagnostics(
        crosswalk_detailed_count=len(scheme.mapping),
        crosswalk_aggregated_count=scheme.categories["Agg_ID"].nunique(),
        crosswalk_missing_codes=int((scheme.mapping["Agg_ID"].isna()).sum()),
        crosswalk_extra_codes=len(set(scheme.mapping["Detail_Code"]) - set(detail.codes)),
        crosswalk_duplicate_codes=int(scheme.mapping["Detail_Code"].duplicated().sum()),
        detail_a_max_diff=float(np.max(np.abs(detail_a_from_cc - detail.a))),
        detail_identity_max_diff=float(np.max(np.abs(detail.identity - np.eye(len(detail.codes))))),
        detail_i_minus_a_max_diff=float(
            np.max(np.abs((np.eye(len(detail.codes)) - detail.a) - detail.i_minus_a))
        ),
        detail_leontief_max_diff=float(
            np.max(np.abs(np.linalg.inv(detail.i_minus_a) - detail.leontief))
        ),
        detail_balancing_max_diff=float(
            np.max(np.abs(detail_balancing_from_cc - detail.balancing_final_demand))
        ),
        detail_cc_balance_max_diff=float(
            np.max(
                np.abs(
                    detail.total_use
                    - (detail.intermediate_consumption + detail.final_use.sum(axis=1))
                )
            )
        ),
        detail_iptex_max_diff=float(
            np.max(
                np.abs(detail.iptex - detail.final_use[:, detailed_province_mask].sum(axis=1))
            )
        ),
        aggregated_balancing_max_diff=float(
            np.max(
                np.abs(
                    aggregated.total_use
                    - (aggregated.intermediate_consumption + aggregated.balanced_final_demand)
                )
            )
        ),
        aggregated_leontief_max_diff=float(
            np.max(
                np.abs(
                    aggregated.leontief @ aggregated.balanced_final_demand - aggregated.total_use
                )
            )
        ),
        aggregated_cc_balance_max_diff=float(
            np.max(
                np.abs(
                    aggregated.total_use
                    - (aggregated.intermediate_consumption + aggregated.final_use.sum(axis=1))
                )
            )
        ),
        aggregated_iptex_max_diff=float(
            np.max(
                np.abs(
                    aggregated.iptex
                    - aggregated.final_use[:, detailed_province_mask].sum(axis=1)
                )
            )
        ),
        total_output_diff=float(abs(detail.total_use.sum() - aggregated.total_use.sum())),
        total_gdp_diff=float(abs(detail.gdp.sum() - aggregated.gdp.sum())),
        total_final_demand_diff=float(
            abs(detail.balancing_final_demand.sum() - aggregated.balanced_final_demand.sum())
        ),
        aggregate_26_label_ok=bool(
            scheme.categories.loc[scheme.categories["Agg_ID"] == 26, "Agg_Sector"]
            .eq(AGGREGATE_LABEL_OVERRIDE[26])
            .all()
        )
        and bool(
            scheme.mapping.loc[scheme.mapping["Agg_ID"] == 26, "Agg_Sector"]
            .eq(AGGREGATE_LABEL_OVERRIDE[26])
            .all()
        )
        and float(np.max(np.abs(grouped_detail_balancing - aggregated.balanced_final_demand)))
        <= VALIDATION_TOLERANCE,
    )


def matrix_dataframe(
    row_ids: list[int],
    row_names: list[str],
    column_labels: list[str],
    values: np.ndarray,
) -> pd.DataFrame:
    df = pd.DataFrame(values, columns=column_labels)
    df.insert(0, "Agg_Sector", row_names)
    df.insert(0, "Agg_ID", row_ids)
    return df


def build_workbook_tables(
    detail: DetailedSystem,
    scheme: AggregationScheme,
    aggregated: AggregatedSystem,
    diagnostics: Diagnostics,
) -> dict[str, pd.DataFrame]:
    agg_column_labels = build_matrix_labels(aggregated.agg_ids, aggregated.agg_names)
    final_use_labels = build_matrix_labels(detail.final_use_codes, detail.final_use_names)

    categories_df = pd.DataFrame(
        {
            "Agg_ID": aggregated.agg_ids,
            "Agg_Sector": aggregated.agg_names,
            "Detailed_Code_Count": aggregated.detail_counts,
            "Total_Output": aggregated.total_use,
            "Balanced_Final_Demand": aggregated.balanced_final_demand,
        }
    )

    aggregation_map_df = (
        scheme.mapping[["Detail_Code", "Detail_Sector", "Agg_ID", "Agg_Sector"]]
        .sort_values(["Agg_ID", "Detail_Code"])
        .reset_index(drop=True)
    )

    agg_cc_values = np.column_stack(
        [
            aggregated.z,
            aggregated.intermediate_consumption,
            aggregated.final_use,
            aggregated.iptex,
            aggregated.total_use,
            aggregated.gdp,
        ]
    )
    agg_cc_columns = (
        agg_column_labels
        + ["INTCON | Intermediate consumption"]
        + final_use_labels
        + ["IPTEX000 | Interprovincial exports (memo subtotal)"]
        + ["TOTUSE | Total use", "GDPMKT | Gross domestic product (GDP) at market prices"]
    )

    leontief_output = aggregated.leontief @ aggregated.balanced_final_demand
    balancing_df = pd.DataFrame(
        {
            "Agg_ID": aggregated.agg_ids,
            "Agg_Sector": aggregated.agg_names,
            "Final_Demand_Balanced": aggregated.balanced_final_demand,
            "Leontief_Output": leontief_output,
            "Total_Output": aggregated.total_use,
            "Balancing_Diff": leontief_output - aggregated.total_use,
        }
    )

    method_df = pd.DataFrame(
        {
            "Item": [
                "Source workbook",
                "Aggregation workbook",
                "Output workbook",
                "Detailed QC codes",
                "Aggregated sectors",
                "Aggregation order",
                "Aggregate 26 label",
                "Balanced final demand definition",
                "Memo subtotal handling",
                "Aggregation formulas",
            ],
            "Value": [
                str(WORKBOOK_PATH.name),
                str(AGGREGATION_PATH.name),
                str(OUTPUT_PATH.name),
                len(detail.codes),
                len(aggregated.agg_ids),
                "categories.agg_ID ascending",
                AGGREGATE_LABEL_OVERRIDE[26],
                "y_agg = x_agg - Z_agg * 1",
                "IPTEX000 retained for visibility and excluded from balance identity",
                "Z_agg = G' Z G; F_agg = G' F; L_agg = inv(I - A_agg)",
            ],
        }
    )

    diagnostics_df = pd.DataFrame(
        {
            "Metric": [
                "Crosswalk detailed rows",
                "Crosswalk aggregate IDs",
                "Crosswalk missing detailed codes",
                "Crosswalk extra detailed codes",
                "Crosswalk duplicate detailed codes",
                "Detailed A max diff",
                "Detailed Identity max diff",
                "Detailed I-A max diff",
                "Detailed Leontief max diff",
                "Detailed balancing max diff",
                "Detailed C-C balance max diff",
                "Detailed IPTEX subtotal max diff",
                "Aggregated balancing max diff",
                "Aggregated Leontief max diff",
                "Aggregated C-C balance max diff",
                "Aggregated IPTEX subtotal max diff",
                "Total output conservation diff",
                "GDP conservation diff",
                "Balanced final demand conservation diff",
                "Aggregate 26 label normalized",
            ],
            "Value": [
                diagnostics.crosswalk_detailed_count,
                diagnostics.crosswalk_aggregated_count,
                diagnostics.crosswalk_missing_codes,
                diagnostics.crosswalk_extra_codes,
                diagnostics.crosswalk_duplicate_codes,
                diagnostics.detail_a_max_diff,
                diagnostics.detail_identity_max_diff,
                diagnostics.detail_i_minus_a_max_diff,
                diagnostics.detail_leontief_max_diff,
                diagnostics.detail_balancing_max_diff,
                diagnostics.detail_cc_balance_max_diff,
                diagnostics.detail_iptex_max_diff,
                diagnostics.aggregated_balancing_max_diff,
                diagnostics.aggregated_leontief_max_diff,
                diagnostics.aggregated_cc_balance_max_diff,
                diagnostics.aggregated_iptex_max_diff,
                diagnostics.total_output_diff,
                diagnostics.total_gdp_diff,
                diagnostics.total_final_demand_diff,
                diagnostics.aggregate_26_label_ok,
            ],
        }
    )

    totals_df = pd.DataFrame(
        {
            "Metric": ["Total output", "GDP at market prices", "Balanced final demand"],
            "Detailed_QC": [
                detail.total_use.sum(),
                detail.gdp.sum(),
                detail.balancing_final_demand.sum(),
            ],
            "Aggregated_95": [
                aggregated.total_use.sum(),
                aggregated.gdp.sum(),
                aggregated.balanced_final_demand.sum(),
            ],
            "Difference": [
                diagnostics.total_output_diff,
                diagnostics.total_gdp_diff,
                diagnostics.total_final_demand_diff,
            ],
        }
    )

    notes_df = pd.DataFrame(
        {
            "Note": [
                "Province and territory export columns are preserved in Agg_C-C_Matrix.",
                "IPTEX000 is written as a visible memo subtotal column after the province columns.",
                "Agg_C-C_Matrix balances when IPTEX000 is excluded from the row-sum identity.",
                "Agg_Balancing uses the balanced demand vector y_agg, not the memo subtotal column.",
            ]
        }
    )

    return {
        "Method": method_df,
        "Aggregation_Map": aggregation_map_df,
        "Categories": categories_df,
        "Agg_C-C_Matrix": matrix_dataframe(
            aggregated.agg_ids,
            aggregated.agg_names,
            agg_cc_columns,
            agg_cc_values,
        ),
        "Agg_A": matrix_dataframe(
            aggregated.agg_ids,
            aggregated.agg_names,
            agg_column_labels,
            aggregated.a,
        ),
        "Agg_I": matrix_dataframe(
            aggregated.agg_ids,
            aggregated.agg_names,
            agg_column_labels,
            aggregated.identity,
        ),
        "Agg_I-A": matrix_dataframe(
            aggregated.agg_ids,
            aggregated.agg_names,
            agg_column_labels,
            aggregated.i_minus_a,
        ),
        "Agg_Leontief": matrix_dataframe(
            aggregated.agg_ids,
            aggregated.agg_names,
            agg_column_labels,
            aggregated.leontief,
        ),
        "Agg_Balancing": balancing_df,
        "Diagnostics": diagnostics_df,
        "Diagnostics_Totals": totals_df,
        "Diagnostics_Notes": notes_df,
    }


def format_worksheet(ws: Worksheet, numeric_format: str | None = None, freeze_panes: str | None = None) -> None:
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    header_font = Font(bold=True)

    if freeze_panes:
        ws.freeze_panes = freeze_panes

    if ws.max_row >= 1:
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    ws.auto_filter.ref = ws.dimensions

    if ws.max_column >= 1:
        ws.column_dimensions["A"].width = 14
    if ws.max_column >= 2:
        ws.column_dimensions["B"].width = 42
    for column_index in range(3, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(column_index)].width = 16

    if numeric_format:
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=3, max_col=ws.max_column):
            for cell in row:
                if isinstance(cell.value, (int, float, np.integer, np.floating)):
                    cell.number_format = numeric_format


def write_workbook(tables: dict[str, pd.DataFrame], output_path: Path) -> None:
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        tables["Method"].to_excel(writer, sheet_name="Method", index=False)
        tables["Aggregation_Map"].to_excel(writer, sheet_name="Aggregation_Map", index=False)
        tables["Categories"].to_excel(writer, sheet_name="Categories", index=False)
        tables["Agg_C-C_Matrix"].to_excel(writer, sheet_name="Agg_C-C_Matrix", index=False)
        tables["Agg_A"].to_excel(writer, sheet_name="Agg_A", index=False)
        tables["Agg_I"].to_excel(writer, sheet_name="Agg_I", index=False)
        tables["Agg_I-A"].to_excel(writer, sheet_name="Agg_I-A", index=False)
        tables["Agg_Leontief"].to_excel(writer, sheet_name="Agg_Leontief", index=False)
        tables["Agg_Balancing"].to_excel(writer, sheet_name="Agg_Balancing", index=False)

        tables["Diagnostics"].to_excel(writer, sheet_name="Diagnostics", index=False, startrow=0)
        tables["Diagnostics_Totals"].to_excel(writer, sheet_name="Diagnostics", index=False, startrow=24)
        tables["Diagnostics_Notes"].to_excel(writer, sheet_name="Diagnostics", index=False, startrow=30)

        workbook = writer.book
        format_worksheet(workbook["Method"], freeze_panes="A2")
        format_worksheet(workbook["Aggregation_Map"], freeze_panes="A2")
        format_worksheet(workbook["Categories"], numeric_format="#,##0.00", freeze_panes="A2")
        format_worksheet(workbook["Agg_C-C_Matrix"], numeric_format="#,##0.00", freeze_panes="C2")
        format_worksheet(workbook["Agg_A"], numeric_format="0.000000000000", freeze_panes="C2")
        format_worksheet(workbook["Agg_I"], numeric_format="0.000000000000", freeze_panes="C2")
        format_worksheet(workbook["Agg_I-A"], numeric_format="0.000000000000", freeze_panes="C2")
        format_worksheet(workbook["Agg_Leontief"], numeric_format="0.000000000000", freeze_panes="C2")
        format_worksheet(workbook["Agg_Balancing"], numeric_format="#,##0.000000", freeze_panes="A2")
        format_worksheet(workbook["Diagnostics"], numeric_format="#,##0.000000", freeze_panes="A2")


def main() -> None:
    detail = load_detailed_system(WORKBOOK_PATH)
    scheme = load_aggregation_scheme(AGGREGATION_PATH, detail.codes, detail.names)
    aggregated = aggregate_system(detail, scheme)
    diagnostics = build_diagnostics(detail, scheme, aggregated)

    require(
        diagnostics.crosswalk_detailed_count == EXPECTED_DETAILED_COUNT,
        "Crosswalk row count validation failed.",
    )
    require(
        diagnostics.crosswalk_aggregated_count == EXPECTED_AGGREGATED_COUNT,
        "Aggregate count validation failed.",
    )
    require(
        diagnostics.detail_a_max_diff <= VALIDATION_TOLERANCE,
        "Detailed A reproducibility check failed.",
    )
    require(
        diagnostics.detail_identity_max_diff <= VALIDATION_TOLERANCE,
        "Detailed identity reproducibility check failed.",
    )
    require(
        diagnostics.detail_i_minus_a_max_diff <= VALIDATION_TOLERANCE,
        "Detailed I-A reproducibility check failed.",
    )
    require(
        diagnostics.detail_leontief_max_diff <= VALIDATION_TOLERANCE,
        "Detailed Leontief reproducibility check failed.",
    )
    require(
        diagnostics.detail_balancing_max_diff <= VALIDATION_TOLERANCE,
        "Detailed balancing reproducibility check failed.",
    )
    require(
        diagnostics.detail_cc_balance_max_diff <= VALIDATION_TOLERANCE,
        "Detailed C-C balance check failed.",
    )
    require(
        diagnostics.detail_iptex_max_diff <= VALIDATION_TOLERANCE,
        "Detailed IPTEX subtotal check failed.",
    )
    require(
        diagnostics.aggregated_balancing_max_diff <= VALIDATION_TOLERANCE,
        "Aggregated balance identity check failed.",
    )
    require(
        diagnostics.aggregated_leontief_max_diff <= VALIDATION_TOLERANCE,
        "Aggregated Leontief reconstruction check failed.",
    )
    require(
        diagnostics.aggregated_cc_balance_max_diff <= VALIDATION_TOLERANCE,
        "Aggregated C-C balance check failed.",
    )
    require(
        diagnostics.aggregated_iptex_max_diff <= VALIDATION_TOLERANCE,
        "Aggregated IPTEX subtotal check failed.",
    )
    require(
        diagnostics.total_output_diff <= VALIDATION_TOLERANCE,
        "Total output conservation check failed.",
    )
    require(
        diagnostics.total_gdp_diff <= VALIDATION_TOLERANCE,
        "GDP conservation check failed.",
    )
    require(
        diagnostics.total_final_demand_diff <= VALIDATION_TOLERANCE,
        "Balanced final demand conservation check failed.",
    )
    require(
        diagnostics.aggregate_26_label_ok,
        "Aggregate ID 26 label normalization check failed.",
    )

    tables = build_workbook_tables(detail, scheme, aggregated, diagnostics)
    write_workbook(tables, OUTPUT_PATH)

    print(f"QC detailed codes: {len(detail.codes)}")
    print(f"QC aggregated sectors: {len(aggregated.agg_ids)}")
    print(f"Saved workbook: {OUTPUT_PATH}")
    print(f"Detailed A max diff: {diagnostics.detail_a_max_diff:.6e}")
    print(f"Detailed Leontief max diff: {diagnostics.detail_leontief_max_diff:.6e}")
    print(f"Aggregated balance max diff: {diagnostics.aggregated_balancing_max_diff:.6e}")
    print(f"Aggregated Leontief max diff: {diagnostics.aggregated_leontief_max_diff:.6e}")
    print(f"Aggregated IPTEX max diff: {diagnostics.aggregated_iptex_max_diff:.6e}")


if __name__ == "__main__":
    main()

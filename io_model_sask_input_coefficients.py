from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd


WORKBOOK_PATH = Path(__file__).with_name("Sask IO.xlsx")
SHEET_HINT = "Leontief inverse"
CC_MATRIX_SHEET = "C-C MATRIX"
TARGET_CODE = "MPG111A11"
TARGET_NAME = ""
PAIR_INPUT_CODE = ""
PAIR_INPUT_NAME = ""
PRINT_TOP_N = 10

EXPECTED_SECTOR_COUNT = 473


@dataclass(frozen=True)
class AMatrixData:
    a: np.ndarray
    sector_codes: list[str]
    sector_names: list[str]


def resolve_sheet_name(workbook: Path, preferred_name: str) -> str:
    xl = pd.ExcelFile(workbook)
    if preferred_name in xl.sheet_names:
        return preferred_name

    def normalize(name: str) -> str:
        return "".join(ch for ch in name.lower() if ch.isalnum())

    preferred_norm = normalize(preferred_name)
    for candidate in xl.sheet_names:
        if normalize(candidate) == preferred_norm:
            return candidate

    candidates = [
        name
        for name in xl.sheet_names
        if "leont" in name.lower() and "inverse" in name.lower()
    ]
    if candidates:
        return candidates[0]

    raise ValueError(
        f"Could not find sheet '{preferred_name}'. Available sheets: {xl.sheet_names}"
    )


def sanitize_text(value: str) -> str:
    return str(value).strip()


def as_numeric_array(frame: pd.DataFrame) -> np.ndarray:
    values = frame.apply(pd.to_numeric, errors="coerce").to_numpy(dtype=float)
    if np.isnan(values).any():
        raise ValueError("Found non-numeric values in the A matrix block.")
    return values


def load_a_matrix(workbook: Path, sheet_name: str) -> AMatrixData:
    raw = pd.read_excel(workbook, sheet_name=sheet_name, header=None)

    sector_codes = [
        sanitize_text(value) for value in raw.iloc[0, 2:].dropna().astype(str).tolist()
    ]
    sector_names = [
        sanitize_text(value)
        for value in raw.iloc[1, 2 : 2 + len(sector_codes)].fillna("").astype(str).tolist()
    ]

    if len(sector_codes) != EXPECTED_SECTOR_COUNT:
        raise ValueError(
            f"Expected {EXPECTED_SECTOR_COUNT} sectors in the A matrix header, "
            f"found {len(sector_codes)}."
        )

    row_codes = [
        sanitize_text(value)
        for value in raw.iloc[2 : 2 + len(sector_codes), 0].fillna("").astype(str).tolist()
    ]
    row_names = [
        sanitize_text(value)
        for value in raw.iloc[2 : 2 + len(sector_codes), 1].fillna("").astype(str).tolist()
    ]

    if row_codes != sector_codes:
        raise ValueError(
            "Row and column sector codes do not align in the A matrix block. "
            "Check the workbook layout."
        )
    if row_names != sector_names:
        raise ValueError(
            "Row and column sector names do not align in the A matrix block. "
            "Check the workbook layout."
        )

    a = as_numeric_array(raw.iloc[2 : 2 + len(sector_codes), 2 : 2 + len(sector_codes)])
    return AMatrixData(a=a, sector_codes=sector_codes, sector_names=sector_names)


def validate_against_cc_order(
    workbook: Path,
    sector_codes: list[str],
    sector_names: list[str],
) -> None:
    raw = pd.read_excel(workbook, sheet_name=CC_MATRIX_SHEET, header=None)

    cc_codes = [
        sanitize_text(value)
        for value in raw.iloc[1, 2 : 2 + len(sector_codes)].fillna("").astype(str).tolist()
    ]
    cc_names = [
        sanitize_text(value)
        for value in raw.iloc[2, 2 : 2 + len(sector_codes)].fillna("").astype(str).tolist()
    ]

    if cc_codes != sector_codes:
        raise ValueError(
            "Detailed sector codes in 'C-C MATRIX' do not match the A matrix order."
        )
    if cc_names != sector_names:
        raise ValueError(
            "Detailed sector names in 'C-C MATRIX' do not match the A matrix order."
        )


def find_sector_index(
    sector_codes: list[str],
    sector_names: list[str],
    *,
    selector_code: str,
    selector_name: str,
    selector_label: str,
) -> int:
    code_query = sanitize_text(selector_code)
    name_query = sanitize_text(selector_name)

    if code_query:
        matches = [
            idx
            for idx, code in enumerate(sector_codes)
            if sanitize_text(code).lower() == code_query.lower()
        ]
        if len(matches) == 1:
            return matches[0]
        if len(matches) > 1:
            raise ValueError(
                f"{selector_label} code '{code_query}' matched multiple sectors."
            )
        raise ValueError(f"{selector_label} code '{code_query}' was not found.")

    if not name_query:
        raise ValueError(
            f"Provide either a {selector_label.lower()} code or {selector_label.lower()} name."
        )

    exact_matches = [
        idx
        for idx, name in enumerate(sector_names)
        if sanitize_text(name).lower() == name_query.lower()
    ]
    if len(exact_matches) == 1:
        return exact_matches[0]
    if len(exact_matches) > 1:
        raise ValueError(
            f"{selector_label} name '{name_query}' matched multiple sectors exactly."
        )

    partial_matches = [
        idx
        for idx, name in enumerate(sector_names)
        if name_query.lower() in sanitize_text(name).lower()
    ]
    if len(partial_matches) == 1:
        return partial_matches[0]
    if not partial_matches:
        raise ValueError(f"{selector_label} name '{name_query}' was not found.")

    match_preview = ", ".join(
        f"{sector_codes[idx]} | {sector_names[idx]}" for idx in partial_matches[:8]
    )
    raise ValueError(
        f"{selector_label} name '{name_query}' is ambiguous; matched multiple sectors: "
        f"{match_preview}"
    )


def build_full_column_output(
    a_matrix: np.ndarray,
    sector_codes: list[str],
    sector_names: list[str],
    target_idx: int,
) -> pd.DataFrame:
    return pd.DataFrame(
        {
            "Input_Code": sector_codes,
            "Input_Sector": sector_names,
            "Output_Code": sector_codes[target_idx],
            "Output_Sector": sector_names[target_idx],
            "Input_Coefficient": a_matrix[:, target_idx],
        }
    )


def build_pair_output(
    a_matrix: np.ndarray,
    sector_codes: list[str],
    sector_names: list[str],
    input_idx: int,
    target_idx: int,
) -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "Input_Code": sector_codes[input_idx],
                "Input_Sector": sector_names[input_idx],
                "Output_Code": sector_codes[target_idx],
                "Output_Sector": sector_names[target_idx],
                "Input_Coefficient": a_matrix[input_idx, target_idx],
            }
        ]
    )


def main() -> None:
    sheet_name = resolve_sheet_name(WORKBOOK_PATH, SHEET_HINT)
    matrix_data = load_a_matrix(WORKBOOK_PATH, sheet_name)
    validate_against_cc_order(
        WORKBOOK_PATH, matrix_data.sector_codes, matrix_data.sector_names
    )

    target_idx = find_sector_index(
        matrix_data.sector_codes,
        matrix_data.sector_names,
        selector_code=TARGET_CODE,
        selector_name=TARGET_NAME,
        selector_label="Target sector",
    )

    full_column = build_full_column_output(
        matrix_data.a,
        matrix_data.sector_codes,
        matrix_data.sector_names,
        target_idx,
    )
    target_code = matrix_data.sector_codes[target_idx]
    target_name = matrix_data.sector_names[target_idx]
    full_column_csv = WORKBOOK_PATH.with_name(f"sask_input_coefficients_{target_code}.csv")
    full_column.to_csv(full_column_csv, index=False)

    print(f"Workbook: {WORKBOOK_PATH}")
    print(f"Sheet used: {sheet_name}")
    print(f"Target sector: {target_code} | {target_name}")
    print(f"Saved full-column coefficients: {full_column_csv}")
    print(f"Self-coefficient: {matrix_data.a[target_idx, target_idx]:.15f}")

    if sanitize_text(PAIR_INPUT_CODE) or sanitize_text(PAIR_INPUT_NAME):
        input_idx = find_sector_index(
            matrix_data.sector_codes,
            matrix_data.sector_names,
            selector_code=PAIR_INPUT_CODE,
            selector_name=PAIR_INPUT_NAME,
            selector_label="Pair input sector",
        )
        pair_output = build_pair_output(
            matrix_data.a,
            matrix_data.sector_codes,
            matrix_data.sector_names,
            input_idx,
            target_idx,
        )
        input_code = matrix_data.sector_codes[input_idx]
        input_name = matrix_data.sector_names[input_idx]
        pair_csv = WORKBOOK_PATH.with_name(
            f"sask_input_coefficient_pair_{input_code}_to_{target_code}.csv"
        )
        pair_output.to_csv(pair_csv, index=False)
        print(
            f"Pair coefficient: {input_code} | {input_name} -> "
            f"{target_code} | {target_name} = "
            f"{matrix_data.a[input_idx, target_idx]:.15f}"
        )
        print(f"Saved pair coefficient: {pair_csv}")

    top_n = max(1, min(PRINT_TOP_N, len(full_column)))
    print(f"\nTop {top_n} input coefficients for {target_code}:")
    top_rows = full_column.sort_values("Input_Coefficient", ascending=False).head(top_n)
    print(top_rows.to_string(index=False))


if __name__ == "__main__":
    main()

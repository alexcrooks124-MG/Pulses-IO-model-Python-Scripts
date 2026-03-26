from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd


WORKBOOK_PATH = Path(__file__).with_name("Sask IO.xlsx")
SHEET_HINT = "Leonteif inverse"  
TARGET_CODE = "MPG111A11"
SHOCK_VALUE = 1_000_000.0  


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


def load_leontief_inverse(workbook: Path, sheet_name: str):
    raw = pd.read_excel(workbook, sheet_name=sheet_name, header=None)

    col_codes = raw.iloc[0, 2:].dropna().astype(str).tolist()
    col_names = raw.iloc[1, 2 : 2 + len(col_codes)].fillna("").astype(str).tolist()

    marker_rows = raw.index[raw.iloc[:, 0].astype(str).str.strip().eq("I-A inverse")]
    if marker_rows.empty:
        raise ValueError("Could not find 'I-A inverse' marker in the selected sheet.")

    start_row = int(marker_rows[0] + 3)
    end_row = start_row + len(col_codes)
    block = raw.iloc[start_row:end_row, : 2 + len(col_codes)].copy()

    row_codes = block.iloc[:, 0].astype(str).tolist()
    if row_codes != col_codes:
        raise ValueError(
            "Row/column sector codes do not align in the I-A inverse block. "
            "Check workbook formatting."
        )

    L = block.iloc[:, 2:].apply(pd.to_numeric, errors="coerce").to_numpy(dtype=float)
    if np.isnan(L).any():
        raise ValueError("Found non-numeric values in the Leontief inverse matrix.")

    return L, col_codes, col_names


def build_shock_results(
    L: np.ndarray, sector_codes: list[str], sector_names: list[str], target_code: str, shock: float
) -> pd.DataFrame:
    if target_code not in sector_codes:
        raise ValueError(f"Target code '{target_code}' not found in sector codes.")

    delta_y = np.zeros(len(sector_codes))
    target_idx = sector_codes.index(target_code)
    delta_y[target_idx] = shock

    delta_x = L @ delta_y
    results = pd.DataFrame(
        {
            "Code": sector_codes,
            "Sector": sector_names,
            "Direct_Shock": delta_y,
            "Total_Output_Change": delta_x,
        }
    )
    results["Indirect_Output_Change"] = (
        results["Total_Output_Change"] - results["Direct_Shock"]
    )
    return results.sort_values("Total_Output_Change", ascending=False).reset_index(drop=True)


def main() -> None:
    sheet_name = resolve_sheet_name(WORKBOOK_PATH, SHEET_HINT)
    L, sector_codes, sector_names = load_leontief_inverse(WORKBOOK_PATH, sheet_name)
    results = build_shock_results(
        L=L,
        sector_codes=sector_codes,
        sector_names=sector_names,
        target_code=TARGET_CODE,
        shock=SHOCK_VALUE,
    )

    target_name = sector_names[sector_codes.index(TARGET_CODE)]
    output_csv = WORKBOOK_PATH.with_name(f"sask_io_output_results_{TARGET_CODE}.csv")
    results.to_csv(output_csv, index=False)

    shock_vector = pd.DataFrame(
        {
            "Code": sector_codes,
            "Sector": sector_names,
            "Shock_Vector_DeltaY": results.set_index("Code")
            .reindex(sector_codes)["Direct_Shock"]
            .to_numpy(),
        }
    )
    shock_csv = WORKBOOK_PATH.with_name(f"sask_io_shock_vector_{TARGET_CODE}.csv")
    shock_vector.to_csv(shock_csv, index=False)

    # Quick chart of top 15 output impacts.
    top_n = 15
    top = results.head(top_n).iloc[::-1]
    plt.figure(figsize=(10, 6))
    plt.barh(top["Sector"], top["Total_Output_Change"])
    plt.xlabel("Change in output")
    plt.title(f"Sask IO impact of shock to {TARGET_CODE} ({target_name})")
    plt.tight_layout()
    plot_path = WORKBOOK_PATH.with_name(f"sask_io_top_{top_n}_{TARGET_CODE}.png")
    plt.savefig(plot_path, dpi=150)
    plt.close()

    print(f"Workbook: {WORKBOOK_PATH}")
    print(f"Sheet used: {sheet_name}")
    print(f"Target sector: {TARGET_CODE} | {target_name}")
    print(f"Shock value: {SHOCK_VALUE:,.2f}")
    print(f"Saved shock vector: {shock_csv}")
    print(f"Saved output results: {output_csv}")
    print(f"Saved impact chart: {plot_path}")

    print("\nTop 10 sectors by total output change:")
    print(results.head(10)[["Code", "Sector", "Total_Output_Change"]].to_string(index=False))


if __name__ == "__main__":
    main()
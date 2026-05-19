from __future__ import annotations

from pathlib import Path
from typing import Optional, Dict, List
import sys
import os
import glob

import pandas as pd
import mapping_utils as mu


BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output"

# Input file provided by user (monthly updates expected)
VELOX_TRAVEL_PATH = Path(r"C:\Users\FlorianDemir\Desktop\Desktop- August\Mapping\Business Travel_Velox\Velox - Business travel data 2025 received 05NOV2025.xlsx")

# FX: NOK → EUR (override here when needed)
NOK_TO_EUR_RATE = 0.085  # updated per user request; replace with official monthly rate if needed


def _find_latest_mapped(base_dir: Path) -> Optional[Path]:
    """Return the latest workbook BEFORE GHGP regrouping.

    Priority order:
      1) mapped_results_merged_dc_*.xlsx
      2) mapped_results_merged_*.xlsx
      3) mapped_results.xlsx
    Excludes any files containing 'by_ghgp'.
    """
    out = base_dir / "output"
    patterns = [
        str(out / "mapped_results_merged_dc_*.xlsx"),
        str(out / "mapped_results_merged_*.xlsx"),
        str(out / "mapped_results.xlsx"),
    ]
    candidates: List[str] = []
    for pat in patterns:
        candidates.extend(glob.glob(pat))
    # Exclude GHGP regrouped outputs
    candidates = [p for p in candidates if "by_ghgp" not in os.path.basename(p).lower()]
    if not candidates:
        return None
    candidates.sort(key=os.path.getmtime, reverse=True)
    return Path(candidates[0])


def _style_sheet(writer: pd.ExcelWriter, sheet_name: str, df: pd.DataFrame) -> None:
    try:
        ws = writer.sheets.get(sheet_name)
        if ws is None:
            return
        wb = writer.book
        header_fmt = wb.add_format({
            "bold": True,
            "bg_color": "#D8EAD3",
            "border": 1,
        })
        dec2_fmt = wb.add_format({
            "num_format": "0.00",
        })
        # Headers
        for idx, col in enumerate(list(df.columns)):
            ws.write(0, idx, str(col), header_fmt)
        # Column widths & numeric format for co2e/Spend_Euro
        for idx, col in enumerate(list(df.columns)):
            try:
                series = df[col].astype(str)
                max_len = max([len(str(col))] + series.str.len().tolist())
                width = min(max(8, max_len + 1), 42)
            except Exception:
                width = 16
            col_low = str(col).strip().lower()
            if col_low in {"co2e (t)", "spend_euro", "ef_value"}:
                ws.set_column(idx, idx, width, dec2_fmt)
            else:
                ws.set_column(idx, idx, width)
        ws.freeze_panes(1, 0)
    except Exception:
        pass


def load_and_transform() -> pd.DataFrame:
    # Read ALL sheets and concatenate
    try:
        xls = pd.ExcelFile(VELOX_TRAVEL_PATH)
    except Exception:
        return pd.DataFrame()

    frames: List[pd.DataFrame] = []
    for sh in xls.sheet_names:
        try:
            df_sh = pd.read_excel(xls, sheet_name=sh)
        except Exception:
            continue
        if df_sh is None or df_sh.empty:
            continue
        df_sh["_source_sheet"] = sh
        frames.append(df_sh)
    if not frames:
        return pd.DataFrame()
    df = pd.concat(frames, ignore_index=True)

    # Filter Line Of Business == Air
    lob_col = None
    for c in df.columns:
        if str(c).strip().lower() == "line of business":
            lob_col = c
            break
    if lob_col is not None:
        try:
            mask_air = df[lob_col].astype(str).str.strip().str.lower() == "air"
            df = df[mask_air].reset_index(drop=True)
        except Exception:
            pass

    # Convert Transaction Amount(kr) → Spend_Euro (robust parser)
    amt_col = None
    candidates_amt = {
        "transaction amount(kr)",
        "transaction amount (kr)",
        "transaction amount nok",
        "amount nok",
        "amount",
    }
    for c in df.columns:
        if str(c).strip().lower() in candidates_amt:
            amt_col = c
            break
    def _to_float_eu(s: pd.Series) -> pd.Series:
        try:
            txt = s.astype(str).str.strip()
            # Handle parentheses as negative
            neg = txt.str.match(r"^\(.*\)$")
            txt = txt.str.replace(r"[()\s]", "", regex=True)
            # Replace decimal comma with dot, remove thousands sep
            txt = txt.str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
            vals = pd.to_numeric(txt, errors="coerce")
            vals[neg] = -vals[neg]
            return vals
        except Exception:
            return pd.to_numeric(s, errors="coerce")
    if amt_col is not None:
        spend_nok = _to_float_eu(df[amt_col]).fillna(0.0)
        spend_eur = spend_nok * float(NOK_TO_EUR_RATE)
    else:
        spend_eur = pd.Series([0.0] * len(df))

    # Load EF from EF database (Scope 3 Category 6 Air)
    ef_id = None
    ef_name = "Air Travel (Spend-based)"
    ef_unit = "tCO2e/EUR"
    ef_value = 0.0011718
    ef_sheet_loc = "Scope 3 Category 6 Air"
    ef_row_index = 0
    try:
        ef_dict = mu.load_emission_factors(BASE_DIR)
        # Find sheet case-insensitively
        target_key = None
        for k in ef_dict.keys():
            if str(k).strip().lower() == "scope 3 category 6 air":
                target_key = k
                break
        if target_key is not None:
            ef_df = ef_dict.get(target_key)
            if ef_df is not None and not ef_df.empty:
                col_id = mu._find_first_present_column(ef_df, ["ef_id", "EF ID", "ID"]) or None
                col_name = mu._find_first_present_column(ef_df, ["ef_name", "EF Name", "Emission Factor Category"]) or None
                col_unit = mu._find_first_present_column(ef_df, ["EF Unit", "Unit", "Units"]) or None
                col_val = mu._find_first_present_column(ef_df, ["ef_value", "EF Value", "Value"]) or None
                try:
                    row0 = ef_df.iloc[0]
                    ef_id = row0.get(col_id) if col_id else ef_id
                    ef_name = row0.get(col_name) if col_name else ef_name
                    ef_unit = row0.get(col_unit) if col_unit else ef_unit
                    v = row0.get(col_val) if col_val else ef_value
                    ef_sheet_loc = str(target_key)
                    ef_row_index = 1  # 1-based row index for readability
                    try:
                        ef_value = float(v)
                    except Exception:
                        pass
                except Exception:
                    pass
    except Exception:
        pass

    # Compute co2e in tonnes (EF already in tCO2e/EUR per user)
    co2e_t = (spend_eur * ef_value)

    out = pd.DataFrame()
    out["co2e (t)"] = co2e_t
    out["Company"] = "Velox"
    out["GHGP Category"] = "Scope 3 Category 6 Business Travel"
    out["Currency"] = "EUR"
    # source_id pattern like previous outputs (unique per row)
    prefix = "S3_Cat_6_Air_"
    out["source_id"] = [f"{prefix}{i}" for i in range(len(out))]
    out["Spend_Euro"] = spend_eur
    out["ef_id"] = ef_id
    out["ef_name"] = ef_name
    out["ef_unit"] = ef_unit
    out["ef_value"] = ef_value
    out["match_method"] = f"EF DB: Sheet='{ef_sheet_loc}' row={ef_row_index}"
    out["Source_file"] = VELOX_TRAVEL_PATH.name

    # Country if present in source; else default Norway
    country_col = None
    for c in df.columns:
        if str(c).strip().lower() == "country":
            country_col = c
            break
    if country_col is not None:
        out["Country"] = df[country_col]
    else:
        out["Country"] = "Norway"

    # Create Date from 'Invoice Date' if present (DD/MM/YYYY HH:MM:SS), drop time
    inv_col = None
    for c in df.columns:
        if str(c).strip().lower() == "invoice date":
            inv_col = c
            break
    if inv_col is not None:
        try:
            ser = df[inv_col].astype(str).str.strip()
            dt = pd.to_datetime(ser, format="%d/%m/%Y %H:%M:%S", errors="coerce")
            if dt.isna().all():
                dt = pd.to_datetime(ser, dayfirst=True, errors="coerce")
            out["Date"] = dt.dt.date
        except Exception:
            pass

    # Scope column (constant 3)
    out["scope"] = "3"

    # Append ALL original source columns after our mapping columns (avoid duplicates)
    for col in list(df.columns):
        if col not in out.columns:
            try:
                out[col] = df[col]
            except Exception:
                # length mismatch or dtype issue should not happen; skip if any
                pass

    # Keep also the originating sheet for traceability
    if "_source_sheet" in df.columns and "_source_sheet" not in out.columns:
        out["_source_sheet"] = df["_source_sheet"]
    # Drop fully empty columns
    try:
        to_drop: List[str] = []
        for c in out.columns:
            s = out[c]
            try:
                all_empty = s.isna().all() or s.astype(str).str.strip().eq("").all()
            except Exception:
                all_empty = False
            if all_empty:
                to_drop.append(c)
        if to_drop:
            out = out.drop(columns=to_drop)
    except Exception:
        pass
    return out

def write_standalone(df_new: pd.DataFrame) -> Optional[Path]:
    """Write Velox mapped data to a standalone workbook (no side-effects)."""
    if df_new is None or df_new.empty:
        return None
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    ts = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')
    out_path = OUTPUT_DIR / f"velox_travel_air_mapped_{ts}.xlsx"
    with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
        sheet_name = "Velox Travel (mapped)"
        df_new.to_excel(writer, sheet_name=sheet_name[:31], index=False)
        _style_sheet(writer, sheet_name[:31], df_new)
    return out_path


def write_into_mapped(df_new: pd.DataFrame) -> Optional[Path]:
    if df_new is None or df_new.empty:
        return None
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    target = _find_latest_mapped(BASE_DIR)
    if target is None:
        # If mapping not yet produced, write a standalone workbook
        target = OUTPUT_DIR / f"mapped_results_{pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        with pd.ExcelWriter(target, engine="xlsxwriter") as writer:
            sheet_name = "S3C6 Travel Velox Air"
            df_new.to_excel(writer, sheet_name=sheet_name[:31], index=False)
            _style_sheet(writer, sheet_name[:31], df_new)
        return target

    # Try to append/replace a dedicated sheet in mapped workbook
    sheet_name = "S3C6 Travel Velox Air"
    try:
        with pd.ExcelWriter(target, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df_new.to_excel(writer, sheet_name=sheet_name[:31], index=False)
        # Re-open with xlsxwriter to style only our sheet (best-effort copy)
        try:
            with pd.ExcelWriter(target, engine="xlsxwriter") as writer:
                # This path would overwrite; skip styling to avoid overwrite
                pass
        except Exception:
            pass
        return target
    except PermissionError:
        # Write to a timestamped copy
        ts = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')
        target2 = OUTPUT_DIR / f"mapped_results_{ts}.xlsx"
        with pd.ExcelWriter(target2, engine="xlsxwriter") as writer:
            df_new.to_excel(writer, sheet_name=sheet_name[:31], index=False)
            _style_sheet(writer, sheet_name[:31], df_new)
        return target2


def main() -> None:
    df = load_and_transform()
    # If called with --insert (or VELOX_INSERT=1), write into latest mapped workbook; else standalone
    insert_mode = ("--insert" in sys.argv) or (os.environ.get("VELOX_INSERT", "0") == "1")
    written = write_into_mapped(df) if insert_mode else write_standalone(df)
    if written is None:
        print("No rows produced or failed to write.")
    else:
        msg = "Inserted into mapped workbook" if insert_mode else "Wrote standalone Velox Air mapping"
        print(f"{msg}: {Path(written).name}")


if __name__ == "__main__":
    main()



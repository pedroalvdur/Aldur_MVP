import argparse
import re
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo


TARGET_COLUMNS: List[str] = [
    "Teléfono",
    "Contrato",
    "Nº Póliza",
    "NIF Asegurado",
    "Nombre Asegurado",
    "MOTIVO",
    "Fecha Efecto Baja Póliza",
    "Motivo Baja Póliza",
    "OBSERVACIONES",
]


DEFAULT_MARKERS: List[str] = [
    "ALTA",
    "BAJA",
    "BAJA-ALTA",
    "DOLO",
    "LLAMAR",
    "MOTIVOS ECONOMICOS",
    "NO LLAMAR",
    "NO TELÉFONO",
    "NO USO",
    "OTRA COMPAÑÍA/ PAÍS",
    "RECUPERADA",
    "VOLVER A LLAMAR",
]


def _normalize_headers(df: pd.DataFrame) -> pd.DataFrame:
    return df.rename(columns=lambda c: str(c).strip())


def _standardize_dates(series: pd.Series) -> pd.Series:
    if series is None:
        return series
    return pd.to_datetime(series, errors="coerce", dayfirst=True)


def _build_dedupe_key(df: pd.DataFrame) -> pd.Series:
    policy = df.get("Nº Póliza")
    nif = df.get("NIF Asegurado")
    if policy is None and nif is None:
        return pd.Series([None] * len(df))
    def choose_key(row: pd.Series) -> Optional[str]:
        p = row.get("Nº Póliza")
        n = row.get("NIF Asegurado")
        p = None if pd.isna(p) else str(p)
        n = None if pd.isna(n) else str(n)
        return p or n
    return df.apply(choose_key, axis=1)


def _extract_markers_from_bajas(bajas_path: Path) -> List[str]:
    markers = list(DEFAULT_MARKERS)
    try:
        xls = pd.ExcelFile(bajas_path, engine="openpyxl")
        df = pd.read_excel(xls, sheet_name="BajasLunes", engine="openpyxl")
        df = _normalize_headers(df)
        if "MOTIVO" in df.columns:
            vals = df["MOTIVO"].dropna().astype(str).map(lambda s: str(s).strip()).unique().tolist()
            vals = [v for v in vals if v]
            for v in vals:
                if v not in markers:
                    markers.append(v)
    except Exception:
        pass
    return markers


def _build_key_to_name_map(df: pd.DataFrame) -> Dict[str, str]:
    keys = _build_dedupe_key(df)
    names: Dict[str, str] = {}
    for idx, key in enumerate(keys.tolist()):
        if not key:
            continue
        if key in names:
            continue
        row = df.iloc[idx]
        name = str(row.get("Nombre Asegurado", "")).strip()
        if not name:
            name = str(row.get("NIF Asegurado", "")).strip()
        if not name:
            name = str(row.get("Nº Póliza", "")).strip()
        names[key] = name
    return names


def _write_table_with_validation(
    df: pd.DataFrame,
    out_path: Path,
    sheet_name: str,
    table_name: str,
    markers: List[str],
) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        ws = writer.sheets[sheet_name]
        last_row = len(df) + 1
        last_col = len(TARGET_COLUMNS)
        last_col_letter = get_column_letter(last_col)

        ref = f"A1:{last_col_letter}{last_row}"
        table = Table(displayName=table_name, ref=ref)
        style = TableStyleInfo(name="TableStyleMedium9", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
        table.tableStyleInfo = style
        ws.add_table(table)

        if markers:
            safe = [m.strip() for m in markers if m and str(m).strip()]
            if safe:
                dv = DataValidation(type="list", formula1=f'"{",".join(safe)}"', allow_blank=True)
                ws.add_data_validation(dv)
                if last_row >= 2:
                    dv.add(f"F2:F{last_row}")

        if last_row >= 2:
            for row in ws.iter_rows(min_row=2, max_row=last_row, min_col=7, max_col=7):
                for cell in row:
                    if cell.value is not None:
                        cell.number_format = "DD/MM/YYYY"

        for col_idx in range(1, last_col + 1):
            col_letter = get_column_letter(col_idx)
            max_len = len(str(ws[f"{col_letter}1"].value or ""))
            for cell in ws.iter_rows(min_row=2, max_row=last_row, min_col=col_idx, max_col=col_idx):
                val = cell[0].value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[col_letter].width = max(10, min(60, max_len + 2))


def find_latest_weekly(weekly_dir: Path) -> Optional[Path]:
    candidates = list(weekly_dir.glob("* BAJAS.xlsx"))
    best: Tuple[datetime, Optional[Path]] = (datetime.min, None)
    rx = re.compile(r"(\d{4}-\d{2}-\d{2})\s+BAJAS\.xlsx$", re.IGNORECASE)
    for p in candidates:
        m = rx.search(p.name)
        if not m:
            continue
        try:
            dt = datetime.strptime(m.group(1), "%Y-%m-%d")
        except ValueError:
            continue
        if best[1] is None or dt > best[0]:
            best = (dt, p)
    return best[1]


def find_latest_bajas_master(base_dir: Path) -> Optional[Path]:
    rx = re.compile(r"(\d{4}-\d{2}-\d{2})\s+Bajas$", re.IGNORECASE)
    best_date: Optional[datetime] = None
    best_path: Optional[Path] = None
    try:
        for p in base_dir.iterdir():
            if not p.is_dir():
                continue
            m = rx.match(p.name)
            if not m:
                continue
            try:
                dt = datetime.strptime(m.group(1), "%Y-%m-%d")
            except ValueError:
                continue
            candidate = p / "Bajas.xlsx"
            if candidate.exists():
                if best_date is None or dt > best_date:
                    best_date = dt
                    best_path = candidate
    except Exception:
        return None
    return best_path


def load_bajas_main(bajas_path: Path) -> pd.DataFrame:
    xls = pd.ExcelFile(bajas_path, engine="openpyxl")
    df = pd.read_excel(xls, sheet_name="BajasLunes", engine="openpyxl")
    df = _normalize_headers(df)
    for col in TARGET_COLUMNS:
        if col not in df.columns:
            df[col] = pd.NA
    df = df[TARGET_COLUMNS]
    df["MOTIVO"] = df["MOTIVO"].astype(str).str.strip()
    df["Fecha Efecto Baja Póliza"] = _standardize_dates(df["Fecha Efecto Baja Póliza"]) 
    return df


def load_weekly_table(weekly_path: Path) -> pd.DataFrame:
    xls = pd.ExcelFile(weekly_path, engine="openpyxl")
    if "Alertas Mediador" in xls.sheet_names:
        sheet = "Alertas Mediador"
    else:
        sheet = xls.sheet_names[0]
    df_full = pd.read_excel(xls, sheet_name=sheet, header=None, engine="openpyxl")
    for r in range(min(100, len(df_full))):
        row = [str(v).strip() if v is not None else "" for v in df_full.iloc[r].tolist()]
        if {
            "Nº Contrato",
            "Nº Póliza",
            "NIF Asegurado",
            "Nombre Asegurado",
            "Fecha Efecto Baja Póliza",
            "Motivo Baja Póliza",
        }.issubset(set(row)):
            header_row = r
            break
    else:
        raise KeyError("Could not find expected weekly headers within first 100 rows.")
    header_vals = df_full.iloc[header_row].tolist()
    name_to_idx = {str(v).strip(): i for i, v in enumerate(header_vals)}
    cols = [
        name_to_idx.get("Nº Contrato"),
        name_to_idx.get("Nº Póliza"),
        name_to_idx.get("NIF Asegurado"),
        name_to_idx.get("Nombre Asegurado"),
        name_to_idx.get("Fecha Efecto Baja Póliza"),
        name_to_idx.get("Motivo Baja Póliza"),
    ]
    if any(c is None for c in cols):
        raise KeyError("Weekly headers found but some required columns are missing.")
    dfw = df_full.iloc[header_row + 1 :, cols].copy()
    dfw.columns = [
        "Contrato",
        "Nº Póliza",
        "NIF Asegurado",
        "Nombre Asegurado",
        "Fecha Efecto Baja Póliza",
        "Motivo Baja Póliza",
    ]
    dfw.insert(0, "Teléfono", pd.NA)
    dfw["MOTIVO"] = "LLAMAR"
    dfw["OBSERVACIONES"] = pd.NA
    dfw["Fecha Efecto Baja Póliza"] = _standardize_dates(dfw["Fecha Efecto Baja Póliza"]) 
    dfw = dfw[TARGET_COLUMNS]
    return dfw


def merge_and_split(master: pd.DataFrame, weekly: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    combined = pd.concat([master, weekly], ignore_index=True)
    combined["__dedupe__"] = _build_dedupe_key(combined)
    combined = combined.drop_duplicates(subset=["__dedupe__"], keep="first")
    combined = combined.drop(columns=["__dedupe__"])
    for col in ["Teléfono", "Contrato", "Nº Póliza", "NIF Asegurado", "Nombre Asegurado", "MOTIVO", "OBSERVACIONES"]:
        combined[col] = combined[col].astype(str).str.strip().replace({"nan": pd.NA})
    motivo_norm = combined["MOTIVO"].astype(str).str.strip().str.upper()
    keep_mask = motivo_norm.isin(["LLAMAR", "VOLVER A LLAMAR"]) | motivo_norm.isna()
    keep_df = combined.loc[keep_mask].copy()
    removed_df = combined.loc[~keep_mask].copy()
    return keep_df, removed_df


def run(bajas_path: Path, weekly_dir: Path, out_removed_path: Path, create_dated_copies: bool = True) -> Dict[str, int]:
    latest_weekly = find_latest_weekly(weekly_dir)
    if latest_weekly is None:
        raise FileNotFoundError("No weekly 'YYYY-MM-DD BAJAS.xlsx' files found in the directory.")
    dated_master = find_latest_bajas_master(weekly_dir)
    master_source = dated_master if dated_master and dated_master.exists() else bajas_path
    master = load_bajas_main(master_source)
    master_keys = set(k for k in _build_dedupe_key(master).tolist() if k)
    weekly = load_weekly_table(latest_weekly)
    keep_df, removed_df = merge_and_split(master, weekly)

    markers = _extract_markers_from_bajas(bajas_path)
    _write_table_with_validation(keep_df, bajas_path, sheet_name="BajasLunes", table_name="BajasTable", markers=markers)
    _write_table_with_validation(removed_df, out_removed_path, sheet_name="BajasLunes", table_name="BajasEliminadosTable", markers=markers)

    if create_dated_copies:
        date_match = re.search(r"(\d{4}-\d{2}-\d{2})\s+BAJAS\.xlsx$", latest_weekly.name, flags=re.IGNORECASE)
        if date_match:
            date_str = date_match.group(1)
            dated_dir = weekly_dir / f"{date_str} Bajas"
            dated_dir.mkdir(parents=True, exist_ok=True)
            out_bajas = dated_dir / "Bajas.xlsx"
            out_removed = dated_dir / "Bajas_eliminados.xlsx"
            _write_table_with_validation(keep_df, out_bajas, sheet_name="BajasLunes", table_name="BajasTable", markers=markers)
            _write_table_with_validation(removed_df, out_removed, sheet_name="BajasLunes", table_name="BajasEliminadosTable", markers=markers)

    keep_keys = set(k for k in _build_dedupe_key(keep_df).tolist() if k)
    removed_keys = set(k for k in _build_dedupe_key(removed_df).tolist() if k)
    included_keys = sorted(list(keep_keys - master_keys))
    actually_removed_keys = sorted(list(master_keys & removed_keys))

    return {
        "included": len(included_keys),
        "removed": len(actually_removed_keys),
        "total_now": len(keep_df),
        "removed_now": len(removed_df),
    }



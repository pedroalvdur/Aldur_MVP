import argparse
import os
from typing import Dict, List, Optional, Tuple
from pathlib import Path

import pandas as pd
import unicodedata


SUMMARY_COLUMNS = [
    "VENDEDORA",
    "ASEGURADO",
    "TELÉFONOS",
    "POLIZA",
    "CERTIFICADO",
    "PRIORIDAD",
    "RECIBOS_IMPAGADOS",
    "ESTADO",
    "TIPOLOGÍA",
    "LISTA_RECIBOS",
    "OBSEVACIONES",
]


def strip_accents(text: str) -> str:
    return (
        unicodedata.normalize("NFKD", text)
        .encode("ASCII", "ignore")
        .decode("ASCII")
    )


def normalize(text: str) -> str:
    if text is None:
        return ""
    text = str(text).strip()
    text = " ".join(text.split())
    text = text.replace("-", " ")
    text = strip_accents(text)
    return text.upper()


def load_excel(path: str, sheet_name: Optional[str]) -> pd.DataFrame:
    effective_sheet = 0 if sheet_name is None else sheet_name
    if str(path).lower().endswith(".xls"):
        engine = "xlrd"
    else:
        engine = "openpyxl"
    return pd.read_excel(path, sheet_name=effective_sheet, engine=engine, dtype=str)


def build_column_map(df: pd.DataFrame) -> Dict[str, str]:
    return {c: normalize(str(c)) for c in df.columns}


def find_column(mapping: Dict[str, str], tokens: List[str]) -> Optional[str]:
    for orig, norm in mapping.items():
        if all(tok in norm for tok in tokens):
            return orig
    return None


def find_column_exact(mapping: Dict[str, str], name: str) -> Optional[str]:
    target = normalize(name)
    for orig, norm in mapping.items():
        if norm == target:
            return orig
    return None


def clean_cell(value: object) -> str:
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    s = str(value).strip()
    if s.lower() in {"nan", "none", "null"}:
        return ""
    return s


def format_lista_recibos(value: object) -> str:
    try:
        if isinstance(value, (list, tuple, pd.Series)):
            items = [clean_cell(x) for x in value if clean_cell(x) != ""]
            return ", ".join(items)
    except Exception:
        pass
    s = clean_cell(value)
    if s.startswith("[") and s.endswith("]"):
        s = s[1:-1].replace("'", "").replace('"', "")
    return s


def receipt_suffix(recibo: str) -> int:
    s = clean_cell(recibo)
    if "-" in s:
        suf = s.split("-", 1)[1].strip()
        if suf.isdigit():
            return int(suf)
    return 0


def std_estado(value: object) -> str:
    s = normalize(str(value))
    return "PAGADO" if "PAGADO" in s else "DEVUELTO"


def std_tipologia(value: object) -> str:
    s = normalize(str(value))
    allowed_tipos = {"LLAMAR", "VOLVER A LLAMAR", "BAJA", "NO LLAMAR"}
    if s in allowed_tipos:
        return s
    if "VOLVER" in s and "LLAMAR" in s:
        return "VOLVER A LLAMAR"
    if "NO" in s and "LLAMAR" in s:
        return "NO LLAMAR"
    if "BAJA" in s:
        return "BAJA"
    return "LLAMAR"


def keyify(poliza: str, cert: str) -> str:
    return f"{normalize(poliza)}||{normalize(cert)}"


def build_prev_maps(prev_df: pd.DataFrame) -> Tuple[Dict[str, Dict[str, str]], Dict[str, List[str]]]:
    colmap = build_column_map(prev_df)
    aseg_col = find_column_exact(colmap, "ASEGURADO") or find_column(colmap, ["ASEGURADO"]) or "ASEGURADO"
    tel_col = find_column_exact(colmap, "TELÉFONOS") or find_column(colmap, ["TELEFONOS"]) or "TELÉFONOS"
    pol_col = find_column_exact(colmap, "POLIZA") or find_column(colmap, ["POLIZA"]) or "POLIZA"
    cer_col = find_column_exact(colmap, "CERTIFICADO") or find_column(colmap, ["CERTIFICADO"]) or "CERTIFICADO"
    estado_col = find_column_exact(colmap, "ESTADO") or find_column(colmap, ["ESTADO"]) or "ESTADO"
    tipo_col = find_column_exact(colmap, "TIPOLOGÍA") or find_column(colmap, ["TIPOLOGIA"]) or "TIPOLOGÍA"
    obs_col = find_column_exact(colmap, "OBSEVACIONES") or find_column(colmap, ["OBSEVACIONES"]) or "OBSEVACIONES"
    lista_col = find_column_exact(colmap, "LISTA_RECIBOS") or find_column(colmap, ["LISTA", "RECIBO"]) or "LISTA_RECIBOS"

    contacts_by_key: Dict[str, Dict[str, str]] = {}
    unpaid_recibos_by_key: Dict[str, List[str]] = {}

    for _, row in prev_df.iterrows():
        pol = clean_cell(row.get(pol_col, ""))
        cer = clean_cell(row.get(cer_col, ""))
        k = keyify(pol, cer)
        estado_val = std_estado(row.get(estado_col, ""))
        tipo_val = std_tipologia(row.get(tipo_col, ""))
        if estado_val == "PAGADO":
            tipo_val = "NO LLAMAR"
        contacts_by_key[k] = {
            "ASEGURADO": clean_cell(row.get(aseg_col, "")),
            "TELÉFONOS": clean_cell(row.get(tel_col, "")),
            "ESTADO": estado_val,
            "TIPOLOGÍA": tipo_val,
            "OBSEVACIONES": clean_cell(row.get(obs_col, "")),
        }

        if estado_val == "DEVUELTO":
            raw = clean_cell(row.get(lista_col, ""))
            if raw:
                items = [x.strip() for x in raw.split(",") if x.strip()]
                unpaid_recibos_by_key[k] = items

    return contacts_by_key, unpaid_recibos_by_key


def derive_output_name_from_liq(liq_path: Path) -> str:
    stem = liq_path.stem
    parts = stem.split()
    month_label = parts[-1] if parts else ""
    month_label = month_label.upper()
    return f"Devueltos_Liquidacion_{month_label}.xlsx" if month_label else "Devueltos_Liquidacion.xlsx"


def generate(prev_summary_path: str, liquidacion_path: str, output_path: str, produccion_path: Optional[str] = None, produccion_sheet: str = "3º TRIMESTRE 2025") -> str:
    cwd = Path(os.getcwd())
    prev_df = load_excel(str(prev_summary_path), sheet_name=0).astype(str)
    liq_df = load_excel(str(liquidacion_path), sheet_name=None)
    # If dict of sheets when None, default to first
    if isinstance(liq_df, dict):
        first_name = list(liq_df.keys())[0]
        liq_df = liq_df[first_name]

    contacts_by_key, _prev_unpaid = build_prev_maps(prev_df)

    liq_map = build_column_map(liq_df)
    estado_col = find_column_exact(liq_map, "ESTADO_RECIBO") or find_column(liq_map, ["ESTADO", "RECIB"]) or "ESTADO_RECIBO"
    poliza_liq = find_column_exact(liq_map, "POLIZA") or find_column(liq_map, ["POLIZA"]) or "POLIZA"
    cert_liq = find_column_exact(liq_map, "CERTIFICADO") or find_column(liq_map, ["CERTIFICADO"]) or "CERTIFICADO"
    asegurado_liq = find_column_exact(liq_map, "ASEGURADO") or find_column(liq_map, ["ASEGURADO"]) or "ASEGURADO"
    recibo_liq = find_column_exact(liq_map, "RECIBO") or find_column(liq_map, ["RECIBO"]) or "RECIBO"

    vendedora_map: Dict[str, str] = {}
    try:
        if produccion_path:
            prod_path = Path(produccion_path)
            if prod_path.exists():
                prod_df = load_excel(str(prod_path), sheet_name=produccion_sheet)
                prod_map = build_column_map(prod_df)
                pol_prod = (
                    find_column_exact(prod_map, "Nº PÓLIZA")
                    or find_column_exact(prod_map, "Nº POLIZA")
                    or find_column(prod_map, ["POLIZA"])
                    or "Nº PÓLIZA"
                )
                vend_col = find_column(prod_map, ["VENDEDORA"]) or "VENDEDORA"
                if pol_prod in prod_df.columns and vend_col in prod_df.columns:
                    for _, r in prod_df.iterrows():
                        polv = clean_cell(r.get(pol_prod, ""))
                        vend = clean_cell(r.get(vend_col, ""))
                        if polv:
                            vendedora_map[normalize(polv)] = vend
    except Exception:
        pass

    liq_filtered = liq_df[
        liq_df[estado_col]
        .fillna("")
        .astype(str)
        .map(lambda s: normalize(s))
        .eq(normalize("Devolución"))
    ].copy()
    dedup_subset = [c for c in [poliza_liq, cert_liq, recibo_liq] if c in liq_filtered.columns]
    if dedup_subset:
        liq_filtered = liq_filtered.drop_duplicates(subset=dedup_subset, keep="first")

    new_by_key: Dict[str, List[str]] = {}
    for _, row in liq_filtered.iterrows():
        pol = clean_cell(row.get(poliza_liq, ""))
        cer = clean_cell(row.get(cert_liq, ""))
        k = keyify(pol, cer)
        rec = clean_cell(row.get(recibo_liq, ""))
        if not rec:
            continue
        new_by_key.setdefault(k, []).append(rec)

    keys = set(new_by_key.keys())
    summary_rows: List[Dict[str, object]] = []
    for k in sorted(keys):
        pol_norm, cer_norm = k.split("||", 1)
        pol_display = pol_norm
        cer_display = cer_norm
        new_list = new_by_key.get(k, [])
        combined_list = sorted(set(new_list))
        if not combined_list:
            continue
        contact = contacts_by_key.get(k, {})
        if not contact.get("ASEGURADO"):
            pol_series = liq_filtered[poliza_liq].fillna("").astype(str).map(normalize)
            cer_series = liq_filtered[cert_liq].fillna("").astype(str).map(normalize)
            mask = (pol_series == pol_norm) & (cer_series == cer_norm)
            liq_match = liq_filtered[mask]
            if not liq_match.empty:
                contact["ASEGURADO"] = clean_cell(liq_match.iloc[0][asegurado_liq])
            else:
                contact["ASEGURADO"] = ""

        estado_val = "DEVUELTO"
        tipo_val = "LLAMAR"
        prioridad = max((receipt_suffix(r) for r in combined_list), default=0)
        summary_rows.append(
            {
                "ASEGURADO": contact.get("ASEGURADO", ""),
                "TELÉFONOS": contact.get("TELÉFONOS", ""),
                "POLIZA": pol_display.replace(" ", ""),
                "CERTIFICADO": cer_display.replace(" ", ""),
                "PRIORIDAD": prioridad,
                "RECIBOS_IMPAGADOS": len(combined_list),
                "ESTADO": estado_val,
                "TIPOLOGÍA": tipo_val,
                "LISTA_RECIBOS": format_lista_recibos(combined_list),
                "OBSEVACIONES": contact.get("OBSEVACIONES", ""),
            }
        )

    out_df = pd.DataFrame(summary_rows, columns=[c for c in SUMMARY_COLUMNS if c != "VENDEDORA"])  # add VENDEDORA after mapping
    try:
        out_df["__POL_N__"] = out_df["POLIZA"].fillna("").astype(str).map(normalize)
        out_df["VENDEDORA"] = out_df["__POL_N__"].map(lambda k: vendedora_map.get(k, ""))
    except Exception:
        out_df["VENDEDORA"] = ""
    out_df = out_df[[
        "VENDEDORA",
        "ASEGURADO",
        "TELÉFONOS",
        "POLIZA",
        "CERTIFICADO",
        "PRIORIDAD",
        "RECIBOS_IMPAGADOS",
        "ESTADO",
        "TIPOLOGÍA",
        "LISTA_RECIBOS",
        "OBSEVACIONES",
    ]]
    out_df["__ASEG_N__"] = out_df["ASEGURADO"].fillna("").map(normalize)
    out_df = out_df.sort_values([
        "PRIORIDAD",
        "RECIBOS_IMPAGADOS",
        "__ASEG_N__",
        "POLIZA",
        "CERTIFICADO",
    ], ascending=[False, False, True, True, True]).drop(columns=["__ASEG_N__"])

    out_df.to_excel(str(output_path), index=False)

    try:
        from openpyxl import load_workbook
        from openpyxl.worksheet.datavalidation import DataValidation
        from openpyxl.formatting.rule import FormulaRule
        from openpyxl.styles import PatternFill
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.table import Table, TableStyleInfo

        wb = load_workbook(str(output_path))
        ws = wb.active
        max_row = ws.max_row
        col_idx = {name: (i + 1) for i, name in enumerate(SUMMARY_COLUMNS)}
        col_estado = col_idx.get("ESTADO")
        col_tipologia = col_idx.get("TIPOLOGÍA")

        if col_estado:
            dv_estado = DataValidation(type="list", formula1='"DEVUELTO,PAGADO"', allow_blank=True)
            estado_col_letter = get_column_letter(col_estado)
            dv_estado.add(f"{estado_col_letter}2:{estado_col_letter}{max_row}")
            ws.add_data_validation(dv_estado)
            green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            ws.conditional_formatting.add(
                f"{estado_col_letter}2:{estado_col_letter}{max_row}",
                FormulaRule(formula=[f'UPPER({estado_col_letter}2)="PAGADO"'], fill=green_fill),
            )
            ws.conditional_formatting.add(
                f"{estado_col_letter}2:{estado_col_letter}{max_row}",
                FormulaRule(formula=[f'UPPER({estado_col_letter}2)="DEVUELTO"'], fill=red_fill),
            )

        if col_tipologia:
            dv_tipo = DataValidation(type="list", formula1='"LLAMAR,VOLVER A LLAMAR,BAJA,NO LLAMAR"', allow_blank=True)
            tipo_col_letter = get_column_letter(col_tipologia)
            dv_tipo.add(f"{tipo_col_letter}2:{tipo_col_letter}{max_row}")
            ws.add_data_validation(dv_tipo)

        last_col_letter = get_column_letter(ws.max_column)
        table_ref = f"A1:{last_col_letter}{max_row}"
        tbl = Table(displayName="ResumenTabla", ref=table_ref)
        style = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True, showFirstColumn=False, showLastColumn=False, showColumnStripes=False)
        tbl.tableStyleInfo = style
        ws.add_table(tbl)

        for idx, name in enumerate(SUMMARY_COLUMNS, start=1):
            col_letter = get_column_letter(idx)
            max_len = len(str(name))
            for cell in ws[col_letter]:
                try:
                    if cell.value is not None:
                        max_len = max(max_len, len(str(cell.value)))
                except Exception:
                    pass
            ws.column_dimensions[col_letter].width = min(max_len + 2, 60)

        wb.save(str(output_path))
    except Exception as exc:
        print(f"[WARN] Could not apply Excel formatting: {exc}")

    return str(output_path)



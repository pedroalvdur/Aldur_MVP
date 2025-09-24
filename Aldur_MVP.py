import os
import sys
import glob
import logging
import tempfile
from typing import Dict

import streamlit as st

from logging_utils import setup_logging, get_latest_log_path


def _load_consolidated_credentials_local():
    try:
        from credentials import apply_env, write_credentials_md  # local copy inside MVP
    except Exception as e:
        st.error(f"Missing local credentials helper: {e}")
        return
    # Always read from Credentials folder (local MVP/Credentials or root Credentials)
    try:
        # Generate a credentials.md in MVP for convenience (contents come from Credentials/ files)
        cred_md = os.path.join(os.path.dirname(__file__), "credentials.md")
        write_credentials_md(output_path=cred_md, credentials_dir="Credentials")
    except Exception as e:
        logging.warning("Could not generate credentials.md: %s", e)
    try:
        apply_env(override=False, credentials_dir="Credentials")
    except Exception as e:
        logging.error("credentials apply_env failed: %s", e)


def _render_chat_tab():
    from chat import render_chat
    render_chat()


def _render_jobs_tab():
    from drive_utils import (
        build_service_rw,
        find_folder_id_by_path,
        find_file_in_folder_by_name,
        list_files_in_folder,
        download_file,
        upload_or_update_file,
        create_subfolder,
    )
    from jobs.devueltos import generate as devueltos_generate, derive_output_name_from_liq
    from jobs.bajas import run as bajas_run

    st.markdown("### Jobs")
    st.caption("Ejecuta tus procesos de Devueltos y Bajas desde aquí (Google Drive).")

    # Helper: pick files by regex from a Drive folder listing
    def _pick_latest(files, include_patterns, prefer_ext=None):
        import re as _re
        cand = []
        for f in files:
            name = f.get("name") or ""
            if any(_re.search(p, name, _re.IGNORECASE) for p in include_patterns):
                cand.append(f)
        if not cand:
            return None
        if prefer_ext:
            def _rank(n: str) -> int:
                for i, ext in enumerate(prefer_ext):
                    if n.lower().endswith(ext.lower()):
                        return i
                return len(prefer_ext)
            cand.sort(key=lambda x: (_rank(x.get("name", "")), x.get("modifiedTime", "")), reverse=True)
        else:
            cand.sort(key=lambda x: x.get("modifiedTime", ""), reverse=True)
        return cand[0]

    # Devueltos (one button — autodetect inputs)
    st.markdown("### Devueltos")
    st.caption("Descarga los archivos necesarios de Drive, genera el resumen de devueltos y lo sube a la misma carpeta.")
    if st.button("▶️ Actualizar Devueltos", type="primary"):
        try:
            service = build_service_rw()
            dev_folder_path = "Test Datos/Test/Devueltos"
            folder_id = find_folder_id_by_path(service, dev_folder_path)
            if not folder_id:
                st.error("No se encontró la carpeta de Devueltos en Drive.")
                st.stop()
            files = list_files_in_folder(service, folder_id, page_size=500)
            # Previous summary like Devueltos_Liquidacion*.xlsx
            prev = _pick_latest(files, [r"^Devueltos_Liquida(c|ç)ion.*\.xlsx$"], prefer_ext=[".xlsx"])
            if not prev:
                st.error("No se encontró el resumen anterior (Devueltos_Liquidacion*.xlsx) en la carpeta.")
                st.stop()
            # Liquidación containing LIQUIDACIÓN; prefer .xls
            liq = _pick_latest(files, [r"LIQUIDACI[ÓO]N"], prefer_ext=[".xls", ".xlsx"])
            if not liq:
                st.error("No se encontró el archivo de LIQUIDACIÓN en la carpeta.")
                st.stop()
            liq_id, liq_actual_name = liq["id"], liq["name"]
            # Derive output filename
            class _Fake:
                def __init__(self, name: str):
                    self.stem = os.path.splitext(name)[0]
            out_filename = derive_output_name_from_liq(_Fake(liq_actual_name))
            with tempfile.TemporaryDirectory() as tmpdir:
                prev_local = os.path.join(tmpdir, prev["name"])
                liq_local = os.path.join(tmpdir, liq_actual_name)
                out_local = os.path.join(tmpdir, out_filename)
                download_file(service, prev["id"], prev_local)
                download_file(service, liq_id, liq_local)
                try:
                    devueltos_generate(prev_local, liq_local, out_local)
                except Exception as exc:
                    st.error(f"Fallo en procesamiento: {exc}")
                    st.stop()
                file_id, changed = upload_or_update_file(service, folder_id, out_local, out_filename, True)
                if changed:
                    st.success(f"Subido '{out_filename}' (fileId={file_id}).")
                else:
                    st.info(f"Ya existía y no se sobrescribió (fileId={file_id}).")
                # Always upload latest log
                latest = get_latest_log_path()
                if latest and os.path.exists(latest):
                    log_name = os.path.basename(latest)
                    _ = upload_or_update_file(service, folder_id, latest, log_name, overwrite=True)
        except Exception as e:
            st.error(f"Error: {e}")

    # Bajas (one button — autodetect inputs, always create dated copies)
    st.markdown("---")
    st.markdown("### Bajas")
    st.caption("Actualiza Bajas.xlsx con el último semanal y crea copias fechadas en una subcarpeta.")
    if st.button("▶️ Actualizar Bajas", type="secondary"):
        try:
            service = build_service_rw()
            bajas_folder_path = "Test Datos/Test/Bajas"
            folder_id = find_folder_id_by_path(service, bajas_folder_path)
            if not folder_id:
                st.error("No se encontró la carpeta de Bajas en Drive.")
                st.stop()
            # Identify files in folder
            files = list_files_in_folder(service, folder_id, page_size=200)
            # Master
            bajas_file = next((f for f in files if f.get("name") == "Bajas.xlsx"), None)
            if not bajas_file:
                st.error("No se encontró 'Bajas.xlsx' en la carpeta.")
                st.stop()
            # Weekly latest by regex
            weekly = _pick_latest(files, [r"^\d{4}-\d{2}-\d{2}\s+BAJAS\.xlsx$"])
            if not weekly:
                st.error("No se encontró ningún archivo semanal 'YYYY-MM-DD BAJAS.xlsx' en la carpeta.")
                st.stop()
            latest_weekly = weekly

            with tempfile.TemporaryDirectory() as tmpdir:
                bajas_local = os.path.join(tmpdir, "Bajas.xlsx")
                removed_local = os.path.join(tmpdir, "Bajas_eliminados.xlsx")
                weekly_dir = os.path.join(tmpdir, "weekly")
                os.makedirs(weekly_dir, exist_ok=True)
                download_file(service, bajas_file["id"], bajas_local)
                download_file(service, latest_weekly["id"], os.path.join(weekly_dir, latest_weekly["name"]))

                stats = bajas_run(
                    bajas_path=__import__("pathlib").Path(bajas_local),
                    weekly_dir=__import__("pathlib").Path(weekly_dir),
                    out_removed_path=__import__("pathlib").Path(removed_local),
                    create_dated_copies=True,
                )

                # Upload updated master and removed backup
                _ = upload_or_update_file(service, folder_id, bajas_local, "Bajas.xlsx", overwrite=True)
                _ = upload_or_update_file(service, folder_id, removed_local, "Bajas_eliminados.xlsx", overwrite=True)

                # Upload dated copies into subfolder if selected
                import re as _re
                m = _re.search(r"(\d{4}-\d{2}-\d{2})\s+BAJAS\.xlsx$", latest_weekly["name"], flags=_re.IGNORECASE)
                if m:
                    dated_name = f"{m.group(1)} Bajas"
                    sub_id = find_file_in_folder_by_name(service, folder_id, dated_name)
                    if sub_id and sub_id[0]:
                        dated_id = sub_id[0]
                    else:
                        dated_id = create_subfolder(service, folder_id, dated_name)
                    _ = upload_or_update_file(service, dated_id, bajas_local, "Bajas.xlsx", overwrite=True)
                    _ = upload_or_update_file(service, dated_id, removed_local, "Bajas_eliminados.xlsx", overwrite=True)

                st.success(f"Bajas actualizado. Incluidos={stats['included']} eliminados={stats['removed']} total={stats['total_now']} removidos={stats['removed_now']}")
                # Always upload latest log
                latest = get_latest_log_path()
                if latest and os.path.exists(latest):
                    log_name = os.path.basename(latest)
                    _ = upload_or_update_file(service, folder_id, latest, log_name, overwrite=True)
        except Exception as e:
            st.error(f"Error: {e}")


def main():
    st.set_page_config(page_title="Aldur MVP", page_icon="🛠️", layout="wide")
    setup_logging()
    _load_consolidated_credentials_local()

    st.title("🛠️ Aldur MVP")
    st.caption("Chat con Abacus RAG (AldurSL) + Jobs Devueltos/Bajas en Google Drive.")

    tab1, tab2 = st.tabs(["💬 Chat (AldurSL)", "🧰 Jobs"])

    with tab1:
        _render_chat_tab()

    with tab2:
        _render_jobs_tab()

    st.markdown("---")
    st.caption("Aldur MVP • Local Demo • usa tus credenciales locales en MVP/credentials.md")


if __name__ == "__main__":
    main()



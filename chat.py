import os
import logging
import streamlit as st
from typing import Dict

from abacusai import ApiClient  # type: ignore


def _discover_aldursl_ids() -> Dict[str, str]:
    pid = os.getenv("ABACUS_ALDUR_PROJECT", "").strip() or os.getenv("ABACUS_ALDURSL_PROJECT", "").strip()
    did = os.getenv("ABACUS_ALDUR_DEPLOYMENT", "").strip() or os.getenv("ABACUS_ALDURSL_DEPLOYMENT", "").strip()
    if pid and did:
        return {"project_id": pid, "deployment_id": did}
    return {}


def call_abacus_deployment(client: ApiClient, project_id: str, deployment_id: str, prompt: str) -> Dict:
    token = None
    try:
        token_obj = client.create_deployment_token(project_id=project_id, name="mvp-ui-token")
        if isinstance(token_obj, dict):
            token = token_obj.get("deployment_token") or token_obj.get("deploymentToken") or token_obj.get("token")
        else:
            token = (
                getattr(token_obj, "deployment_token", None)
                or getattr(token_obj, "deploymentToken", None)
                or getattr(token_obj, "token", None)
            )
    except Exception:
        token = None
    if not token:
        raise RuntimeError("Failed to mint deployment token. Verify ABACUS_API_KEY and project permissions.")
    if hasattr(client, "get_chat_response"):
        return client.get_chat_response(
            deployment_id=deployment_id,
            deployment_token=token,
            messages=[{"text": prompt, "is_user": True}],
        )
    # Fallbacks
    if hasattr(client, "get_completion"):
        return client.get_completion(deployment_id=deployment_id, deployment_token=token, prompt=prompt)
    return client.predict(deployment_id=deployment_id, deployment_token=token, query_data={"prompt": prompt})


def render_chat():
    st.markdown("### Chat (AldurSL)")
    if "mvp_messages" not in st.session_state:
        st.session_state.mvp_messages = []
    for message in st.session_state.mvp_messages:
        with st.chat_message(message["role"]):
            if message["role"] == "assistant":
                st.markdown(f"**[Modelo: {message.get('model', 'AldurSL')}]**")
            st.markdown(message["content"])

    if prompt := st.chat_input("Escribe tu mensaje..."):
        st.session_state.mvp_messages.append({"role": "user", "content": prompt})
        with st.chat_message("user"):
            st.markdown(prompt)
        with st.chat_message("assistant"):
            with st.spinner("Pensando..."):
                api_key = os.getenv("ABACUS_API_KEY", "").strip()
                if not api_key:
                    st.error("ABACUS_API_KEY no está configurado. Ejecuta credentials.py o define la variable de entorno.")
                    st.stop()
                client = ApiClient(api_key)
                ids = _discover_aldursl_ids()
                pid, did = ids.get("project_id"), ids.get("deployment_id")
                if not (pid and did):
                    st.error("No se encontraron IDs de AldurSL. Asegura snapshot o variables ABACUS_ALDUR_PROJECT/DEPLOYMENT.")
                    st.stop()
                try:
                    data = call_abacus_deployment(client, pid, did, prompt)
                    messages = data.get("messages") or []
                    assistant = next((m for m in messages if not m.get("is_user")), None)
                    response = (assistant or {}).get("text") or str(data)
                except Exception as e:
                    logging.exception("AldurSL call failed")
                    response = f"Error calling AldurSL: {e}"
                st.markdown("**[Abacus RAG: AldurSL]**")
                st.markdown(response)
                st.session_state.mvp_messages.append({
                    "role": "assistant",
                    "content": response,
                    "model": "AldurSL",
                })



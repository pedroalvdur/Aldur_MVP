import os
import glob
import re
from typing import Dict, Optional, Tuple


def _read_text(path: str) -> str:
    try:
        with open(path, "r", encoding="utf-8") as f:
            return f.read()
    except Exception:
        return ""


def _parse_kv_lines(text: str) -> Dict[str, str]:
    """Parse KEY: value or KEY=value pairs from arbitrary markdown/text."""
    result: Dict[str, str] = {}
    for line in text.splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        for sep in (":", "="):
            if sep in line:
                left, right = line.split(sep, 1)
                key = left.strip().strip("` ")
                val = right.strip().strip("` ")
                if key and val:
                    result[key] = val
                break
    return result


def _strip_quotes(value: str) -> str:
    """Remove leading/trailing single or double quotes from a value."""
    if not value:
        return value
    val = value.strip()
    if (val.startswith('"') and val.endswith('"')) or (val.startswith("'") and val.endswith("'")):
        return val[1:-1].strip()
    return val


def _resolve_dir(credentials_dir: str = "Credentials") -> str:
    """Resolve the effective credentials directory.

    Priority:
    1) Explicit path if absolute and exists
    2) MVP-local: MVP/Credentials
    3) Project root sibling: ../Credentials
    4) Current working dir: ./Credentials
    """
    if credentials_dir and os.path.isabs(credentials_dir) and os.path.isdir(credentials_dir):
        return credentials_dir
    base = os.path.dirname(__file__)
    local = os.path.join(base, credentials_dir)
    if os.path.isdir(local):
        return local
    parent = os.path.join(os.path.dirname(base), credentials_dir)
    if os.path.isdir(parent):
        return parent
    cwd = os.path.join(os.getcwd(), credentials_dir)
    if os.path.isdir(cwd):
        return cwd
    return local  # default fallback


def discover_abacus_api_key(credentials_dir: str = "Credentials") -> Optional[str]:
    credentials_dir = _resolve_dir(credentials_dir)
    """Return ABACUS_API_KEY from Credentials/abacus_API.md or environment, else None."""
    if os.getenv("ABACUS_API_KEY"):
        return os.getenv("ABACUS_API_KEY")
    api_file = os.path.join(credentials_dir, "abacus_API.md")
    text = _read_text(api_file)
    if not text:
        return None
    kv = _parse_kv_lines(text)
    for k in ("ABACUS_API_KEY", "API_KEY", "ABACUS KEY", "ABACUS-API-KEY", "key"):
        if kv.get(k):
            val = _strip_quotes(kv[k])
            if val:
                return val
    m = re.search(r"\b(s2_[A-Za-z0-9]+)\b", text)
    if m:
        return _strip_quotes(m.group(1))
    return None


def discover_abacus_deployments(credentials_dir: str = "Credentials") -> Dict[str, Dict[str, str]]:
    credentials_dir = _resolve_dir(credentials_dir)
    deployments: Dict[str, Dict[str, str]] = {}
    paths = []
    paths.extend(sorted(glob.glob("abacus_snapshot_*.md")))
    paths.extend(sorted(glob.glob(os.path.join(credentials_dir, "abacus_snapshot_*.md"))))
    for path in paths:
        for line in _read_text(path).splitlines():
            ls = line.strip()
            if not (ls.startswith("|") and ls.endswith("|")):
                continue
            if set(p.strip(" -:") for p in ls.split("|") if p.strip()) == {""}:
                continue
            parts = [p.strip() for p in ls.split("|") if p.strip()]
            if len(parts) >= 5 and len(parts[0]) >= 6 and len(parts[1]) >= 6:
                if parts[0].lower() == "project_id" and parts[1].lower() == "deployment_id" and parts[2].lower() == "name":
                    continue
                project_id, deployment_id, name = parts[0], parts[1], parts[2]
                deployments[name] = {"project_id": project_id, "deployment_id": deployment_id}
    return deployments


def discover_abacus_tokens(credentials_dir: str = "Credentials") -> Dict[str, str]:
    credentials_dir = _resolve_dir(credentials_dir)
    path = os.path.join(credentials_dir, "abacus_API.md")
    text = _read_text(path)
    out: Dict[str, str] = {}
    if not text:
        return out
    kv = _parse_kv_lines(text)
    for k, v in kv.items():
        if "TOKEN" in k.upper():
            val = _strip_quotes(v)
            if val:
                out[k] = val
    return out


def discover_supabase_config(credentials_dir: str = "Credentials") -> Dict[str, str]:
    credentials_dir = _resolve_dir(credentials_dir)
    conf: Dict[str, str] = {}
    path = os.path.join(credentials_dir, "supabase_ids.md")
    text = _read_text(path)
    if not text:
        return conf
    kv = _parse_kv_lines(text)
    url_candidates = [
        kv.get("SUPABASE_URL"), kv.get("project_URL"), kv.get("project_url"), kv.get("url"), kv.get("URL"),
    ]
    for u in url_candidates:
        if u:
            conf["SUPABASE_URL"] = _strip_quotes(u)
            break
    key_candidates = [
        kv.get("SUPABASE_SERVICE_ROLE_KEY"), kv.get("API_key"), kv.get("api_key"), kv.get("SERVICE_ROLE_KEY"), kv.get("service_role_key"),
    ]
    for k in key_candidates:
        if k:
            conf["SUPABASE_SERVICE_ROLE_KEY"] = _strip_quotes(k)
            break
    if kv.get("RAG_TABLE"):
        conf["RAG_TABLE"] = _strip_quotes(kv.get("RAG_TABLE", ""))
    if kv.get("SUPABASE_ANON_KEY"):
        conf["SUPABASE_ANON_KEY"] = _strip_quotes(kv.get("SUPABASE_ANON_KEY", ""))
    if kv.get("SUPABASE_SCHEMA"):
        conf["SUPABASE_SCHEMA"] = _strip_quotes(kv.get("SUPABASE_SCHEMA", ""))
    if "SUPABASE_URL" not in conf:
        m = re.search(r"https?://[\w\.-]+\.supabase\.co", text, re.I)
        if m:
            conf["SUPABASE_URL"] = m.group(0)
    return conf


def apply_env(override: bool = False, credentials_dir: str = "Credentials") -> Dict[str, str]:
    credentials_dir = _resolve_dir(credentials_dir)
    set_report: Dict[str, str] = {}
    abacus_key = discover_abacus_api_key(credentials_dir)
    if abacus_key and (override or not os.getenv("ABACUS_API_KEY")):
        os.environ["ABACUS_API_KEY"] = abacus_key
        set_report["ABACUS_API_KEY"] = "set"
    deps = discover_abacus_deployments(credentials_dir)
    aldur = deps.get("AldurSL")
    if aldur:
        if override or not os.getenv("ABACUS_ALDUR_PROJECT"):
            os.environ["ABACUS_ALDUR_PROJECT"] = aldur.get("project_id", "")
            set_report["ABACUS_ALDUR_PROJECT"] = "set"
        if override or not os.getenv("ABACUS_ALDUR_DEPLOYMENT"):
            os.environ["ABACUS_ALDUR_DEPLOYMENT"] = aldur.get("deployment_id", "")
            set_report["ABACUS_ALDUR_DEPLOYMENT"] = "set"
    sup = discover_supabase_config(credentials_dir)
    for k, v in sup.items():
        if v and (override or not os.getenv(k)):
            os.environ[k] = v
            set_report[k] = "set"
    for k, v in discover_abacus_tokens(credentials_dir).items():
        if v and (override or not os.getenv(k)):
            os.environ[k] = v
            set_report[k] = "set"
    return set_report


def write_credentials_md(output_path: str = "credentials.md", credentials_dir: str = "Credentials") -> str:
    credentials_dir = _resolve_dir(credentials_dir)
    env_pairs: Dict[str, str] = {}
    abacus_key = discover_abacus_api_key(credentials_dir)
    if abacus_key:
        env_pairs["ABACUS_API_KEY"] = abacus_key
    deps = discover_abacus_deployments(credentials_dir)
    def _slug(name: str) -> str:
        return (re.sub(r"[^A-Za-z0-9]+", "_", name or "").strip("_") or "DEPLOYMENT").upper()
    for name, meta in deps.items():
        slug = _slug(name)
        pid = meta.get("project_id", "")
        did = meta.get("deployment_id", "")
        if pid:
            env_pairs[f"ABACUS_{slug}_PROJECT"] = pid
        if did:
            env_pairs[f"ABACUS_{slug}_DEPLOYMENT"] = did
    for k, v in discover_abacus_tokens(credentials_dir).items():
        env_pairs[k] = v
    sup = discover_supabase_config(credentials_dir)
    for k, v in sup.items():
        env_pairs[k] = v
    cred_path = os.path.join(credentials_dir, "credentials.json")
    token_path = os.path.join(credentials_dir, "token.json")
    if os.path.exists(cred_path):
        env_pairs["DRIVE_CREDENTIALS_PATH"] = cred_path
    if os.path.exists(token_path):
        env_pairs["DRIVE_TOKEN_PATH"] = token_path
    lines = ["# Consolidated credentials (auto-generated)\n", "# Format: KEY=VALUE (one per line)\n", "\n"]
    for k in sorted(env_pairs.keys()):
        v = env_pairs[k]
        lines.append(f"{k}={v}\n")
    abs_path = os.path.abspath(output_path)
    with open(output_path, "w", encoding="utf-8") as f:
        f.writelines(lines)
    return abs_path


if __name__ == "__main__":
    path = write_credentials_md()
    print(f"Wrote consolidated credentials to: {path}")



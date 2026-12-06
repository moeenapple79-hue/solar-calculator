from __future__ import annotations

import json
import os
from datetime import datetime, timezone
from urllib import error, parse, request
import streamlit as st

DEFAULT_TABLE_NAME = "solar_projects"


def get_cloud_config() -> tuple[str, str, str]:
    """Read Supabase URL, API key, and table name from st.secrets or environment variables."""
    url = ""
    key = ""
    table = DEFAULT_TABLE_NAME

    try:
        if "supabase" in st.secrets:
            sec = st.secrets["supabase"]
            url = str(sec.get("url", sec.get("SUPABASE_URL", ""))).strip()
            key = str(sec.get("key", sec.get("SUPABASE_KEY", ""))).strip()
            table = str(sec.get("table", sec.get("SUPABASE_TABLE", DEFAULT_TABLE_NAME))).strip() or DEFAULT_TABLE_NAME
        if not url:
            url = str(st.secrets.get("SUPABASE_URL", "")).strip()
        if not key:
            key = str(st.secrets.get("SUPABASE_KEY", "")).strip()
        if table == DEFAULT_TABLE_NAME and "SUPABASE_TABLE" in st.secrets:
            table = str(st.secrets.get("SUPABASE_TABLE", DEFAULT_TABLE_NAME)).strip() or DEFAULT_TABLE_NAME
    except Exception:
        pass

    if not url:
        url = os.environ.get("SUPABASE_URL", "").strip()
    if not key:
        key = os.environ.get("SUPABASE_KEY", "").strip()
    if table == DEFAULT_TABLE_NAME and os.environ.get("SUPABASE_TABLE"):
        table = os.environ.get("SUPABASE_TABLE", DEFAULT_TABLE_NAME).strip() or DEFAULT_TABLE_NAME

    url = url.rstrip("/")
    return url, key, table


def is_cloud_configured() -> bool:
    url, key, _ = get_cloud_config()
    return bool(url and key)


def _build_headers(api_key: str, extra: dict | None = None) -> dict:
    headers = {
        "apikey": api_key,
        "Content-Type": "application/json",
        "Accept": "application/json",
    }
    # Legacy Supabase JWT keys (anon / service_role) start with 'eyJ' and require Bearer auth.
    # New sb_secret_ / sb_publishable_ keys authenticate via the apikey header directly.
    if api_key.startswith("eyJ"):
        headers["Authorization"] = f"Bearer {api_key}"
    if extra:
        headers.update(extra)
    return headers


def _http_json(
    method: str,
    endpoint: str,
    api_key: str,
    body: dict | list | None = None,
    extra_headers: dict | None = None,
    timeout: int = 12,
):
    data = json.dumps(body, ensure_ascii=False).encode("utf-8") if body is not None else None
    req = request.Request(
        endpoint,
        data=data,
        headers=_build_headers(api_key, extra_headers),
        method=method,
    )
    try:
        with request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8").strip()
            return json.loads(raw) if raw else []
    except error.HTTPError as exc:
        err_body = ""
        try:
            err_body = exc.read().decode("utf-8", errors="ignore")
        except Exception:
            pass
        raise RuntimeError(f"Supabase HTTP {exc.code}: {err_body or exc.reason}") from exc
    except error.URLError as exc:
        raise RuntimeError(f"Network error connecting to Supabase: {exc.reason}") from exc


def test_connection() -> tuple[bool, str]:
    url, key, table = get_cloud_config()
    if not url or not key:
        return False, "Supabase credentials not configured in Streamlit Secrets."
    endpoint = f"{url}/rest/v1/{parse.quote(table)}?select=project_name&limit=1"
    try:
        _http_json("GET", endpoint, key)
        return True, f"Connected to Supabase table '{table}'."
    except Exception as exc:
        return False, str(exc)


def list_projects() -> list[dict]:
    url, key, table = get_cloud_config()
    if not url or not key:
        return []
    endpoint = (
        f"{url}/rest/v1/{parse.quote(table)}"
        "?select=project_name,client_name,location,summary,updated_at"
        "&order=updated_at.desc"
    )
    rows = _http_json("GET", endpoint, key)
    return rows if isinstance(rows, list) else []


def save_project(
    project_name: str,
    payload: dict,
    client_name: str = "",
    location: str = "",
    summary: str = "",
) -> dict:
    url, key, table = get_cloud_config()
    if not url or not key:
        raise RuntimeError("Supabase credentials not configured in Streamlit Secrets.")

    clean_name = str(project_name).strip()
    if not clean_name:
        raise ValueError("Project name cannot be empty.")

    endpoint = f"{url}/rest/v1/{parse.quote(table)}?on_conflict=project_name"
    record = {
        "project_name": clean_name,
        "client_name": str(client_name or "").strip(),
        "location": str(location or "").strip(),
        "summary": str(summary or "").strip(),
        "payload": payload,
        "updated_at": datetime.now(timezone.utc).isoformat(),
    }
    rows = _http_json(
        "POST",
        endpoint,
        key,
        body=record,
        extra_headers={"Prefer": "resolution=merge-duplicates,return=representation"},
    )
    return rows[0] if isinstance(rows, list) and rows else record


def load_project(project_name: str) -> dict | None:
    url, key, table = get_cloud_config()
    if not url or not key:
        raise RuntimeError("Supabase credentials not configured in Streamlit Secrets.")

    encoded = parse.quote(str(project_name).strip(), safe="")
    endpoint = f"{url}/rest/v1/{parse.quote(table)}?project_name=eq.{encoded}&select=*&limit=1"
    rows = _http_json("GET", endpoint, key)
    if isinstance(rows, list) and rows:
        return rows[0]
    return None


def delete_project(project_name: str) -> bool:
    url, key, table = get_cloud_config()
    if not url or not key:
        raise RuntimeError("Supabase credentials not configured in Streamlit Secrets.")

    encoded = parse.quote(str(project_name).strip(), safe="")
    endpoint = f"{url}/rest/v1/{parse.quote(table)}?project_name=eq.{encoded}"
    _http_json("DELETE", endpoint, key)
    return True

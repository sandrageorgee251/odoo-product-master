"""Odoo XML-RPC connection (works on Odoo 16 - 19)."""

from __future__ import annotations

import http.client
import json
import socket
import time
import urllib.request
import xmlrpc.client

TIMEOUT_SECONDS = 120
RETRIES = 4
BATCH_SIZE = 500
socket.setdefaulttimeout(TIMEOUT_SECONDS)


class OdooLoginError(Exception):
    """Connection or login failed (message is user-readable)."""


class OdooClient:
    def __init__(self, url: str, db: str, username: str, api_key: str):
        if not url.startswith(("http://", "https://")):
            raise OdooLoginError(f"The Odoo URL must start with https:// (got {url!r}).")
        self.url = url.rstrip("/")
        self.db = db
        self.api_key = api_key
        self._fields: dict[str, dict] = {}

        common = xmlrpc.client.ServerProxy(f"{self.url}/xmlrpc/2/common", allow_none=True)
        uid = None
        for attempt in range(1, RETRIES + 1):
            try:
                self.version = common.version().get("server_version_info", [0])[0]
                uid = common.authenticate(db, username, api_key, {})
                break
            except xmlrpc.client.Fault as exc:
                raise OdooLoginError(f"Odoo refused the login: {fault_text(exc)}. Check the database name ({db!r}).")
            except (OSError, xmlrpc.client.ProtocolError, http.client.HTTPException) as exc:
                if attempt == RETRIES:
                    raise OdooLoginError(f"Cannot reach Odoo at {self.url}: {exc}. Check the URL and internet connection.")
                time.sleep(3 * attempt)
        if not uid:
            raise OdooLoginError(
                f"Wrong login or password for {username!r}. Use the login you type on the Odoo login page. "
                "If the account uses two-factor login, create an API key in Odoo "
                "(My Profile > Security > New API Key) and use it as the password.")
        self.uid = uid
        self.models = xmlrpc.client.ServerProxy(f"{self.url}/xmlrpc/2/object", allow_none=True)
        user = self.call("res.users", "read", [uid], fields=["name", "company_id"])[0]
        self.user_name = user["name"]
        self.company_name = user["company_id"][1] if user.get("company_id") else ""

    def call(self, model: str, method: str, *args, **kwargs):
        # Work in English so names match the workbook even when the user's Odoo language is Arabic.
        # (An explicit context, e.g. {'lang': 'ar_001'} for Arabic names, still wins.)
        ctx = dict(kwargs.get("context") or {})
        ctx.setdefault("lang", "en_US")
        kwargs = dict(kwargs, context=ctx)
        for attempt in range(1, RETRIES + 1):
            try:
                return self.models.execute_kw(self.db, self.uid, self.api_key, model, method, list(args), kwargs)
            except xmlrpc.client.Fault:
                raise
            except (OSError, xmlrpc.client.ProtocolError, http.client.HTTPException):
                if attempt == RETRIES:
                    raise
                time.sleep(3 * attempt)
                self.models = xmlrpc.client.ServerProxy(f"{self.url}/xmlrpc/2/object", allow_none=True)

    def fields(self, model: str) -> dict:
        """fields_get of a model ({} when the model is not installed)."""
        if model not in self._fields:
            try:
                self._fields[model] = self.call(
                    model, "fields_get", attributes=["type", "string", "relation", "readonly", "selection"])
            except xmlrpc.client.Fault:
                self._fields[model] = {}
        return self._fields[model]

    def search_read_all(self, model, domain, fields, order="id", context=None) -> list[dict]:
        out, offset = [], 0
        while True:
            kw = {"fields": fields, "limit": BATCH_SIZE, "offset": offset, "order": order}
            if context:
                kw["context"] = context
            batch = self.call(model, "search_read", domain, **kw)
            out.extend(batch)
            if len(batch) < BATCH_SIZE:
                return out
            offset += BATCH_SIZE


def fault_text(exc: Exception) -> str:
    if isinstance(exc, xmlrpc.client.Fault):
        lines = [l for l in exc.faultString.strip().splitlines() if l.strip()]
        return lines[-1] if lines else exc.faultString
    return str(exc)


def list_databases(url: str) -> list[str]:
    """Database names on an Odoo server ([] if the server hides the list)."""
    req = urllib.request.Request(
        f"{url.rstrip('/')}/web/database/list",
        data=json.dumps({"jsonrpc": "2.0", "method": "call", "params": {}}).encode(),
        headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            result = json.loads(resp.read().decode()).get("result")
        return [d for d in result if isinstance(d, str)] if isinstance(result, list) else []
    except Exception:
        return []

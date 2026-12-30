"""FastMCP server exposing read-only Outlook.com mail tools via Microsoft Graph."""

from __future__ import annotations

import logging
import os
import re
from concurrent.futures import ThreadPoolExecutor
from typing import Any
from urllib.parse import quote

import httpx
from mcp.server.fastmcp import FastMCP

from .auth import get_access_token

GRAPH_BASE = "https://graph.microsoft.com/v1.0"

mcp = FastMCP("outlook-personal-mcp")


# HTTPX info logs otherwise include search terms and message IDs.
logging.getLogger("httpx").setLevel(logging.WARNING)
NOTES_ENABLED = os.getenv("OUTLOOK_MCP_ENABLE_NOTES", "").strip().lower() == "true"
_CLASS = "String 0x001A"
_EXPAND = f"singleValueExtendedProperties($filter=id eq '{_CLASS}')"
_SUMMARY = "id,subject,from,receivedDateTime,isRead,hasAttachments,bodyPreview,webLink"


def _graph_get(path: str, params: dict[str, Any] | None = None) -> dict:
    token = get_access_token()
    resp = httpx.get(
        f"{GRAPH_BASE}{path}",
        headers={"Authorization": f"Bearer {token}"},
        params=params,
        timeout=30,
    )
    if resp.status_code == 401:
        raise RuntimeError(
            "Outlook rejected the access token (401). Try re-running `uv run outlook-personal-mcp-auth`."
        )
    if resp.status_code >= 400:
        raise RuntimeError(f"Graph API error ({resp.status_code})")
    return resp.json()


def _fmt_message(m: dict) -> dict:
    return {
        "id": m.get("id"),
        "subject": m.get("subject"),
        "from": (m.get("from") or {}).get("emailAddress", {}).get("address"),
        "received": m.get("receivedDateTime"),
        "isRead": m.get("isRead"),
        "hasAttachments": m.get("hasAttachments"),
        "preview": m.get("bodyPreview"),
        "webLink": m.get("webLink"),
    }


def _matches(item: dict, notes: bool) -> bool:
    props = item.get("singleValueExtendedProperties") or []
    classes = [str(p.get("value")).lower() for p in props
               if str(p.get("id")).lower() in {"string 0x1a", "string 0x001a"}]
    if len(classes) != 1:
        return False
    cls = classes[0]
    if notes:
        return NOTES_ENABLED and cls == "ipm.stickynote"
    return cls == "ipm.note" or cls.startswith(("ipm.note.", "ipm.schedule.meeting."))


def _path(item_id: str) -> str:
    if not re.fullmatch(r"[A-Za-z0-9_+=/-]+", item_id):
        raise ValueError("Invalid Outlook ID")
    return "/me/messages/" + quote(item_id, safe="")


def _checked(item_id: str, notes: bool, fields: str) -> dict:
    path = _path(item_id)
    meta = _graph_get(path, {"$select": "id", "$expand": _EXPAND})
    if not _matches(meta, notes):
        raise ValueError("Item unavailable for this tool")
    item = _graph_get(path, {"$select": fields, "$expand": _EXPAND})
    if item.get("id") != meta.get("id") or not _matches(item, notes):
        raise ValueError("Item changed or unavailable")
    return item


def _search(query: str, limit: int, notes: bool) -> list[dict]:
    # Graph search ignores the requested message-class expansion on some accounts.
    hits = _graph_get("/me/messages", {"$search": f'"{query}"', "$select": "id",
                                      "$top": min(50, max(10, limit * 2))})

    def resolve(hit: dict):
        try:
            fields = "id,lastModifiedDateTime" if notes else _SUMMARY
            item = _checked(hit["id"], notes, fields)
        except ValueError:
            return None
        return _note_summary(item) if notes else _fmt_message(item)

    results = []
    rows = hits.get("value", [])
    with ThreadPoolExecutor(max_workers=4) as pool:
        for start in range(0, len(rows), 4):
            results.extend(x for x in pool.map(resolve, rows[start:start+4]) if x)
            if len(results) >= limit:
                break
    return results[:limit]


def _note_summary(item: dict) -> dict:
    return {"id": item["id"], "modified": item.get("lastModifiedDateTime")}


@mcp.tool()
def search_mail(query: str, max_results: int = 15) -> list[dict]:
    """Search the Outlook mailbox for messages matching a free-text query.

    Searches across subject, body, sender and recipients (Graph $search). Returns
    message summaries; use get_message with an id to read full content.

    Args:
        query: Free-text search, e.g. 'movie tickets' or 'Cinemark confirmation'.
        max_results: Max messages to return (1-50).
    """
    max_results = max(1, min(max_results, 50))
    return _search(query, max_results, False)


@mcp.tool()
def list_recent_mail(max_results: int = 15, unread_only: bool = False) -> list[dict]:
    """List the most recent messages in the inbox, newest first.

    Args:
        max_results: Max messages to return (1-50).
        unread_only: If true, only return unread messages.
    """
    max_results = max(1, min(max_results, 50))
    params: dict[str, Any] = {
        "$top": max_results,
        "$orderby": "receivedDateTime desc",
        "$select": _SUMMARY,
        "$expand": _EXPAND,
    }
    if unread_only:
        params["$filter"] = "isRead eq false"
    data = _graph_get("/me/mailFolders/inbox/messages", params=params)
    return [_fmt_message(m) for m in data.get("value", []) if _matches(m, False)]


@mcp.tool()
def get_message(message_id: str) -> dict:
    """Fetch the full content of a single message by its id.

    Args:
        message_id: The message id returned by search_mail or list_recent_mail.
    """
    m = _checked(message_id, False, "id,subject,from,toRecipients,ccRecipients,"
                 "receivedDateTime,isRead,hasAttachments,body,webLink")
    out = _fmt_message(m)
    out["to"] = [r.get("emailAddress", {}).get("address") for r in m.get("toRecipients", [])]
    out["cc"] = [r.get("emailAddress", {}).get("address") for r in m.get("ccRecipients", [])]
    body = m.get("body") or {}
    out["bodyContentType"] = body.get("contentType")
    out["body"] = body.get("content")
    return out


if NOTES_ENABLED:
    @mcp.tool()
    def search_notes(query: str, max_results: int = 15) -> list[dict]:
        """Search synced Sticky Notes. Return only IDs and modification times."""
        return _search(query, max(1, min(max_results, 50)), True)

    @mcp.tool()
    def list_notes(max_results: int = 15) -> list[dict]:
        """List synced Sticky Note IDs and modification times without previews."""
        data = _graph_get("/me/messages", {
            "$filter": f"singleValueExtendedProperties/any(ep:ep/id eq '{_CLASS}' "
                       "and ep/value eq 'IPM.StickyNote')",
            "$select": "id,lastModifiedDateTime",
            "$expand": _EXPAND,
            "$top": max(1, min(max_results, 50)),
        })
        return [_note_summary(m) for m in data.get("value", []) if _matches(m, True)]

    @mcp.tool()
    def get_note(note_id: str) -> dict:
        """Read one synced Sticky Note. Its body may contain sensitive information."""
        item = _checked(note_id, True, "id,lastModifiedDateTime,body")
        body = item.get("body") or {}
        return {**_note_summary(item), "body": body.get("content"),
                "bodyContentType": body.get("contentType")}


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()

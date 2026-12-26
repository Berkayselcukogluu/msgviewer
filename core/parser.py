"""Outlook .msg parsing and formatting helpers."""

import logging
import os

import extract_msg

from .html_adapter import decode_bytes

logger = logging.getLogger(__name__)


def format_size(size_bytes: int) -> str:
    if size_bytes < 1024:
        return f"{size_bytes} B"
    if size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    return f"{size_bytes / (1024 * 1024):.1f} MB"


def parse_msg(source_path: str, cache_entry: dict | None = None) -> dict:
    """Parse an Outlook .msg file and return its structured representation."""
    original_path = cache_entry["original_path"] if cache_entry else source_path
    filename = cache_entry["filename"] if cache_entry else os.path.basename(source_path)
    cached_path = cache_entry["cached_path"] if cache_entry else source_path
    file_hash = cache_entry["hash"] if cache_entry else ""

    try:
        with extract_msg.openMsg(cached_path) as msg:
            body_html = getattr(msg, "htmlBody", None)
            body_plain = getattr(msg, "body", None) or ""

            if isinstance(body_html, bytes):
                body_html = decode_bytes(body_html)
            if isinstance(body_plain, bytes):
                body_plain = decode_bytes(body_plain)

            recipients = []
            try:
                for r in msg.recipients or []:
                    name = getattr(r, "name", "") or ""
                    addr = getattr(r, "email", "") or ""
                    recipients.append(f"{name} <{addr}>".strip(" <>") if name else addr)
            except Exception as exc:
                logger.debug("Could not inspect recipients for %s: %s", filename, exc)

            to_str = getattr(msg, "to", "") or ", ".join(recipients)
            cc_str = getattr(msg, "cc", "") or ""
            bcc_str = getattr(msg, "bcc", "") or ""

            attachments = []
            try:
                for att in msg.attachments or []:
                    name = (
                        getattr(att, "longFilename", None)
                        or getattr(att, "shortFilename", None)
                        or "attachment"
                    )
                    data = getattr(att, "data", None) or b""
                    if isinstance(data, str):
                        data = data.encode("utf-8")
                    attachments.append({"name": name, "data": data, "size": len(data)})
            except Exception as exc:
                logger.warning("Could not read attachments for %s: %s", filename, exc)

            date_val = getattr(msg, "date", None)
            date_str = ""
            if date_val:
                try:
                    date_str = (
                        date_val.strftime("%Y-%m-%d %H:%M")
                        if hasattr(date_val, "strftime")
                        else str(date_val)
                    )
                except Exception:
                    date_str = str(date_val)

            return {
                "hash": file_hash,
                "filepath": original_path,
                "cached_path": cached_path,
                "filename": filename,
                "subject": getattr(msg, "subject", "") or "(No Subject)",
                "sender": getattr(msg, "sender", "") or "",
                "to": to_str or "",
                "cc": cc_str,
                "bcc": bcc_str,
                "date": date_str,
                "body_html": body_html,
                "body_plain": body_plain,
                "attachments": attachments,
                "error": None,
            }
    except Exception as exc:
        logger.warning("Failed to parse MSG file %s: %s", cached_path, exc)
        return {
            "hash": file_hash,
            "filepath": original_path,
            "cached_path": cached_path,
            "filename": filename,
            "subject": filename,
            "sender": "",
            "to": "",
            "cc": "",
            "bcc": "",
            "date": "",
            "body_html": None,
            "body_plain": "",
            "attachments": [],
            "error": str(exc),
        }

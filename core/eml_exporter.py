"""RFC 5322 / RFC 2047 compliant EML export using Python's email.message.EmailMessage."""

from datetime import datetime
from email.message import EmailMessage
from email.utils import format_datetime
import mimetypes
import re


def _clean_header(value: str) -> str:
    """Strip CR/LF characters to prevent email header injection."""
    return re.sub(r"[\r\n]+", " ", (value or "")).strip()


def _format_eml_date(raw_date: str) -> str:
    cleaned = _clean_header(raw_date)
    if not cleaned:
        return ""
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S"):
        try:
            dt = datetime.strptime(cleaned, fmt)
            return format_datetime(dt)
        except ValueError:
            continue
    return cleaned


def msg_to_eml(msg_data: dict) -> str:
    """Convert a parsed MSG dictionary into a standards-compliant RFC 5322 EML string."""
    eml = EmailMessage()

    sender = _clean_header(msg_data.get("sender", ""))
    to_header = _clean_header(msg_data.get("to", ""))
    cc_header = _clean_header(msg_data.get("cc", ""))
    subject = _clean_header(msg_data.get("subject", ""))
    date_header = _format_eml_date(msg_data.get("date", ""))

    if sender:
        eml["From"] = sender
    if to_header:
        eml["To"] = to_header
    if cc_header:
        eml["Cc"] = cc_header
    eml["Subject"] = subject
    if date_header:
        eml["Date"] = date_header

    body_plain = msg_data.get("body_plain") or ""
    body_html = msg_data.get("body_html")

    if body_html:
        eml.set_content(body_plain or "(HTML email)", subtype="plain", charset="utf-8")
        eml.add_alternative(body_html, subtype="html", charset="utf-8")
    else:
        eml.set_content(body_plain, subtype="plain", charset="utf-8")

    for att in msg_data.get("attachments") or []:
        filename = _clean_header(att.get("name", "attachment")) or "attachment"
        data = att.get("data") or b""
        if isinstance(data, str):
            data = data.encode("utf-8")
        ctype, _ = mimetypes.guess_type(filename)
        if ctype and "/" in ctype:
            maintype, subtype = ctype.split("/", 1)
        else:
            maintype, subtype = "application", "octet-stream"
        eml.add_attachment(data, maintype=maintype, subtype=subtype, filename=filename)

    return eml.as_string()

"""Core offline processing modules for MSG Viewer."""

from .cache import MessageCache
from .eml_exporter import msg_to_eml
from .html_adapter import adapt_html_for_dark_mode, decode_bytes
from .parser import format_size, parse_msg

__all__ = [
    "MessageCache",
    "adapt_html_for_dark_mode",
    "decode_bytes",
    "format_size",
    "msg_to_eml",
    "parse_msg",
]

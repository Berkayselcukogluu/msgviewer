"""Byte decoding and dark-mode HTML normalization for Outlook .msg bodies."""

import re

TEXT_PRIMARY = "#ffffff"
ACCENT_HOVER = "#6ba3ff"

SYSTEM_DARK_COLORS = {
    "windowtext",
    "buttontext",
    "captiontext",
    "infotext",
    "menutext",
    "threaddarkshadow",
    "initial",
    "inherit",
    "currentcolor",
}

NAMED_COLORS = {
    "black": (0, 0, 0),
    "white": (255, 255, 255),
    "gray": (128, 128, 128),
    "grey": (128, 128, 128),
    "darkgray": (169, 169, 169),
    "dimgray": (105, 105, 105),
    "navy": (0, 0, 128),
    "blue": (0, 0, 255),
    "darkblue": (0, 0, 139),
    "green": (0, 128, 0),
    "darkgreen": (0, 100, 0),
    "red": (255, 0, 0),
    "darkred": (139, 0, 0),
    "maroon": (128, 0, 0),
    "purple": (128, 0, 128),
    "teal": (0, 128, 128),
    "silver": (192, 192, 192),
    "lightgray": (211, 211, 211),
    "yellow": (255, 255, 0),
    "cyan": (0, 255, 255),
}


def decode_bytes(data: bytes) -> str:
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16", errors="replace")
    if data.startswith(b"\xef\xbb\xbf"):
        return data.decode("utf-8-sig", errors="replace")

    meta_charset = None
    match = re.search(rb'charset\s*=\s*["\']?([a-zA-Z0-9._-]+)', data[:2048], flags=re.IGNORECASE)
    if match:
        meta_charset = match.group(1).decode("ascii", errors="ignore")

    for enc in ("utf-8", meta_charset, "cp1254", "cp1252"):
        if not enc:
            continue
        try:
            return data.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue
    return data.decode("utf-8", errors="replace")


def parse_css_rgb(raw_color: str) -> tuple[int, int, int] | None:
    val = re.sub(r"!important", "", raw_color, flags=re.IGNORECASE).strip().lower()
    if not val or val in ("transparent", "none"):
        return None
    if val in SYSTEM_DARK_COLORS:
        return (0, 0, 0)
    if val in NAMED_COLORS:
        return NAMED_COLORS[val]

    rgb_match = re.match(r"rgba?\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})", val)
    if rgb_match:
        return (
            min(255, int(rgb_match.group(1))),
            min(255, int(rgb_match.group(2))),
            min(255, int(rgb_match.group(3))),
        )

    hex_match = re.fullmatch(r"#([0-9a-f]{3}|[0-9a-f]{6})", val)
    if hex_match:
        h = hex_match.group(1)
        if len(h) == 3:
            return (int(h[0] * 2, 16), int(h[1] * 2, 16), int(h[2] * 2, 16))
        return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

    return None


def _ensure_light_text_color(match: re.Match) -> str:
    raw_value = match.group(1)
    rgb = parse_css_rgb(raw_value)
    if rgb is None:
        return "color: #ffffff"
    luminance = (0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]) / 255.0
    if luminance < 0.62:
        return "color: #ffffff"
    return match.group(0)


def adapt_html_for_dark_mode(raw_html: str) -> str:
    """Sanitizes active tags and normalizes dark fonts / light backgrounds for dark UI readability."""
    html = re.sub(r"<(script|xml|iframe|object|embed)\b[^>]*>.*?</\1>", "", raw_html, flags=re.DOTALL | re.IGNORECASE)
    html = re.sub(r"\s+on[a-z]+\s*=\s*(?:\"[^\"]*\"|'[^']*'|[^\s>]+)", "", html, flags=re.IGNORECASE)

    # Strip legacy HTML color/background attributes on layout and text elements
    html = re.sub(
        r"<(?:body|table|tr|td|th|div|p|span)\b[^>]*>",
        lambda m: re.sub(
            r"""\s+\b(?:bgcolor|text|link|vlink|alink)\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)""",
            "",
            m.group(0),
            flags=re.IGNORECASE,
        ),
        html,
        flags=re.IGNORECASE,
    )
    html = re.sub(
        r"(<font\b[^>]*?)\bcolor\s*=\s*(?:\"[^\"]*\"|'[^']*'|[^\s>]+)",
        r'\1color="#ffffff"',
        html,
        flags=re.IGNORECASE,
    )

    def _transform_css(css_text: str) -> str:
        css_text = re.sub(
            r"(?<![-\w])background(?:-color)?\s*:\s*[^;}\"']+",
            "background-color: transparent",
            css_text,
            flags=re.IGNORECASE,
        )
        css_text = re.sub(
            r"(?<![-\w])color\s*:\s*([^;}\"']+)",
            _ensure_light_text_color,
            css_text,
            flags=re.IGNORECASE,
        )
        return css_text

    html = re.sub(
        r"(<style[^>]*>)(.*?)(</style>)",
        lambda m: m.group(1) + _transform_css(m.group(2)) + m.group(3),
        html,
        flags=re.DOTALL | re.IGNORECASE,
    )
    html = re.sub(
        r'(\bstyle\s*=\s*)(["\'])(.*?)\2',
        lambda m: m.group(1) + m.group(2) + _transform_css(m.group(3)) + m.group(2),
        html,
        flags=re.DOTALL | re.IGNORECASE,
    )

    dark_override_css = (
        f"<style>"
        f"body, table, tr, td, th, div, p, span, li, ul, ol, font {{"
        f" background-color: transparent; color: {TEXT_PRIMARY};"
        f" font-family: 'Segoe UI', sans-serif; font-size: 13px; }}"
        f"a, a:link, a:visited, span.MsoHyperlink, span.MsoHyperlinkFollowed {{"
        f" color: {ACCENT_HOVER}; }}"
        f"</style>"
    )

    if re.search(r"</head>", html, flags=re.IGNORECASE):
        html = re.sub(r"</head>", dark_override_css + "</head>", html, count=1, flags=re.IGNORECASE)
    else:
        html = dark_override_css + html

    return html

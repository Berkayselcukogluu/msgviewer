"""Unit tests for MSG Viewer core modules."""

import email
from email.header import decode_header, make_header
from pathlib import Path
import tempfile
import unittest

from core.cache import MessageCache
from core.eml_exporter import msg_to_eml
from core.html_adapter import adapt_html_for_dark_mode, decode_bytes
from core.parser import format_size


class TestMessageCache(unittest.TestCase):
    def test_store_deduplicate_remove_and_clear(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            cache = MessageCache(cache_root=tmp_path / "cache")
            sample = tmp_path / "sample.msg"
            sample.write_bytes(b"fake-msg-content-123")

            entry1 = cache.store(str(sample))
            entry2 = cache.store(str(sample))
            self.assertEqual(entry1["hash"], entry2["hash"])
            self.assertEqual(len(cache.list_entries()), 1)

            cache.remove(entry1["hash"])
            self.assertEqual(len(cache.list_entries()), 0)

            cache.store(str(sample))
            cache.clear()
            self.assertEqual(len(cache.list_entries()), 0)


class TestEmlExporter(unittest.TestCase):
    def test_utf8_headers_attachments_and_header_injection_sanitization(self):
        msg_data = {
            "sender": "berkay@example.com",
            "to": "team@example.com",
            "cc": "",
            "subject": "Toplantı Özeti\r\nBcc: attacker@evil.com",
            "date": "2026-12-05 14:30",
            "body_plain": "Merhaba dünya",
            "body_html": "<p>Merhaba <b>dünya</b></p>",
            "attachments": [{"name": "rapor.txt", "data": b"hello attachment", "size": 16}],
        }

        raw_eml = msg_to_eml(msg_data)
        parsed = email.message_from_string(raw_eml)

        # Injected Bcc header must NOT become a separate email header
        self.assertIsNone(parsed.get("Bcc"))
        decoded_subject = str(make_header(decode_header(parsed["Subject"])))
        self.assertIn("Toplantı Özeti", decoded_subject)
        self.assertNotIn("\n", decoded_subject)

        attachments = [
            (part.get_filename(), part.get_payload(decode=True))
            for part in parsed.walk()
            if part.get_content_disposition() == "attachment"
        ]
        self.assertEqual(attachments, [("rapor.txt", b"hello attachment")])


class TestHtmlAdapterAndHelpers(unittest.TestCase):
    def test_dark_mode_strips_scripts_and_lightens_dark_colors(self):
        raw = (
            '<html><body bgcolor="#ffffff">'
            '<p style="color: #000000; background-color: white;" onclick="evil()">Hello</p>'
            '<script>alert("xss")</script>'
            "</body></html>"
        )
        adapted = adapt_html_for_dark_mode(raw)
        self.assertNotIn("<script>", adapted.lower())
        self.assertNotIn("onclick=", adapted.lower())
        self.assertIn("color: #ffffff", adapted.lower())
        self.assertIn("background-color: transparent", adapted.lower())

    def test_decode_bytes_encodings(self):
        self.assertEqual(decode_bytes("Türkçe".encode("utf-8")), "Türkçe")
        self.assertEqual(decode_bytes("Türkçe".encode("utf-16")), "Türkçe")
        self.assertEqual(decode_bytes("Şeker".encode("cp1254")), "Şeker")

    def test_format_size(self):
        self.assertEqual(format_size(500), "500 B")
        self.assertEqual(format_size(2048), "2.0 KB")
        self.assertEqual(format_size(2 * 1024 * 1024), "2.0 MB")


if __name__ == "__main__":
    unittest.main()

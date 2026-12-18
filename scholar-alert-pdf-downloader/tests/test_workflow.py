"""Offline tests. Run with python -B -m unittest discover -s tests -v."""

from __future__ import annotations

import io
import json
import sys
import tempfile
import time
import unittest
from email.message import EmailMessage
from pathlib import Path
from unittest.mock import Mock, patch
from urllib.error import HTTPError
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import scholar_pdf_workflow as cli
from scholar_alerts import import_alerts, parse_body
from scholar_download import download_pdf_http, find_new_pdf, is_pdf
from scholar_queue import build_queue
from scholar_routes import (
    candidate_urls,
    check_public,
    pdf_routes,
    publisher,
    target_url,
)
from scholar_workbook import (
    LINK,
    STATUS,
    TITLE,
    backup_path,
    create_workbook,
    load_records,
    write_records,
)

PDF = b"%PDF-1.7\n1 0 obj\n<<>>\nendobj\n%%EOF\n"
URL = "https://example.org/paper.pdf"


class TempCase(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.book = self.root / "论文.xlsx"
        self.pdf = self.root / "paper.pdf"
        self.html = self.root / "queue.html"
        self.queue = self.root / "queue.json"

    def run_cli(self, cmd, *args):
        return cli.run(cli.parser_for_cli().parse_args([cmd, str(self.book), *map(str, args)]))

    def make(self, *urls):
        create_workbook(self.book, [{TITLE: f"论文 <{i}>", LINK: url} for i, url in enumerate(urls)])

    def records(self):
        return load_records(self.book)[1]


class Alerts(TempCase):
    def test_eml_markdown_and_structured_dedup(self):
        msg = EmailMessage()
        msg.set_content("plain text")
        msg.add_alternative(
            """<h3><a href="https://scholar.google.com/scholar_url?url=https%3A%2F%2Farxiv.org%2Fabs%2F1234.56789&amp;hl=zh"><b>水</b> &amp; 冰</a></h3>
          <div>张三 - Journal of Ice, 2025 - example.org</div>
          <a href="https://scholar.google.com/scholar?q=test">More</a>""",
            subtype="html",
        )
        eml = self.root / "mail.eml"
        eml.write_bytes(msg.as_bytes())
        md = self.root / "body.md"
        md.write_text(
            "[Ice](https://arxiv.org/pdf/1234.56789.pdf)\nA - B, 2025\n"
            "[X](https://doi.org/10.1234/test(1))\nA - C, 2025",
            encoding="utf-8",
        )
        data = self.root / "rows.json"
        data.write_text(
            json.dumps(
                [
                    {"标题": "x", "链接": "https://link.springer.com/article/10.1234/Test(1)"},
                    {"Title": "invalid", "Link": "file:///x"},
                ]
            ),
            encoding="utf-8",
        )
        info = import_alerts([eml, md, data], self.book)
        self.assertEqual((info["papers"], info["duplicates"], info["invalid_records"]), (2, 2, 1))
        a, b = self.records()
        self.assertEqual((a[TITLE], a["作者"], a["期刊"]), ("水 & 冰", "张三", "Journal of Ice"))
        self.assertEqual(b["_publisher"], "Springer")
        with self.assertRaises(FileExistsError):
            import_alerts([md], self.book)

    def test_plain_body(self):
        rows = list(parse_body("[Study](https://example.org/paper?a=1&amp;b=2)\nA, B – Nature, 2024"))
        self.assertEqual(rows[0][LINK], "https://example.org/paper?a=1&b=2")
        self.assertEqual(rows[0]["期刊"], "Nature")

    def test_linked_authors(self):
        body = '<h3><a href="https://example.org/a">Study</a></h3><div><a href="https://scholar.google.com/citations?user=X">林</a>, Yu - Nature, 2024</div>'
        (row,) = parse_body(body)
        self.assertEqual(row["作者"], "林, Yu")

    def test_qq_like_messages_after_agent_selection(self):
        # Connector-independent examples, not a claim about a vendor's field names.
        data = self.root / "qq.json"
        messages = [
            {"正文": "水资源变化\n<https://example.org/water.pdf>\n王明 - 水科学进展, 2025"},
            {
                "text": "邮件摘要",
                "html": "<a href='https://example.org/water.pdf'>水资源变化</a><br>王明 - 水科学进展, 2025",
            },
            {"snippet": "只有搜索摘要"},
            {"邮件正文": "冰川研究 https://example.org/ice.pdf\n李丽 - 冰川冻土, 2026"},
        ]
        data.write_text(json.dumps({"messages": messages}), encoding="utf8")
        args = cli.parser_for_cli().parse_args(["import-alerts", str(data), "--out", str(self.book)])
        info = cli.run(args)
        self.assertEqual((info["papers"], info["duplicates"]), (2, 1))
        self.assertEqual([m["recognized"] for m in info["inputs"][0]["messages"]], [1, 1, 0, 1])
        self.assertEqual([r[TITLE] for r in self.records()], ["水资源变化", "冰川研究"])

    def test_nested_body_and_alternate_text(self):
        data = self.root / "mail.json"
        data.write_text(
            json.dumps(
                {
                    "messages": [
                        {
                            "body": {
                                "contentType": "html",
                                "content": "<a href='https://example.org/a'>Study</a><br>A - Nature, 2025",
                            }
                        },
                        {
                            "html": "<p>summary</p>",
                            "body": "[Water](https://example.org/b)\nB - Science, 2024",
                        },
                        {"Title": "Ice", "Link": "https://example.org/c"},
                    ]
                }
            ),
            encoding="utf8",
        )
        self.assertEqual(import_alerts([data], self.book)["papers"], 3)

    def test_headers_only_no_false_success(self):
        data = self.root / "mail.json"
        data.write_text(
            json.dumps(
                {
                    "messages": [
                        {
                            "subject": "Google Scholar",
                            "snippet": "Preview only",
                            "title": "Alert",
                            "url": "https://mail.qq.com/message/1",
                        }
                    ]
                }
            )
        )
        with self.assertRaisesRegex(ValueError, "full messages"):
            import_alerts([data], self.book)
        self.assertFalse(self.book.exists())

    def test_empty_rejected(self):
        data = self.root / "bad.txt"
        data.write_text("no links")
        with self.assertRaises(ValueError):
            import_alerts([data], self.book)
        self.assertFalse(self.book.exists())


class Routes(unittest.TestCase):
    def test_filter_and_unwrap(self):
        for raw in (
            "javascript:alert(1)",
            "file:///x",
            "https://a@arxiv.org/x",
            "https://127.0.0.1/x",
            "http://[::1]/",
            "https://a.local/x",
            "https://scholar.google.com/scholar_url?url=file:///x",
        ):
            self.assertFalse(target_url(raw), raw)
        self.assertNotEqual(publisher("https://notarxiv.org/abs/1"), "arXiv")
        self.assertNotEqual(publisher("https://arxiv.org.example.org/abs/1"), "arXiv")
        with patch("scholar_routes.socket.getaddrinfo", return_value=[(0, 0, 0, 0, ("10.0.0.2", 80))]):
            with self.assertRaises(ValueError):
                check_public(URL)

    def test_known_routes(self):
        for url, suffix in (
            ("arxiv.org/abs/1234.5678v2?utm_source=x", "/pdf/1234.5678v2"),
            ("www.mdpi.com/2072-4292/18/10/1515?version=2", "/remotesensing-18-01515.pdf"),
            (
                "www.sciencedirect.com/science/article/pii/S1?via=foo",
                "/S1/pdfft?isDTMRedir=true&download=true",
            ),
            ("www.science.org/doi/full/10.1234/test?q=1", "/doi/pdf/10.1234/test?download=true"),
            ("onlinelibrary.wiley.com/doi/abs/10.1234/t", "/doi/pdf/10.1234/t"),
            ("nhess.copernicus.org/articles/5/1/2024/", "nhess-5-1-2024.pdf"),
            ("egusphere.copernicus.org/preprints/2024/egusphere-2024-1/", "egusphere-2024-1.pdf"),
            ("www.tandfonline.com/doi/full/10.1234/t", "/doi/pdf/10.1234/t"),
            ("link.springer.com/article/10.1234/abc?x=1", "/content/pdf/10.1234/abc.pdf"),
        ):
            with self.subTest(url=url):
                self.assertTrue(pdf_routes("https://" + url)[0].endswith(suffix))
        self.assertEqual(pdf_routes(URL + "?key=1"), [URL + "?key=1"])
        self.assertEqual(candidate_urls("https://researchgate.net/file.pdf"), [])


class Workbook(TempCase):
    def test_queue_pending_escape_backup_and_requeue(self):
        self.make(URL, "https://researchgate.net/x")
        before = self.book.read_bytes()
        build_queue(self.book, self.html, self.queue)
        self.assertEqual(len(json.loads(self.queue.read_text(encoding="utf-8"))), 2)
        self.assertIn("论文 &lt;0&gt;", self.html.read_text(encoding="utf-8"))
        self.pdf.write_bytes(PDF)
        self.run_cli("mark", "--row", 2, "--pdf", self.pdf, "--json-out", self.queue)
        self.assertEqual(len(json.loads(self.queue.read_text(encoding="utf-8"))), 1)
        self.run_cli("mark-researchgate")
        self.assertEqual(backup_path(self.book).read_bytes(), before)
        self.assertEqual(self.run_cli("mark-researchgate")["marked_researchgate"], 0)
        self.pdf.write_bytes(PDF[:-8])
        self.assertEqual(self.run_cli("audit", "--download-dir", self.root)["requeued"], 0)
        self.assertTrue(self.records()[0][STATUS].startswith("成功"))
        self.assertEqual(self.run_cli("audit", "--download-dir", self.root, "--repair")["requeued"], 1)
        self.assertTrue(self.records()[0][STATUS].startswith("失败"))

    def test_queue_does_not_render_active_content(self):
        create_workbook(self.book, [{TITLE: "<script>alert(1)</script>", LINK: URL}])
        self.run_cli("queue", "--out", self.html)
        self.assertNotIn("<script>alert(1)</script>", self.html.read_text(encoding="utf-8"))
        with self.assertRaises(ValueError):
            self.run_cli("queue", "--out", self.book)
        self.assertEqual(len(self.records()), 1)

    def test_audit_duplicate_and_missing(self):
        self.make(URL, URL, URL)
        self.pdf.write_bytes(PDF)
        for i in (2, 3):
            self.run_cli("mark", "--row", i, "--pdf", self.pdf)
        self.run_cli("mark", "--row", 4, "--status", "成功: ../x.pdf")
        audit = self.run_cli("audit", "--download-dir", self.root)
        self.assertEqual((audit["verified"], len(audit["issues"])), (1, 2))

    def test_stale_write_rejected(self):
        self.make(URL)
        book, rows = load_records(self.book)
        self.run_cli("mark", "--row", 2, "--status", "失败: changed externally")
        rows[0][STATUS] = "失败: stale"
        with self.assertRaises(ValueError):
            write_records(self.book, book, rows)
        self.assertIn("externally", self.records()[0][STATUS])

    def test_shared_strings_formula_no_rels_extra_columns_and_sparse_rows(self):
        self.make(URL)
        with ZipFile(self.book) as source:
            parts = {n: source.read(n) for n in source.namelist() if not n.endswith("sheet1.xml.rels")}
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        parts["xl/sharedStrings.xml"] = (
            f"<sst {ns}><si><t>Title</t></si><si><r><t>热</t></r><r><t>带</t></r></si></sst>".encode()
        )
        parts["xl/worksheets/sheet1.xml"] = f"""<worksheet {ns}><dimension ref="A1:D7"/><sheetData>
          <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is><t>Link</t></is></c>
          <c r="C1" t="inlineStr"><is><t>Status</t></is></c></row>
          <row r="7"><c r="A7" t="s"><v>1</v></c>
          <c r="B7"><f>HYPERLINK("{URL}","PDF")</f></c>
          <c r="C7" t="inlineStr"><is><t>Peer review</t></is></c>
          <c r="D7"><f>1+2</f><v>3</v></c></row></sheetData></worksheet>""".encode()
        with ZipFile(self.book, "w") as output:
            for k, v in parts.items():
                output.writestr(k, v)
        self.run_cli("mark", "--row", 7, "--status", "失败: check")
        (record,) = self.records()
        self.assertEqual((record[TITLE], record["_target_url"], record[STATUS]), ("热带", URL, "失败: check"))
        with ZipFile(self.book) as source:
            sheet = source.read("xl/worksheets/sheet1.xml")
        for expected in (b"Peer review", b"1+2", b"HYPERLINK", b"A1:E7", b'r="E7"'):
            self.assertIn(expected, sheet)


class Response(io.BytesIO):
    def __init__(self, body, status=200, **headers):
        super().__init__(body)
        self.headers = headers
        self.status = status

    def geturl(self):
        return "https://example.org/page"


class Transfers(TempCase):
    def fetch(self, *responses, discover=False):
        opener = Mock()
        opener.open.side_effect = list(responses)
        with (
            patch("scholar_download.check_public"),
            patch("scholar_download.time.sleep"),
            patch("scholar_download.build_opener", return_value=opener),
        ):
            result = download_pdf_http(URL, self.pdf, 3, discover=discover)
        self.assertFalse(list(self.root.glob("*.part")))
        return result, opener.open

    def test_metadata_discovery(self):
        html = Response(
            b'<meta name="citation_pdf_url" content="/real.pdf">', **{"Content-Type": "text/html"}
        )
        result, calls = self.fetch(html, Response(PDF), discover=True)
        self.assertTrue(result[0])
        self.assertEqual(calls.call_args.args[0].full_url, "https://example.org/real.pdf")

    def test_reject_html_truncation_and_bad_range(self):
        for bad in (b"<html>Login</html>", PDF[:-6]):
            result, calls = self.fetch(Response(bad))
            self.assertFalse(result[0])
            self.assertEqual(calls.call_count, 1)
        first = Response(PDF[:15], **{"ETag": '"id"', "Content-Length": str(len(PDF))})
        result, _ = self.fetch(
            first, Response(PDF[15:], 206, **{"Content-Range": "bytes 1-8/9", "ETag": '"id"'})
        )
        self.assertFalse(result[0])
        self.assertFalse(self.pdf.exists())

    def test_resume_matching_range(self):
        first = Response(PDF[:15], **{"ETag": '"id"', "Content-Length": str(len(PDF))})
        remaining = Response(
            PDF[15:], 206, **{"ETag": '"id"', "Content-Range": f"bytes 15-{len(PDF) - 1}/{len(PDF)}"}
        )
        result, calls = self.fetch(first, remaining)
        self.assertTrue(result[0])
        self.assertEqual(calls.call_args.args[0].get_header("Range"), "bytes=15-")
        self.assertEqual(self.pdf.read_bytes(), PDF)

    def test_rate_limit_pauses_publisher(self):
        self.make(URL, URL, "https://arxiv.org/abs/1234.56789")
        with patch.object(cli, "download_pdf_http", return_value=(False, "HTTP 429")) as fetch:
            result = self.run_cli("download-public", "--download-dir", self.root)
            self.assertEqual(fetch.call_count, 2)
            self.assertEqual(len(result["rate_limited"]), 2)
            self.assertEqual(self.records()[1][STATUS], "")

    def test_permanent_error(self):
        for status in (403, 416, 429):
            result, calls = self.fetch(HTTPError(URL, status, "error", {}, io.BytesIO()))
            self.assertEqual(result, (False, f"HTTP {status}"))
            self.assertEqual(calls.call_count, 1)

    def test_mismatched_browser_stops_before_opening_tab(self):
        self.make("https://arxiv.org/abs/1234.56789")
        with patch.object(cli, "browser_attempt") as attempt:
            with self.assertRaises(ValueError):
                self.run_cli("download-open-access", "--download-dir", self.root)
            attempt.assert_not_called()
        self.assertFalse(backup_path(self.book).exists())

    def test_fresh_file_only(self):
        self.pdf.write_bytes(PDF)
        self.assertTrue(is_pdf(self.pdf))
        self.assertIsNone(find_new_pdf(self.root, {self.pdf}, time.monotonic() - 12, 15))
        (self.root / "b.pdf").write_bytes(PDF)
        with self.assertRaises(ValueError):
            find_new_pdf(self.root, set(), time.monotonic(), 2)

    def test_public_dry_run_then_resume(self):
        self.make(URL, URL)
        dest = self.root / "new"
        params = ("download-public", "--download-dir", dest, "--max-attempts", 1)

        def save(url, target, timeout, **kwargs):
            target.write_bytes(PDF)
            return True, ""

        with patch.object(cli, "download_pdf_http", side_effect=save) as request:
            self.assertEqual(len(self.run_cli(*params, "--dry-run")["plan"]), 1)
            self.assertFalse(dest.exists())
            self.assertFalse(backup_path(self.book).exists())
            self.assertEqual(self.run_cli(*params)["new_success"], 1)
            self.assertEqual(self.run_cli(*params)["new_success"], 1)
            self.assertEqual(self.run_cli(*params)["attempted"], 0)
            self.assertEqual(request.call_count, 2)

    def test_repaired_corrupt_file_is_preserved(self):
        self.make(URL)
        original = self.root / "01_论文 0.pdf"
        original.write_bytes(PDF)
        self.run_cli("mark", "--row", 2, "--pdf", original)
        original.write_bytes(b"damaged")
        self.run_cli("audit", "--download-dir", self.root, "--repair")

        def save(url, target, timeout, **kwargs):
            target.write_bytes(PDF)
            return True, ""

        with patch.object(cli, "download_pdf_http", side_effect=save):
            self.run_cli("download-public", "--download-dir", self.root)
        self.assertEqual(original.read_bytes(), b"damaged")
        self.assertEqual(self.run_cli("audit", "--download-dir", self.root)["verified"], 1)

    def test_saved_session_and_manual_stop(self):
        self.make(
            "https://www.sciencedirect.com/science/article/pii/S1",
            "https://www.sciencedirect.com/science/article/pii/S2",
            URL,
        )
        with (
            patch.object(cli, "require_session"),
            patch.object(cli, "browser_attempt", return_value=False) as attempt,
        ):
            info = self.run_cli(
                "download-publisher", "--publisher", "ScienceDirect / Elsevier", "--download-dir", self.root
            )
            self.assertEqual(info["attempted"], 1)
            self.assertTrue(attempt.call_args.kwargs["leave_open"])
            self.assertTrue(info["stopped"])
            self.assertEqual(self.records()[1][STATUS], "")

    def test_limit_and_no_overwrite(self):
        self.make(URL, URL)
        path = self.root / "01_论文 0.pdf"
        path.write_bytes(b"keep me")
        with patch.object(cli, "download_pdf_http", return_value=(False, "HTTP 403")) as request:
            result = self.run_cli("download-public", "--download-dir", self.root, "--max-attempts", 1)
            self.assertEqual(result["manual_intervention"], 1)
            self.assertEqual(request.call_count, 1)
            self.assertEqual(path.read_bytes(), b"keep me")


if __name__ == "__main__":
    unittest.main()

"""Bounded public downloads and local PDF checks. No browser credentials."""

from __future__ import annotations

import os
import re
import socket
import ssl
import tempfile
import time
from html.parser import HTMLParser
from http.client import HTTPException
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urljoin
from urllib.request import HTTPRedirectHandler, Request, build_opener

from scholar_routes import check_public, publisher, target_url

MAX_BYTES = 200 * 1024 * 1024
CHUNK_SIZE = 256 * 1024


def sanitize_filename(name: str, idx: int) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", name)
    cleaned = re.sub(r"\s+", " ", cleaned).strip().strip(".")
    # Leave space for the row prefix and a recovery suffix on byte-limited filesystems.
    cleaned = cleaned[:150].encode()[:210].decode(errors="ignore").rstrip(". ")
    return f"{idx:02d}_{cleaned or 'paper'}.pdf"


def is_pdf(path: Path) -> bool:
    """Fast structural sanity check, not a full PDF parser."""
    try:
        if path.is_symlink() or not path.is_file():
            return False
        with path.open("rb") as stream:
            if not re.match(rb"%PDF-\d\.\d", stream.read(8)):
                return False
            size = stream.seek(0, os.SEEK_END)
            stream.seek(max(0, size - 4096))
            return stream.read().rstrip(b"\x00\t\n\r\f ").endswith(b"%%EOF")
    except OSError:
        return False


def install_pdf(source: Path, target: Path) -> None:
    """Publish a completed file in the same directory without overwriting existing data."""
    if source == target:
        return
    # Windows rename and POSIX link both fail if the destination appeared during download.
    if os.name == "nt":
        source.rename(target)
    else:
        os.link(source, target)
        source.unlink()


class PublicRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        check_public(newurl)
        return super().redirect_request(req, fp, code, msg, headers, newurl)


class CitationLinks(HTMLParser):
    def __init__(self):
        super().__init__()
        self.citation = self.alternate = ""

    def handle_starttag(self, tag, attrs):
        fields = {k: v or "" for k, v in attrs}
        if tag == "meta" and fields.get("name", "").lower() == "citation_pdf_url":
            self.citation = self.citation or fields.get("content", "")
        elif (
            tag == "link"
            and fields.get("type", "").lower() == "application/pdf"
            and "alternate" in fields.get("rel", "").lower().split()
        ):
            self.alternate = self.alternate or fields.get("href", "")


def discover_pdf(response):
    parser = CitationLinks()
    parser.feed(response.read(1024 * 1024).decode("utf-8", errors="replace"))
    raw = (parser.citation or parser.alternate).strip()
    if not raw:
        return ""
    url = target_url(urljoin(response.geturl(), raw))
    if publisher(url) == "ResearchGate" or url == response.geturl():
        return ""
    return url


def download_pdf_http(url: str, target: Path, timeout: int, *, discover=False) -> tuple[bool, str]:
    """Retry transient errors only. A byte range must refer to the same strong ETag."""
    target.parent.mkdir(parents=True, exist_ok=True)
    opener = build_opener(PublicRedirect())
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=".part", delete=False) as tmp:
        part = Path(tmp.name)
    etag = None
    try:
        for attempt in range(3):
            try:
                check_public(url)
                offset = part.stat().st_size if etag else 0
                headers = {
                    "User-Agent": "ScholarAlertPDF/2.0",
                    "Accept": "application/pdf,*/*;q=0.1",
                    "Accept-Encoding": "identity",
                }
                if offset:
                    headers.update({"Range": f"bytes={offset}-", "If-Range": etag})
                with opener.open(Request(url, headers=headers), timeout=timeout) as response:
                    h = response.headers
                    if discover and "text/html" in h.get("Content-Type", "").lower():
                        discovered = discover_pdf(response)
                        if discovered:
                            return download_pdf_http(discovered, target, timeout)
                        return False, "no PDF metadata on landing page"
                    length = int(h["Content-Length"]) if "Content-Length" in h else None
                    if response.status == 206:
                        bounds = re.fullmatch(r"bytes (\d+)-(\d+)/(\d+)", h.get("Content-Range", ""))
                        if (
                            not offset
                            or not bounds
                            or int(bounds[1]) != offset
                            or h.get("ETag") != etag
                            or int(bounds[2]) + 1 != int(bounds[3])
                        ):
                            return False, "invalid partial response"
                        length = int(bounds[3]) - offset
                    elif response.status == 200:
                        offset = 0
                        tag = h.get("ETag", "")
                        etag = tag if tag.startswith('"') else None
                    else:
                        return False, f"HTTP {response.status}"
                    if length is not None and (length <= 0 or offset + length > MAX_BYTES):
                        return False, "invalid or oversized PDF"
                    received = 0
                    deadline = time.monotonic() + timeout
                    with part.open("ab" if offset else "wb") as stream:
                        while True:
                            chunk = response.read(CHUNK_SIZE)
                            if not chunk:
                                break
                            if not offset and not received and not chunk.startswith(b"%PDF-"):
                                return False, "not a public PDF"
                            received += len(chunk)
                            if offset + received > MAX_BYTES:
                                return False, "PDF exceeds 200 MiB"
                            stream.write(chunk)
                            if time.monotonic() > deadline:
                                raise TimeoutError
                    if length is not None and received != length:
                        raise EOFError
                if not is_pdf(part):
                    return False, "invalid or incomplete PDF"
                install_pdf(part, target)
                return True, ""
            except HTTPError as exc:
                exc.close()
                reason = f"HTTP {exc.code}"
                if exc.code not in (408, 500, 502, 503, 504):
                    return False, reason
            except socket.gaierror:
                return False, "DNS lookup failed"
            except ValueError as exc:
                return False, f"invalid URL or response ({type(exc).__name__})"
            except (TimeoutError, URLError, HTTPException, EOFError, ConnectionError) as exc:
                if isinstance(getattr(exc, "reason", exc), ssl.SSLCertVerificationError):
                    return False, "TLS certificate verification failed"
                reason = "incomplete transfer" if isinstance(exc, EOFError) else type(exc).__name__
            if attempt < 2:
                time.sleep(2**attempt)
        return False, reason
    finally:
        part.unlink(missing_ok=True)


def current_pdfs(directory):
    return {p for p in directory.iterdir() if p.suffix.lower() == ".pdf"}


def find_new_pdf(directory, before, start, timeout):
    """Only claim one newly completed download. Stop on ambiguity or unfinished work."""
    deadline = start + timeout
    observed = None
    while time.monotonic() < deadline:
        partials = any(directory.glob("*.crdownload"))
        fresh = current_pdfs(directory) - before
        if len(fresh) > 1:
            raise ValueError("Multiple new PDFs. Match them manually before continuing.")
        if fresh and not partials:
            pdf = next(iter(fresh))
            stat = pdf.stat()
            signature = (pdf, stat.st_size, stat.st_mtime_ns)
            if signature == observed:
                if is_pdf(pdf):
                    return pdf
                raise ValueError("Browser produced an invalid or incomplete PDF")
            observed = signature
        if not partials and not fresh and time.monotonic() - start > 10:
            return None
        time.sleep(0.4)
    if any(directory.glob("*.crdownload")) or current_pdfs(directory) - before:
        raise ValueError("Download still in progress. Check the download folder before resuming.")
    return None

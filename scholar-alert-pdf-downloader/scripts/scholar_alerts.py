"""Import exported Scholar bodies without requiring mailbox credentials."""

from __future__ import annotations

import json
import re
import unicodedata
from email import policy
from email.parser import BytesParser
from html import unescape
from html.parser import HTMLParser
from urllib.parse import unquote, urlsplit

from scholar_routes import target_url
from scholar_workbook import AUTHORS, JOURNAL, LINK, TITLE, create_workbook


def compact(value):
    return " ".join(value.split())


class AlertHTML(HTMLParser):
    """Convert headings and metadata into separate lines, keeping nested link text."""

    def __init__(self):
        super().__init__()
        self.parts = []
        self.anchor = None
        self.ignore = False

    def handle_starttag(self, tag, attrs):
        if tag in ("style", "script"):
            self.ignore = True
        elif tag == "a":
            self.anchor = (dict(attrs).get("href") or "", [])
        elif tag in ("div", "p", "br", "tr", "h3", "li"):
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in ("style", "script"):
            self.ignore = False
        elif tag == "a" and self.anchor is not None:
            url, pieces = self.anchor
            text = compact("".join(pieces))
            if "/citations?" in url or url.startswith("/citations"):
                self.parts.append(text)
            else:
                self.parts.append(f"\n[{text}]({url})\n")
            self.anchor = None
        elif tag in ("div", "p", "tr", "h3", "li"):
            self.parts.append("\n")

    def handle_data(self, data):
        if not self.ignore:
            if self.anchor is not None:
                self.anchor[1].append(data)
            else:
                self.parts.append(data)


def parse_body(body):
    if re.search(r"<a\s[^>]*href\s*=", body, re.IGNORECASE):
        parser = AlertHTML()
        parser.feed(body)
        body = "".join(parser.parts)
    else:
        body = unescape(body)
    lines = [compact(s) for s in body.splitlines() if s.strip()]
    # Some mail clients flatten a title hyperlink into "Title <URL>" or two lines.
    for i, line in enumerate(lines):
        plain = re.fullmatch(r"(?:(.+?)\s+)?<?(https?://[^\s<>]+)>?", line, re.IGNORECASE)
        if plain:
            title = plain[1] or (lines[i - 1] if i else "")
            if not title or "://" in title or re.search(r"unsubscribe|退订|取消订阅", title, re.IGNORECASE):
                continue
            line = f"[{title}]({plain[2]})"
        link = re.search(r"\[(.+?)\]\(\s*<?(https?://[^\s]+?)>?\s*\)(?:\s*[*_]*$|\s+\[)", line, re.IGNORECASE)
        if not link:
            continue
        title = re.sub(r"^(?:\[(?:PDF|HTML|BOOK|图书)\]\s*)+", "", link[1].strip("* ")).strip()
        raw = link[2]
        url = target_url(raw)
        if not title or not url or title.casefold() in ("pdf", "html", "unsubscribe", "取消订阅", "查看全部"):
            continue
        metadata = lines[i + 1] if i + 1 < len(lines) else ""
        metadata = re.sub(
            r"\[([^\]]+)\]\(https?://scholar\.google\.[^/]+/citations\?[^)]+\)", r"\1", metadata
        )
        parts = re.split(r"\s+[-–—]\s+", metadata, maxsplit=2)
        if "](" in metadata or len(parts) < 2:
            if "/scholar_url?" not in raw:
                continue
            authors = journal = ""
        else:
            authors = parts[0]
            journal = re.sub(r",?\s+(?:19|20)\d{2}\b.*$", "", parts[1])
        yield {TITLE: title, AUTHORS: authors, JOURNAL: journal, LINK: url}


def structured_paper(fields):
    def get(*keys):
        return next((compact(fields[k]) for k in keys if isinstance(fields.get(k), str)), "")

    return {
        TITLE: get(TITLE, "title"),
        AUTHORS: get(AUTHORS, "authors", "author"),
        JOURNAL: get(JOURNAL, "journal"),
        LINK: target_url(get(LINK, "link", "url")),
    }


def message_papers(message):
    """Choose one complete representation per message, preferring linked HTML."""
    if isinstance(message, str):
        return list(parse_body(message))
    if not isinstance(message, dict):
        raise ValueError("Invalid message")
    fields = {k.casefold(): v for k, v in message.items()}
    for key in ("html", "htmlbody", "bodyhtml", "body", "正文", "邮件正文", "text", "content"):
        value = fields.get(key)
        if isinstance(value, dict):
            value = value.get("content")
        if isinstance(value, str) and value.strip():
            papers = list(parse_body(value))
            if papers:
                return papers
    if any(key in fields for key in ("snippet", "preview", "subject", "摘要", "主题")):
        return []
    paper = structured_paper(fields)
    if paper[TITLE] and paper[LINK]:
        return [paper]
    return []


def read_alert(path, reports=None):
    ext = path.suffix.lower()
    if ext == ".eml":
        msg = BytesParser(policy=policy.default).parsebytes(path.read_bytes())
        part = msg.get_body(preferencelist=("html", "plain"))
        if part is None:
            raise ValueError(f"No text body: {path}")
        yield from parse_body(part.get_content())
        return
    text = path.read_text(encoding="utf-8-sig")
    if ext != ".json":
        yield from parse_body(text)
        return
    data = json.loads(text)
    if isinstance(data, dict) and "messages" in data:
        if not isinstance(data["messages"], list):
            raise ValueError("Expected a messages array")
        for index, message in enumerate(data["messages"], 1):
            papers = message_papers(message)
            if reports is not None:
                reports.append({"index": index, "recognized": len(papers)})
            yield from papers
        return
    if isinstance(data, dict):
        data = data.get("papers", [data])
    if not isinstance(data, list):
        raise ValueError("Expected an array of messages or papers")
    for row in data:
        if isinstance(row, str):
            yield from parse_body(row)
        elif isinstance(row, dict):
            fields = {k.casefold(): v for k, v in row.items()}
            if any(
                k in fields for k in ("html", "body", "正文", "邮件正文", "text", "snippet", "subject")
            ) or not any(k in fields for k in (LINK, "link", "url")):
                yield from message_papers(row)
                continue

            yield structured_paper(fields)
        else:
            raise ValueError("Invalid message or paper")


def paper_key(paper):
    p = urlsplit(paper[LINK])
    path = unquote(p.path).rstrip("/")
    doi = re.search(r"(?:^|/)(10\.\d{4,9}/\S+)", path, re.IGNORECASE)
    if doi:
        return ("doi", doi[1].casefold().removesuffix(".pdf"))
    if p.hostname in ("arxiv.org", "www.arxiv.org") and re.match(r"^/(abs|pdf)/", path):
        return ("arxiv", path.split("/", 2)[2].removesuffix(".pdf"))
    title = compact(unicodedata.normalize("NFKC", paper[TITLE])).casefold()
    query = "&".join(q for q in p.query.split("&") if not q.lower().startswith(("utm_", "gclid=")))
    return (title, p.hostname, path, query)


def import_alerts(paths, out):
    unique = {}
    duplicates = rejected = 0
    empty_inputs = []
    recognized = []
    for path in paths:
        valid = 0
        messages = []
        for paper in read_alert(path, messages):
            if not paper[TITLE] or not paper[LINK]:
                rejected += 1
                continue
            valid += 1
            key = paper_key(paper)
            if key in unique:
                duplicates += 1
                old = unique[key]
                for k in (AUTHORS, JOURNAL):
                    old[k] = old[k] or paper[k]
                if urlsplit(old[LINK]).hostname in {"doi.org", "dx.doi.org"}:
                    old[LINK] = paper[LINK]
            else:
                unique[key] = paper
        info = {"path": str(path), "recognized": valid}
        if messages:
            info["messages"] = messages
        recognized.append(info)
        if not valid:
            empty_inputs.append(str(path))
    if not unique:
        raise ValueError(
            "No papers recognized. Fetch full messages with links instead of snippets, or provide structured JSON."
        )
    create_workbook(out, list(unique.values()))
    return {
        "papers": len(unique),
        "duplicates": duplicates,
        "invalid_records": rejected,
        "inputs_without_papers": empty_inputs,
        "inputs": recognized,
        "workbook": str(out.resolve()),
    }

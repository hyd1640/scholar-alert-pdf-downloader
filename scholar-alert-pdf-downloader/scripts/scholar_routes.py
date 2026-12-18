"""Normalize alert targets and derive publisher-specific PDF routes, offline."""

from __future__ import annotations

import ipaddress
import re
import socket
from urllib.parse import parse_qs, urlsplit, urlunsplit

NO_LOGIN_BROWSER_PUBLISHERS = {
    "MDPI",
    "arXiv",
    "Copernicus / EGUsphere",
    "Preprints",
    "Science",
    "Taylor & Francis",
}
SCIENCEDIRECT_PUBLISHER = "ScienceDirect / Elsevier"
SCIENCEDIRECT_MANUAL_REASON = "requires manual PDF click or human verification"

MDPI_ISSN_SLUGS = {
    "2072-4292": "remotesensing",
    "2624-795X": "geohazards",
}

MDPI_JOURNAL_SLUGS = {
    "acoustics": "acoustics",
    "actuators": "actuators",
    "administrative sciences": "admsci",
    "agriculture": "agriculture",
    "algorithms": "algorithms",
    "animals": "animals",
    "antibiotics": "antibiotics",
    "antioxidants": "antioxidants",
    "applied sciences": "applsci",
    "atmosphere": "atmosphere",
    "batteries": "batteries",
    "biomedicines": "biomedicines",
    "biosensors": "biosensors",
    "buildings": "buildings",
    "cancers": "cancers",
    "catalysts": "catalysts",
    "cells": "cells",
    "chemosensors": "chemosensors",
    "climate": "climate",
    "crystals": "crystals",
    "diagnostics": "diagnostics",
    "diversity": "diversity",
    "drugs and drug candidates": "ddc",
    "electronics": "electronics",
    "energies": "energies",
    "entropy": "entropy",
    "fermentation": "fermentation",
    "foods": "foods",
    "forests": "forests",
    "fractals and fractional": "fractals",
    "future internet": "fi",
    "games": "games",
    "gels": "gels",
    "genes": "genes",
    "geohazards": "geohazards",
    "geosciences": "geosciences",
    "healthcare": "healthcare",
    "horticulturae": "horticulturae",
    "humanities": "humanities",
    "insects": "insects",
    "international journal of molecular sciences": "ijms",
    "journal of clinical medicine": "jcm",
    "journal of imaging": "jimaging",
    "journal of marine science and engineering": "jmse",
    "land": "land",
    "life": "life",
    "machines": "machines",
    "marine drugs": "marinedrugs",
    "materials": "materials",
    "mathematics": "mathematics",
    "metabolites": "metabolites",
    "metals": "metals",
    "microorganisms": "microorganisms",
    "minerals": "minerals",
    "molecules": "molecules",
    "nanomaterials": "nanomaterials",
    "nutrients": "nutrients",
    "pharmaceutics": "pharmaceutics",
    "plants": "plants",
    "polymers": "polymers",
    "processes": "processes",
    "remote sensing": "remotesensing",
    "resources": "resources",
    "sensors": "sensors",
    "societies": "societies",
    "sustainability": "sustainability",
    "symmetry": "symmetry",
    "toxins": "toxins",
    "vaccines": "vaccines",
    "water": "water",
}


DOMAINS = {
    "arxiv.org": "arXiv",
    "sciencedirect.com": SCIENCEDIRECT_PUBLISHER,
    "ieeexplore.ieee.org": "IEEE Xplore",
    "onlinelibrary.wiley.com": "Wiley Online Library",
    "tandfonline.com": "Taylor & Francis",
    "science.org": "Science",
    "mdpi.com": "MDPI",
    "mdpi-res.com": "MDPI",
    "lyellcollection.org": "Lyell Collection",
    "researchgate.net": "ResearchGate",
    "proquest.com": "ProQuest",
    "springer.com": "Springer",
    "copernicus.org": "Copernicus / EGUsphere",
    "egusphere.net": "Copernicus / EGUsphere",
    "preprints.org": "Preprints",
}


def target_url(raw: str) -> str:
    """Keep signed query strings intact. Only unwrap Scholar's own redirects."""
    url = raw.strip()
    for _ in range(3):
        try:
            p = urlsplit(url)
            host = (p.hostname or "").rstrip(".")
            if (
                p.scheme not in ("http", "https")
                or p.username is not None
                or not host
                or "." not in host
                or host.endswith((".local", ".localhost"))
                or p.port not in (None, 80, 443)
                or re.search(r'[\s\\<>"\x00-\x1f\x7f]', url)
                or "%" in host
            ):
                return ""
            if re.fullmatch(r"scholar\.google\.(?:[a-z]{2,3}|co\.[a-z]{2}|com\.[a-z]{2})", host):
                if p.path != "/scholar_url":
                    return ""
                url = parse_qs(p.query).get("url", [""])[0]
                continue
            try:
                if not ipaddress.ip_address(host).is_global:
                    return ""
            except ValueError:
                pass
            return url
        except ValueError:
            return ""
    return ""


def check_public(url: str) -> None:
    """Reject non-web targets and non-public DNS results, including on HTTP redirects."""
    if not url or target_url(url) != url:
        raise ValueError("Invalid or unsupported URL")
    host = urlsplit(url).hostname
    addresses = socket.getaddrinfo(host, None, type=socket.SOCK_STREAM)
    if not addresses or any(not ipaddress.ip_address(a[4][0]).is_global for a in addresses):
        raise ValueError("Non-public address")


def publisher(url: str) -> str:
    host = (urlsplit(target_url(url)).hostname or "").rstrip(".")
    for domain, label in DOMAINS.items():
        if host == domain or host.endswith("." + domain):
            return label
    return host.removeprefix("www.") or "unknown"


def normalize_mdpi_journal_name(journal: str) -> str:
    journal = re.sub(r"\s*[-,;:|].*$", "", journal)
    journal = journal.replace("&", "and")
    journal = re.sub(r"\([^)]*\)", "", journal)
    journal = re.sub(r"[^a-zA-Z0-9]+", " ", journal).strip().lower()
    return re.sub(r"\s+", " ", journal)


def mdpi_slug_candidates(url: str, journal: str) -> list[str]:
    parsed = urlsplit(url)
    first_path_part = parsed.path.strip("/").split("/", 1)[0].upper()
    slugs: list[str] = []

    def add(slug: str | None) -> None:
        if slug and slug not in slugs:
            slugs.append(slug)

    if first_path_part in MDPI_ISSN_SLUGS:
        return [MDPI_ISSN_SLUGS[first_path_part]]

    normalized = normalize_mdpi_journal_name(journal)
    add(MDPI_JOURNAL_SLUGS.get(normalized))
    if normalized:
        add(normalized.replace(" ", ""))

    return slugs


def mdpi_res_candidate_urls(url: str, journal: str) -> list[str]:
    parsed = urlsplit(url)
    path_parts = [part for part in parsed.path.strip("/").split("/") if part]
    if len(path_parts) < 4:
        return []

    volume, article = path_parts[1], path_parts[3]
    if not (re.fullmatch(r"[0-9]{1,6}", volume) and re.fullmatch(r"[0-9]{1,9}", article)):
        return []

    candidates: list[str] = []
    for slug in mdpi_slug_candidates(url, journal):
        stem = f"{slug}-{int(volume):02d}-{int(article):05d}"
        candidates.append(f"https://mdpi-res.com/d_attachment/{slug}/{stem}/article_deploy/{stem}.pdf")
    return candidates


def pdf_routes(url: str, journal: str = "") -> list[str]:
    """Return PDF candidates first, never the generic article landing page."""
    url = target_url(url)
    pub = publisher(url)
    if not url or pub == "ResearchGate":
        return []
    p = urlsplit(url)
    host = p.hostname
    path = p.path.rstrip("/")
    base = urlunsplit((p.scheme, p.netloc, path, "", ""))
    routes = []
    if pub == "arXiv" and path.startswith("/abs/") and path.endswith(".pdf"):
        routes.append(base.replace("/abs/", "/pdf/", 1))
    elif (
        path.lower().endswith((".pdf", "/pdf", "/pdfft", "/download", "/download_pub")) or "/doi/pdf/" in path
    ):
        routes.append(url)
        if pub in {"Science", "Taylor & Francis", "Wiley Online Library"} and "download" not in parse_qs(
            p.query
        ):
            routes.append(
                p._replace(query=(p.query + "&" if p.query else "") + "download=true", fragment="").geturl()
            )
    elif pub == "arXiv" and re.match(r"^/(?:abs|pdf)/", path):
        pdf = base.replace("/abs/", "/pdf/", 1)
        routes.extend([pdf, pdf + ".pdf"])
    elif host == "link.springer.com" and path.startswith("/article/"):
        routes.append(base.replace("/article/", "/content/pdf/", 1) + ".pdf")
    elif pub == SCIENCEDIRECT_PUBLISHER and "/science/article/pii/" in path:
        routes.extend([base + "/pdfft?isDTMRedir=true&download=true", base + "/pdf"])
    elif pub in {"Science", "Taylor & Francis", "Wiley Online Library", "Lyell Collection"}:
        match = re.search(r"/doi/(?:(?:abs|full|epdf)/)?(10\..+)", path)
        if match:
            prefix = base[: base.index("/doi/")] + "/doi/"
            routes.append(prefix + "pdf/" + match[1] + ("?download=true" if pub == "Science" else ""))
            if pub == "Wiley Online Library":
                routes.append(prefix + "epdf/" + match[1])
    elif pub == "MDPI" and not host.endswith("mdpi-res.com"):
        routes.extend(mdpi_res_candidate_urls(url, journal))
        routes.extend([base + "/pdf", base + "/pdf?download=1"])
    elif pub == "Preprints":
        routes.extend([base + "/download", base + "/download_pub"])
        if "/manuscript/" in path:
            routes.append(base.replace("/manuscript/", "/manuscript/download/", 1))
    elif pub == "Copernicus / EGUsphere":
        article = re.fullmatch(r"/articles/(\d+)/(\d+)/(\d{4})", path)
        if article:
            routes.append(base + "/" + "-".join([host.split(".")[0], *article.groups()]) + ".pdf")
        elif re.fullmatch(r"/preprints/\d{4}/[^/]+", path):
            routes.append(base + "/" + path.split("/")[-1] + ".pdf")
    return list(dict.fromkeys(routes))


def candidate_urls(url: str, journal: str = "") -> list[str]:
    target = target_url(url)
    if not target or publisher(target) == "ResearchGate":
        return []
    return list(dict.fromkeys([*pdf_routes(target, journal), target]))

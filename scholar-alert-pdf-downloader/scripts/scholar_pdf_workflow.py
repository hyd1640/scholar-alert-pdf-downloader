#!/usr/bin/env python3
"""Import, download and verify a Scholar PDF library using Python's standard library."""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from xml.etree.ElementTree import ParseError
from xml.parsers.expat import ExpatError
from zipfile import BadZipFile

from scholar_alerts import import_alerts
from scholar_browser import (
    browser_attempt,
    default_profile_dir,
    launch_browser,
    require_session,
)
from scholar_download import download_pdf_http, is_pdf, sanitize_filename
from scholar_queue import build_queue, state, summary
from scholar_routes import (
    NO_LOGIN_BROWSER_PUBLISHERS,
    SCIENCEDIRECT_MANUAL_REASON,
    SCIENCEDIRECT_PUBLISHER,
    candidate_urls,
    pdf_routes,
)
from scholar_workbook import (
    FAIL,
    JOURNAL,
    RESEARCHGATE_STATUS,
    STATUS,
    SUCCESS,
    TITLE,
    backup_path,
    load_records,
    write_records,
)


def mark_status(xlsx, row, status):
    book, records = load_records(xlsx)
    for record in records:
        if int(record["excel_row"]) == row:
            record[STATUS] = status.strip()
            write_records(xlsx, book, records)
            return {"row": row, "status": record[STATUS]}
    raise ValueError(f"Row not found: {row}")


def mark_researchgate_sources(xlsx):
    book, records = load_records(xlsx)
    count = 0
    for record in records:
        if (
            record["_publisher"] == "ResearchGate"
            and state(record) != SUCCESS
            and record[STATUS] != RESEARCHGATE_STATUS
        ):
            record[STATUS] = RESEARCHGATE_STATUS
            count += 1
    write_records(xlsx, book, records)
    return {"marked_researchgate": count}


def audit(xlsx, directory, repair=False):
    if not directory.is_dir():
        raise ValueError("PDF directory does not exist")
    book, records = load_records(xlsx)
    issues, seen = [], {}
    valid = 0
    for r in records:
        if state(r) != SUCCESS:
            continue
        name = re.sub(r"^(?:成功|Success|Downloaded)\s*[:：]\s*", "", r[STATUS]).strip()
        reason = ""
        if not name.lower().endswith(".pdf") or re.search(r"[/\\:\x00]", name):
            reason = "invalid PDF filename"
        elif not is_pdf(directory / name):
            reason = "missing or incomplete PDF"
        elif name.casefold() in seen:
            reason = f"manual check: PDF already referenced by row {seen[name.casefold()]}"
        else:
            valid += 1
            seen[name.casefold()] = r["excel_row"]
        if reason:
            issues.append({"row": int(r["excel_row"]), "reason": reason})
            if repair:
                r[STATUS] = f"{FAIL}: {reason}"
    if repair:
        write_records(xlsx, book, records)
    unreferenced = sorted(
        p.name for p in directory.iterdir() if p.suffix.lower() == ".pdf" and p.name.casefold() not in seen
    )
    return {
        "verified": valid,
        "issues": issues,
        "requeued": len(issues) if repair else 0,
        "unreferenced_pdfs": unreferenced,
        **summary(records),
    }


def matches(args, record):
    if state(record) == SUCCESS:
        return False
    pub = record["_publisher"]
    if args.cmd == "download-publisher":
        return pub.casefold() == args.publisher.casefold()
    if args.cmd == "download-open-access":
        return pub in NO_LOGIN_BROWSER_PUBLISHERS
    return True


def download(args):
    public = args.cmd == "download-public"
    if args.cmd == "download-publisher" and args.publisher.casefold() == "researchgate" and not args.dry_run:
        return mark_researchgate_sources(args.xlsx)
    book, records = load_records(args.xlsx)
    if not args.dry_run and public:
        args.download_dir.mkdir(parents=True, exist_ok=True)
    candidates = [(i, r) for i, r in enumerate(records, 1) if matches(args, r)]
    if args.cmd == "download-publisher" and not any(
        r["_publisher"].casefold() == args.publisher.casefold() for r in records
    ):
        raise ValueError("Unknown publisher. Use the exact name from summarize.")
    group = getattr(args, "publisher", args.cmd)
    attempted = completed = manual = 0
    plans = []
    stopped = None
    session_checked = False
    blocked = set()
    for i, record in candidates:
        if args.max_attempts and attempted >= args.max_attempts:
            break
        pub = record["_publisher"]
        if pub in blocked:
            continue
        row = int(record["excel_row"])
        url = record["_target_url"]
        routes = (pdf_routes if public else candidate_urls)(url, record[JOURNAL])
        discover = public and args.discover and not routes and url and pub != "ResearchGate"
        if discover:
            routes = [url]
        target = args.download_dir / sanitize_filename(record[TITLE], i)
        if record[STATUS] == f"{FAIL}: missing or incomplete PDF" and target.is_file() and not is_pdf(target):
            # Preserve the old damaged file and use a new target on an explicit repair round.
            target = target.with_name(target.stem + " (recovered).pdf")
        if args.dry_run:
            plans.append({"row": row, "publisher": pub, "filename": target.name, "candidates": routes})
            attempted += int(bool(routes))
            continue
        ok = False
        status = None
        if pub == "ResearchGate":
            status = RESEARCHGATE_STATUS
        elif not url:
            status = f"{FAIL}: invalid or unsupported link"
        elif not routes:
            if not record[STATUS]:
                status = f"{FAIL}: no direct PDF route"
        elif target.exists() or target.is_symlink():
            status = f"{FAIL}: manual check: target already exists, verify before marking"
            manual += 1
        else:
            if not public and not session_checked:
                require_session(args.download_dir, args.port)
                session_checked = True
            attempted += 1
            if public:
                for route in routes:
                    ok, reason = download_pdf_http(route, target, args.timeout, discover=discover)
                    if ok:
                        break
                    if reason == "TLS certificate verification failed":
                        break
                    if reason == "HTTP 429":
                        blocked.add(pub)
                        break
                status = f"{FAIL}: {reason}"
            else:
                science_direct = pub == SCIENCEDIRECT_PUBLISHER
                reason = "no PDF download from browser"
                try:
                    for route in routes:
                        ok = browser_attempt(
                            route,
                            target,
                            args.port,
                            args.timeout,
                            leave_open=science_direct and route == routes[-1],
                        )
                        if ok:
                            break
                except (OSError, ValueError, KeyError) as exc:
                    stopped = f"row {row}: {exc}"
                    reason = "manual check: browser or download error"
                if not ok:
                    if science_direct and not stopped:
                        reason = SCIENCEDIRECT_MANUAL_REASON
                        stopped = f"row {row}: {reason}"
                    if stopped:
                        manual += 1
                    label = (
                        f"{pub} {args.attempt_label}"
                        if args.cmd == "download-publisher"
                        else "no-login browser retry no download"
                    )
                    status = f"{FAIL}: {reason} | {label}"
            if ok:
                status = f"{SUCCESS}: {target.name}"
                completed += 1
        if status and record[STATUS] != status:
            record[STATUS] = status
            write_records(args.xlsx, book, records)
        if stopped:
            break
    if args.dry_run:
        return {"group": group, "plan": plans}
    totals = summary(records)
    return {
        "publisher": group,
        "group": group,
        "attempted": attempted,
        "new_success": completed,
        "manual_intervention": manual,
        "stopped": stopped,
        "rate_limited": sorted(blocked),
        "total_success": totals["statuses"][SUCCESS],
        "remaining_fail": totals["statuses"][FAIL],
        "remaining_for_group": sum(matches(args, r) for r in records),
        **totals,
    }


def positive(text):
    value = int(text)
    if value < 1:
        raise argparse.ArgumentTypeError("Expected a positive integer")
    return value


def parser_for_cli():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("import-alerts", help="Create a new workbook from .eml, HTML, Markdown or JSON")
    p.add_argument("inputs", type=Path, nargs="+")
    p.add_argument("--out", required=True, type=Path, dest="xlsx")
    p = sub.add_parser("summarize", help="Count successful, failed and pending rows")
    p.add_argument("xlsx", type=Path)
    p = sub.add_parser("launch-browser", help="Open the queue in a dedicated Chrome profile")
    p.add_argument("--queue", type=Path, required=True)
    p.add_argument("--profile", type=Path, default=default_profile_dir())
    p.add_argument("--download-dir", type=Path, required=True)
    p.add_argument("--port", type=positive, default=9223)

    def command(name, help_text):
        p = sub.add_parser(name, help=help_text)
        p.add_argument("xlsx", type=Path)
        if name == "queue":
            p.add_argument(
                "--out", type=Path, dest="queue_out", default=Path("pdf_download_queue_remaining.html")
            )
        else:
            p.add_argument("--queue-out", type=Path)
        p.add_argument("--json-out", type=Path)
        return p

    command("queue", "Write a searchable offline HTML queue and optional JSON")
    command("mark-researchgate", "Flag non-journal sources for lookup")
    p = command("mark", "Set one status by actual worksheet row")
    p.add_argument("--row", type=positive, required=True)
    status = p.add_mutually_exclusive_group(required=True)
    status.add_argument("--status")
    status.add_argument("--pdf", type=Path, help="Record a manually verified PDF already in the library")
    p = command("audit", "Check successful files, duplicate references and orphan PDFs")
    p.add_argument("--download-dir", type=Path, required=True)
    p.add_argument("--repair", action="store_true", help="Requeue missing, invalid or duplicate references")
    for name, help_text in (
        ("download-public", "Try direct PDF routes without Chrome or credentials"),
        ("download-open-access", "Retry public publishers in dedicated Chrome"),
        ("download-publisher", "Run a single publisher in dedicated Chrome"),
    ):
        p = command(name, help_text)
        p.add_argument("--download-dir", type=Path, required=True)
        p.add_argument("--timeout", type=positive, default=30 if name == "download-public" else 90)
        p.add_argument("--max-attempts", type=positive, help="Maximum number of papers to attempt")
        p.add_argument("--dry-run", action="store_true", help="Show routes without network or writes")
        if name == "download-public":
            p.add_argument(
                "--discover", action="store_true", help="Check HTML metadata for links without a direct route"
            )
        else:
            p.add_argument("--port", type=positive, default=9223)
        if name == "download-publisher":
            p.add_argument("--publisher", required=True)
            p.add_argument("--attempt-label", default="login retry no download")
    return parser


def run(args):
    if getattr(args, "port", 1) > 65535:
        raise ValueError("Invalid port")
    if args.cmd == "launch-browser":
        return launch_browser(args.queue, args.profile, args.download_dir, args.port)
    if args.cmd == "import-alerts":
        return import_alerts(args.inputs, args.xlsx)
    if args.xlsx.suffix.lower() != ".xlsx":
        raise ValueError("Expected an .xlsx workbook")
    if args.cmd == "summarize":
        return summary(load_records(args.xlsx)[1])
    if args.queue_out and args.queue_out.suffix.lower() not in (".htm", ".html"):
        raise ValueError("Queue output must be .html")
    if args.json_out and args.json_out.name.casefold() == ".scholar-browser.json":
        raise ValueError("Reserved Chrome session filename")
    if args.json_out and args.json_out.suffix.lower() != ".json":
        raise ValueError("JSON output must be .json")
    if args.cmd == "queue":
        result = summary(load_records(args.xlsx)[1])
    elif args.cmd == "mark":
        if args.pdf is not None:
            if args.pdf.suffix.lower() != ".pdf" or not is_pdf(args.pdf):
                raise ValueError("Invalid or incomplete PDF")
            args.status = f"{SUCCESS}: {args.pdf.name}"
        result = mark_status(args.xlsx, args.row, args.status)
    elif args.cmd == "mark-researchgate":
        result = mark_researchgate_sources(args.xlsx)
    elif args.cmd == "audit":
        result = audit(args.xlsx, args.download_dir, args.repair)
    else:
        result = download(args)
        if args.dry_run:
            return result
    build_queue(args.xlsx, args.queue_out, args.json_out)
    for key in ("queue_out", "json_out"):
        if getattr(args, key):
            result[key] = str(getattr(args, key).resolve())
    if backup_path(args.xlsx).is_file():
        result["backup"] = str(backup_path(args.xlsx).resolve())
    return result


def main():
    parser = parser_for_cli()
    args = parser.parse_args()
    try:
        result = run(args)
    except (OSError, BadZipFile, KeyError, IndexError, ValueError, ParseError, ExpatError) as exc:
        parser.error(str(exc))
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if result.get("stopped") or (result.get("issues") and not result.get("requeued")):
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())

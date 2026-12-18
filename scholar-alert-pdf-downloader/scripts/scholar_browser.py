"""Launch and recognize a dedicated local Chrome session."""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import subprocess
import time
from pathlib import Path
from urllib.error import URLError
from urllib.parse import quote
from urllib.request import Request, urlopen

from scholar_download import current_pdfs, find_new_pdf, install_pdf
from scholar_routes import check_public
from scholar_workbook import atomic_output

DEFAULT_PROFILE_DIR = Path.home() / ".codex" / "scholar_pdf_chrome_profile"


def find_chrome() -> str:
    candidates = [
        os.environ.get("CHROME_PATH", ""),
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        str(Path.home() / r"AppData\Local\Google\Chrome\Application\chrome.exe"),
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "google-chrome",
        "chrome",
        "chromium",
    ]
    for candidate in candidates:
        if not candidate:
            continue
        if Path(candidate).exists() or shutil.which(candidate):
            return candidate
    raise SystemExit("Chrome executable not found. Set CHROME_PATH or install Chrome.")


def default_profile_dir() -> Path:
    override = os.environ.get("SCHOLAR_PDF_CHROME_PROFILE")
    if override:
        return Path(override).expanduser()
    return DEFAULT_PROFILE_DIR


def deep_merge_dict(base: dict, update: dict) -> dict:
    for key, value in update.items():
        if isinstance(value, dict) and isinstance(base.get(key), dict):
            deep_merge_dict(base[key], value)
        else:
            base[key] = value
    return base


def merge_chrome_preferences(prefs_path: Path, prefs_update: dict) -> None:
    prefs = {}
    if prefs_path.exists():
        try:
            prefs = json.loads(prefs_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            raise ValueError("Unreadable Chrome preferences. Use another dedicated profile.") from exc
    deep_merge_dict(prefs, prefs_update)
    with atomic_output(prefs_path) as tmp:
        tmp.write_text(json.dumps(prefs), encoding="utf-8")


def session_id(port):
    with urlopen(f"http://127.0.0.1:{port}/json/version", timeout=3) as response:
        key = json.load(response)["webSocketDebuggerUrl"]
    return hashlib.sha256(key.encode()).hexdigest()


def session_file(directory):
    return directory / ".scholar-browser.json"


def require_session(directory, port):
    try:
        saved = json.loads(session_file(directory).read_text(encoding="utf-8"))
        if saved["session"] == session_id(port) and Path(saved["directory"]) == directory.resolve():
            return saved
    except (KeyError, ValueError, OSError):
        pass
    raise ValueError("No matching dedicated Chrome session. Run launch-browser with this directory and port.")


def launch_browser(queue: Path, profile: Path, download_dir: Path, port: int):
    if not queue.is_file() or queue.suffix.lower() not in (".html", ".htm"):
        raise ValueError("Generate the local HTML queue before launching Chrome")
    profile = profile.resolve()
    download_dir = download_dir.resolve()
    url = queue.resolve().as_uri()
    try:
        session_id(port)
    except (URLError, ConnectionError):
        pass
    else:
        saved = require_session(download_dir, port)
        if Path(saved["profile"]) != profile:
            raise ValueError("Port in use by a different Chrome profile")
        open_tab(url, port)
        return saved
    chrome = find_chrome()
    download_dir.mkdir(parents=True, exist_ok=True)
    default = profile / "Default"
    default.mkdir(parents=True, exist_ok=True)
    prefs = {
        "download": {
            "default_directory": str(download_dir),
            "prompt_for_download": False,
            "directory_upgrade": True,
        },
        "plugins": {"always_open_pdf_externally": True},
    }
    merge_chrome_preferences(default / "Preferences", prefs)
    args = [
        chrome,
        "--remote-debugging-address=127.0.0.1",
        f"--remote-debugging-port={port}",
        f"--user-data-dir={profile}",
        "--no-first-run",
        "--no-default-browser-check",
        "--new-window",
        url,
    ]
    subprocess.Popen(args)
    for _ in range(30):
        time.sleep(0.4)
        try:
            session = session_id(port)
        except OSError:
            continue
        saved = {"session": session, "profile": str(profile), "directory": str(download_dir), "port": port}
        with atomic_output(session_file(download_dir)) as tmp:
            tmp.write_text(json.dumps(saved), encoding="utf-8")
        return saved
    raise ValueError("Chrome did not start. Close the dedicated profile or select a free port.")


def open_tab(url: str, port: int):
    request = Request(f"http://127.0.0.1:{port}/json/new?{quote(url, safe='')}", method="PUT")
    with urlopen(request, timeout=10) as response:
        return json.load(response)


def close_tab(tab_id, port):
    try:
        with urlopen(f"http://127.0.0.1:{port}/json/close/{quote(tab_id, safe='')}", timeout=5):
            pass
    except OSError:
        pass


def browser_attempt(url, target, port, timeout, leave_open=False):
    check_public(url)
    directory = target.parent
    if any(directory.glob("*.crdownload")):
        raise ValueError("Wait for the active Chrome download to finish before retrying.")
    before = current_pdfs(directory)
    start = time.monotonic()
    tab = open_tab(url, port)
    retain = False
    try:
        pdf = find_new_pdf(directory, before, start, timeout)
        if pdf:
            install_pdf(pdf, target)
            return True
        retain = leave_open
        return False
    finally:
        if not retain:
            close_tab(tab["id"], port)

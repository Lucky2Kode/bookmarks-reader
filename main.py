"""Browser Bookmarks Reader

Reads bookmarks from Chrome, Firefox, or Safari and exports them to an Excel
file. The user specifies a folder path inside the bookmark tree (e.g.
"Bookmarks Bar/Work/Reading List") and every bookmark inside that folder and
its subfolders is written to the output file with columns: Name, URL, Folder
Path.
"""

from __future__ import annotations

import os
import json
import plistlib
import sqlite3
import shutil
import tempfile
import sys
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


HOME = Path.home()


# ---------------------------------------------------------------------------
# Bookmark loaders — each returns a list of (name, url, folder_path) tuples
# representing every bookmark in the browser, with folder_path using "/" as
# separator (e.g. "Bookmarks Bar/Work").
# ---------------------------------------------------------------------------


def _chrome_user_data_dir() -> Path:
    """Locate Chrome's User Data directory (the parent of all profile folders)."""
    if sys.platform == "darwin":
        path = HOME / "Library/Application Support/Google/Chrome"
    elif sys.platform.startswith("win"):
        local = os.environ.get("LOCALAPPDATA", "")
        path = Path(local) / "Google/Chrome/User Data" if local else Path()
    else:
        path = HOME / ".config/google-chrome"
        if not path.exists():
            path = HOME / ".config/chromium"
    if not path.exists():
        raise FileNotFoundError(f"Chrome user data directory not found at {path}")
    return path


def list_chrome_profiles() -> list[tuple[str, str]]:
    """Return [(profile_dir_name, signed_in_email_or_display_name), ...]."""
    user_data = _chrome_user_data_dir()
    out: list[tuple[str, str]] = []
    for child in sorted(user_data.iterdir()):
        if not child.is_dir():
            continue
        if child.name != "Default" and not child.name.startswith("Profile"):
            continue
        if not (child / "Preferences").exists():
            continue
        has_bookmarks = (child / "Bookmarks").exists() or (child / "AccountBookmarks").exists()
        if not has_bookmarks:
            continue
        try:
            with (child / "Preferences").open("r", encoding="utf-8") as f:
                prefs = json.load(f)
        except (OSError, json.JSONDecodeError):
            continue
        emails = [a.get("email", "") for a in prefs.get("account_info", []) if a.get("email")]
        display = prefs.get("profile", {}).get("name", "")
        label = emails[0] if emails else display or "(no account)"
        out.append((child.name, label))
    return out


def _resolve_chrome_profile(profile: str | None) -> Path:
    """Resolve a profile selector to an actual Chrome profile directory.

    The selector can be:
      - None or "" -> first profile that has a bookmarks file
      - exact directory name like "Default" or "Profile 2"
      - email substring like "mohanreddy.tanguturi@gmail.com"
      - display-name substring like "Mohan Reddy"
    """
    user_data = _chrome_user_data_dir()
    profiles = list_chrome_profiles()
    if not profiles:
        raise FileNotFoundError(f"No Chrome profiles found under {user_data}")

    if profile:
        target = profile.strip().lower()
        # Exact directory match first.
        for dir_name, label in profiles:
            if dir_name.lower() == target:
                return user_data / dir_name
        # Substring match against the label (email/display name).
        for dir_name, label in profiles:
            if target in label.lower():
                return user_data / dir_name
        available = ", ".join(f"{d!r} ({l})" for d, l in profiles)
        raise FileNotFoundError(
            f"Chrome profile '{profile}' not found. Available: {available}"
        )

    # No selector: pick the first profile that actually contains bookmarks.
    for dir_name, _ in profiles:
        pdir = user_data / dir_name
        if (pdir / "Bookmarks").exists() or (pdir / "AccountBookmarks").exists():
            return pdir
    return user_data / profiles[0][0]


def _walk_chrome_node(node: dict, trail: list[str], out: list[tuple[str, str, str]]) -> int:
    """Walk a Chrome bookmark node; returns the number of URL rows emitted.

    Folders whose entire subtree contains no URL get one placeholder row with
    just the folder path (Name and URL blank).
    """
    node_type = node.get("type")
    name = node.get("name", "")
    if node_type == "url":
        out.append(("/".join(trail), name, node.get("url", "")))
        return 1
    if node_type == "folder":
        new_trail = trail + [name] if name else trail
        url_count = 0
        for child in node.get("children", []):
            url_count += _walk_chrome_node(child, new_trail, out)
        if url_count == 0 and new_trail:
            out.append(("/".join(new_trail), "", ""))
        return url_count
    return 0


def _parse_chrome_bookmarks_file(path: Path) -> list[tuple[str, str, str]]:
    """Parse one Chrome bookmarks JSON file (Bookmarks or AccountBookmarks)."""
    with path.open("r", encoding="utf-8") as f:
        data = json.load(f)

    display_names = {
        "bookmark_bar": "Bookmarks Bar",
        "other": "Other Bookmarks",
        "synced": "Mobile Bookmarks",
    }

    out: list[tuple[str, str, str]] = []
    for key, root in data.get("roots", {}).items():
        if not isinstance(root, dict):
            continue
        display = display_names.get(key, root.get("name", key))
        root = dict(root)
        root["name"] = display
        root["type"] = "folder"
        _walk_chrome_node(root, [], out)
    return out


def load_chrome_bookmarks(profile: str | None = None) -> list[tuple[str, str, str]]:
    profile_dir = _resolve_chrome_profile(profile)

    # Chrome stores local bookmarks in `Bookmarks` and synced/Google-account
    # bookmarks in `AccountBookmarks`. Read whichever exists and merge them.
    files = [profile_dir / "Bookmarks", profile_dir / "AccountBookmarks"]
    found = [p for p in files if p.exists()]
    if not found:
        raise FileNotFoundError(
            f"No bookmarks file (Bookmarks / AccountBookmarks) found in {profile_dir}"
        )

    seen: set[tuple[str, str, str]] = set()
    out: list[tuple[str, str, str]] = []
    for f in found:
        for row in _parse_chrome_bookmarks_file(f):
            if row in seen:
                continue
            seen.add(row)
            out.append(row)
    return out


def _firefox_profile_dir() -> Path:
    """Find Firefox's default profile directory (looks for *.default-release first)."""
    if sys.platform == "darwin":
        base = HOME / "Library/Application Support/Firefox/Profiles"
    elif sys.platform.startswith("win"):
        appdata = os.environ.get("APPDATA", "")
        base = Path(appdata) / "Mozilla/Firefox/Profiles" if appdata else Path()
    else:
        base = HOME / ".mozilla/firefox"

    if not base.exists():
        raise FileNotFoundError(f"Firefox profiles directory not found at {base}")

    profiles = sorted(p for p in base.iterdir() if p.is_dir())
    # Prefer a *.default-release, then *.default, then any with places.sqlite.
    for suffix in (".default-release", ".default"):
        for p in profiles:
            if p.name.endswith(suffix) and (p / "places.sqlite").exists():
                return p
    for p in profiles:
        if (p / "places.sqlite").exists():
            return p
    raise FileNotFoundError(f"No Firefox profile with places.sqlite found in {base}")


def load_firefox_bookmarks() -> list[tuple[str, str, str]]:
    # Firefox uses opaque guids for the root folders; show friendly names.
    root_aliases = {
        "menu________": "Bookmarks Menu",
        "toolbar_____": "Bookmarks Toolbar",
        "unfiled_____": "Other Bookmarks",
        "mobile______": "Mobile Bookmarks",
    }

    profile = _firefox_profile_dir()
    src = profile / "places.sqlite"

    # Firefox locks places.sqlite while running; copy it to a temp file first.
    with tempfile.TemporaryDirectory() as tmp:
        dst = Path(tmp) / "places.sqlite"
        shutil.copy2(src, dst)
        for ext in ("-wal", "-shm"):
            extra = src.with_suffix(src.suffix + ext)
            if extra.exists():
                shutil.copy2(extra, Path(tmp) / extra.name)

        conn = sqlite3.connect(f"file:{dst}?mode=ro", uri=True)
        try:
            cur = conn.cursor()
            # type=1 -> bookmark (URL), type=2 -> folder.
            cur.execute(
                "SELECT b.id, b.parent, b.type, b.guid, b.title, p.url "
                "FROM moz_bookmarks b LEFT JOIN moz_places p ON b.fk = p.id"
            )
            rows = cur.fetchall()
        finally:
            conn.close()

    by_id: dict[int, dict] = {}
    for row_id, parent, btype, guid, title, url in rows:
        display_title = root_aliases.get(guid, title or "")
        by_id[row_id] = {
            "parent": parent,
            "type": btype,
            "title": display_title,
            "url": url,
        }

    def folder_path_for(node_id: int) -> str:
        parts: list[str] = []
        ancestor = by_id.get(node_id)
        while ancestor and ancestor["parent"] in by_id:
            parts.append(ancestor["title"])
            ancestor = by_id.get(ancestor["parent"])
        return "/".join(reversed(parts))

    # Track which folders directly or transitively contain a URL.
    folders_with_urls: set[int] = set()
    for node_id, node in by_id.items():
        if node["type"] != 1 or not node["url"]:
            continue
        parent = node["parent"]
        while parent in by_id and parent not in folders_with_urls:
            folders_with_urls.add(parent)
            parent = by_id[parent]["parent"]

    out: list[tuple[str, str, str]] = []
    for node_id, node in by_id.items():
        if node["type"] == 1 and node["url"]:
            out.append((folder_path_for(node["parent"]), node["title"], node["url"]))
        elif node["type"] == 2 and node_id not in folders_with_urls:
            path = folder_path_for(node_id)
            if path:
                out.append((path, "", ""))
    return out


def _safari_bookmarks_file() -> Path:
    path = HOME / "Library/Safari/Bookmarks.plist"
    if not path.exists():
        raise FileNotFoundError(
            f"Safari bookmarks not found at {path}. On modern macOS this file is "
            "protected; grant your terminal Full Disk Access in System Settings."
        )
    return path


def _walk_safari_node(node: dict, trail: list[str], out: list[tuple[str, str, str]]) -> int:
    """Walk a Safari plist node; returns the number of URL rows emitted."""
    wtype = node.get("WebBookmarkType")
    if wtype == "WebBookmarkTypeLeaf":
        url = node.get("URLString", "")
        title = node.get("URIDictionary", {}).get("title", "")
        out.append(("/".join(trail), title, url))
        return 1
    if wtype == "WebBookmarkTypeList":
        title = node.get("Title", "")
        new_trail = trail + [title] if title else trail
        url_count = 0
        for child in node.get("Children", []):
            url_count += _walk_safari_node(child, new_trail, out)
        if url_count == 0 and new_trail:
            out.append(("/".join(new_trail), "", ""))
        return url_count
    return 0


def load_safari_bookmarks() -> list[tuple[str, str, str]]:
    path = _safari_bookmarks_file()
    with path.open("rb") as f:
        plist = plistlib.load(f)

    out: list[tuple[str, str, str]] = []
    for child in plist.get("Children", []):
        _walk_safari_node(child, [], out)
    return out


# ---------------------------------------------------------------------------
# Filtering + Excel writing
# ---------------------------------------------------------------------------


def _normalize(s: str) -> str:
    return s.strip().strip("/").lower()


def filter_by_folder(
    bookmarks: Iterable[tuple[str, str, str]], folder: str
) -> list[tuple[str, str, str]]:
    """Keep bookmarks whose folder path starts with ``folder`` (case-insensitive).

    An empty/blank folder string returns every bookmark.
    """
    target = _normalize(folder)
    if not target:
        return list(bookmarks)

    target_parts = target.split("/")
    result: list[tuple[str, str, str]] = []
    for fpath, name, url in bookmarks:
        parts = _normalize(fpath).split("/") if fpath else []
        if len(parts) >= len(target_parts) and parts[: len(target_parts)] == target_parts:
            result.append((fpath, name, url))
    return result


def write_excel(rows: list[tuple[str, str, str]], output: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Bookmarks"

    headers = ["Folder Path", "Name", "URL"]
    ws.append(headers)

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="305496")
    for col_idx, _ in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for folder, name, url in rows:
        ws.append([folder, name, url])

    widths = [50, 40, 60]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + idx)].width = width

    ws.freeze_panes = "A2"
    wb.save(output)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


LOADERS = {
    "chrome": load_chrome_bookmarks,
    "firefox": load_firefox_bookmarks,
    "safari": load_safari_bookmarks,
}


def prompt(message: str, default: str | None = None) -> str:
    suffix = f" [{default}]" if default else ""
    answer = input(f"{message}{suffix}: ").strip()
    if not answer and default is not None:
        return default
    return answer


def main() -> int:
    print("Browser Bookmarks Reader")
    print("------------------------")

    while True:
        browser = prompt("Browser (Chrome / Firefox / Safari)", "Chrome").lower()
        if browser in LOADERS:
            break
        print(f"  Unknown browser '{browser}'. Choose Chrome, Firefox, or Safari.")

    chrome_profile: str | None = None
    if browser == "chrome":
        try:
            profiles = list_chrome_profiles()
        except FileNotFoundError as exc:
            print(f"\nError: {exc}")
            return 1
        if profiles:
            print("Available Chrome profiles:")
            for dir_name, label in profiles:
                print(f"  - {dir_name}  ({label})")
            # Prefer "Profile 2" as the default if it exists; otherwise fall
            # back to the first profile listed.
            default_profile = next(
                (d for d, _ in profiles if d == "Profile 2"),
                profiles[0][0],
            )
            chrome_profile = prompt(
                "Chrome profile (directory name, email, or display name)",
                default_profile,
            ) or None

    folder = prompt(
        "Folder path (e.g. 'Bookmarks Bar' or 'Bookmarks Bar/Work'; blank = all)",
        "",
    )

    default_out = str(Path.cwd() / f"{browser}_bookmarks.xlsx")
    output = Path(prompt("Output Excel file", default_out)).expanduser().resolve()

    try:
        if browser == "chrome":
            all_bookmarks = load_chrome_bookmarks(chrome_profile)
        else:
            all_bookmarks = LOADERS[browser]()
    except FileNotFoundError as exc:
        print(f"\nError: {exc}")
        return 1
    except Exception as exc:  # noqa: BLE001
        print(f"\nFailed to read {browser} bookmarks: {exc}")
        return 1

    rows = filter_by_folder(all_bookmarks, folder)
    if not rows:
        if folder:
            print(f"\nNo bookmarks found under folder path '{folder}'.")
            print("Folders that exist in this browser:")
            seen = sorted({fp for fp, _, _ in all_bookmarks if fp})
            for fp in seen:
                print(f"  - {fp}")
        else:
            print("\nNo bookmarks found.")
        return 2

    output.parent.mkdir(parents=True, exist_ok=True)
    write_excel(rows, output)
    print(f"\nWrote {len(rows)} bookmark(s) to {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

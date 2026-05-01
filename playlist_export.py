"""
YouTube / YouTube Music Playlist Exporter

Run with no arguments for an interactive wizard, or pass URLs + flags
for scripted use. See README.md.
"""
from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

try:
    from yt_dlp import YoutubeDL
except ImportError:
    sys.exit("yt-dlp is not installed. Run:  pip install -r requirements.txt")


# -------- column definitions ---------------------------------------------

COLUMN_SOURCES: dict[str, list[str]] = {
    "playlist":  ["playlist_title", "playlist"],
    "artist":    ["artist", "creator", "uploader"],
    "album":     ["album"],
    "track":     ["track"],
    "title":     ["title"],
    "duration":  ["duration_string", "duration"],
    "url":       ["webpage_url", "original_url"],
    "id":        ["id"],
    "uploader":  ["uploader"],
    "release":   ["release_year", "upload_date"],
}

DEFAULT_COLUMNS = ["playlist", "artist", "album", "track", "title", "duration", "url"]
SUPPORTED_BROWSERS = ["chrome", "edge", "firefox", "brave", "opera", "vivaldi", "safari", "chromium"]


# -------- core extraction ------------------------------------------------

def _build_opts(fast: bool, cookies_browser: str | None, cookies_file: str | None,
                sleep: float, max_sleep: float | None, flat_only: bool = False) -> dict:
    opts = {
        "quiet": True,
        "no_warnings": True,
        "extract_flat": True if flat_only else ("in_playlist" if fast else False),
        "skip_download": True,
        "ignoreerrors": True,
        "retries": 10,
        "extractor_retries": 5,
        "retry_sleep_functions": {"http": lambda n: min(60, 2 ** n)},
        # We never download; accept any format so YT Music tracks don't fail
        # with "Requested format is not available".
        "format": "bestaudio/best/worst",
        "check_formats": False,
        "ignore_no_formats_error": True,
        "allow_unplayable_formats": True,
    }
    if sleep > 0 and not flat_only:
        opts["sleep_interval_requests"] = sleep
        if max_sleep and max_sleep > sleep:
            opts["max_sleep_interval_requests"] = max_sleep
    if cookies_file:
        opts["cookiefile"] = cookies_file
    elif cookies_browser:
        opts["cookiesfrombrowser"] = (cookies_browser,)
    return opts


def list_channel_playlists(channel_url: str, cookies_browser: str | None,
                           cookies_file: str | None) -> list[dict]:
    """Return [{'title':..., 'url':..., 'count':...}, ...] for a channel/handle URL."""
    if "/playlists" not in channel_url:
        channel_url = channel_url.rstrip("/") + "/playlists"
    opts = _build_opts(fast=True, cookies_browser=cookies_browser,
                       cookies_file=cookies_file, sleep=0, max_sleep=None,
                       flat_only=True)
    out: list[dict] = []
    with YoutubeDL(opts) as ydl:
        info = ydl.extract_info(channel_url, download=False)
    for entry in (info or {}).get("entries") or []:
        if not entry:
            continue
        url = entry.get("url") or entry.get("webpage_url") or ""
        if "list=" not in url and entry.get("id"):
            url = f"https://www.youtube.com/playlist?list={entry['id']}"
        out.append({
            "title": entry.get("title") or "(untitled)",
            "url": url,
            "count": entry.get("playlist_count") or entry.get("video_count") or "?",
        })
    return out


def _to_music_url(url: str) -> str:
    """Rewrite a regular YouTube playlist URL to music.youtube.com so yt-dlp
    returns Album/Track/Artist metadata. Leaves non-YouTube URLs alone."""
    if "music.youtube.com" in url:
        return url
    if "youtube.com" in url and "list=" in url:
        return url.replace("www.youtube.com", "music.youtube.com") \
                  .replace("//youtube.com", "//music.youtube.com")
    return url


def fetch(urls: list[str], fast: bool, cookies_browser: str | None = None,
          cookies_file: str | None = None, sleep: float = 1.5,
          max_sleep: float | None = 4.0) -> list[dict]:
    opts = _build_opts(fast, cookies_browser, cookies_file, sleep, max_sleep)
    rows: list[dict] = []
    # In Complete mode, prefer music.youtube.com so album metadata is filled.
    if not fast:
        urls = [_to_music_url(u) for u in urls]
    with YoutubeDL(opts) as ydl:
        for url in urls:
            print(f"Fetching: {url}", file=sys.stderr)
            info = ydl.extract_info(url, download=False)
            if not info:
                continue
            playlist_title = info.get("title") or info.get("playlist") or ""
            for entry in info.get("entries") or []:
                if not entry:
                    continue
                entry.setdefault("playlist_title", playlist_title)
                rows.append(entry)
    return rows


# -------- table + writers ------------------------------------------------

def pick(entry: dict, keys: list[str]) -> str:
    for k in keys:
        v = entry.get(k)
        if v not in (None, "", []):
            return str(v)
    return ""


def _clean(column: str, value: str) -> str:
    # YouTube's auto-generated artist channels are named "Artist - Topic".
    # When we fall back to `uploader` for the artist, strip that suffix.
    if column == "artist" and value.endswith(" - Topic"):
        return value[: -len(" - Topic")].strip()
    return value


def build_table(entries: list[dict], columns: list[str]) -> list[list[str]]:
    header = [c.capitalize() for c in columns]
    table = [header]
    for e in entries:
        table.append([_clean(c, pick(e, COLUMN_SOURCES.get(c, [c]))) for c in columns])
    return table


def write_csv(table: list[list[str]], path: Path) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(table)
    print(f"Wrote {path}  ({len(table) - 1} tracks)")


def write_xlsx(table: list[list[str]], path: Path) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
    except ImportError:
        sys.exit("openpyxl is not installed. Run:  pip install -r requirements.txt")

    wb = Workbook()
    ws = wb.active
    ws.title = "Playlist"
    for row in table:
        ws.append(row)
    bold = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="6A8EAE")
    for cell in ws[1]:
        cell.font = bold
        cell.fill = fill
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col_cells in ws.columns:
        width = max((len(str(c.value)) for c in col_cells if c.value), default=10)
        ws.column_dimensions[col_cells[0].column_letter].width = min(width + 2, 60)
    wb.save(path)
    print(f"Wrote {path}  ({len(table) - 1} tracks)")


# -------- interactive wizard --------------------------------------------

def _ask(prompt: str, default: str = "") -> str:
    suffix = f" [{default}]" if default else ""
    ans = input(f"{prompt}{suffix}: ").strip()
    return ans or default


def _ask_choice(prompt: str, choices: list[str], default_idx: int = 0) -> str:
    print(prompt)
    for i, c in enumerate(choices, 1):
        marker = "*" if (i - 1) == default_idx else " "
        print(f"  {marker} {i}. {c}")
    while True:
        raw = input(f"Pick 1-{len(choices)} [default {default_idx + 1}]: ").strip()
        if not raw:
            return choices[default_idx]
        if raw.isdigit() and 1 <= int(raw) <= len(choices):
            return choices[int(raw) - 1]
        print("Invalid choice.")


def _ask_yes_no(prompt: str, default: bool = True) -> bool:
    d = "Y/n" if default else "y/N"
    ans = input(f"{prompt} [{d}]: ").strip().lower()
    if not ans:
        return default
    return ans.startswith("y")


def _parse_index_list(raw: str, max_n: int) -> list[int]:
    """Parse '1,3,5-7' into [0,2,4,5,6]."""
    picks: set[int] = set()
    for part in raw.replace(" ", "").split(","):
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            if a.isdigit() and b.isdigit():
                for i in range(int(a), int(b) + 1):
                    if 1 <= i <= max_n:
                        picks.add(i - 1)
        elif part.isdigit():
            i = int(part)
            if 1 <= i <= max_n:
                picks.add(i - 1)
    return sorted(picks)


def _safe_filename(name: str) -> str:
    bad = '<>:"/\\|?*'
    cleaned = "".join("_" if c in bad else c for c in name).strip()
    return cleaned or "playlist"


def interactive() -> int:
    print("=" * 60)
    print("  YouTube / YouTube Music Playlist Exporter")
    print("=" * 60)
    print()
    print("Exports playlists to CSV/XLSX with Artist, Album, Song,")
    print("Duration, URL columns (customizable).")
    print()

    # --- Auth ---
    auth_choice = _ask_choice(
        "How do you want to authenticate? (needed for private playlists,\n"
        "age-gated tracks, and listing your own account's playlists)",
        [
            "cookies.txt file (recommended; export from your browser)",
            "Read cookies directly from a browser",
            "No authentication (public playlists only)",
        ],
        default_idx=0,
    )
    cookies_file = None
    cookies_browser = None
    if auth_choice.startswith("cookies.txt"):
        path = _ask("Path to cookies.txt", "cookies.txt")
        if not Path(path).is_file():
            print(f"  ! File not found: {path}")
            print("  ! See README.md for how to export cookies.txt from your browser.")
            if not _ask_yes_no("Continue without authentication?", default=False):
                return 1
        else:
            cookies_file = path
    elif auth_choice.startswith("Read cookies"):
        cookies_browser = _ask_choice("Which browser?", SUPPORTED_BROWSERS, 0)
        print("  ! Note: Chrome may need to be fully closed (incl. background tasks).")

    # --- Playlist selection ---
    print()
    src_choice = _ask_choice(
        "Where are the playlists?",
        [
            "Paste playlist URL(s) directly",
            "List playlists from a channel / @handle / your account",
        ],
        default_idx=0,
    )

    urls: list[tuple[str, str]] = []  # (title, url)

    if src_choice.startswith("Paste"):
        print("Paste one or more playlist URLs (blank line to finish):")
        while True:
            u = input("  URL: ").strip()
            if not u:
                break
            urls.append(("", u))
    else:
        print()
        print("Enter a channel URL, @handle, or your channel URL.")
        print("Examples:")
        print("  https://www.youtube.com/@SomeChannel")
        print("  https://www.youtube.com/channel/UCxxxxxxxxxxxxx")
        print("  (For your own account: open YouTube while signed in,")
        print("   click avatar -> 'Your channel', and copy the URL)")
        ch = _ask("Channel URL or @handle")
        if ch.startswith("@"):
            ch = f"https://www.youtube.com/{ch}"
        try:
            playlists = list_channel_playlists(ch, cookies_browser, cookies_file)
        except Exception as e:
            print(f"Failed to list playlists: {e}")
            return 1
        if not playlists:
            print("No playlists found on that channel.")
            return 1
        print()
        print("Found playlists:")
        for i, pl in enumerate(playlists, 1):
            print(f"  {i:3}. {pl['title']}  ({pl['count']} tracks)")
        print()
        raw = _ask("Pick playlists to export (e.g. '1,3,5-7' or 'all')", "all")
        if raw.lower() == "all":
            chosen_idx = list(range(len(playlists)))
        else:
            chosen_idx = _parse_index_list(raw, len(playlists))
        if not chosen_idx:
            print("No playlists selected.")
            return 1
        urls = [(playlists[i]["title"], playlists[i]["url"]) for i in chosen_idx]

    if not urls:
        print("No URLs provided.")
        return 1

    # --- Mode + columns + format ---
    print()
    mode = _ask_choice(
        "Speed vs. completeness?",
        [
            "Complete  (fetch each track - slower, accurate Artist/Album)",
            "Fast      (flat playlist - seconds, but Artist/Album often blank)",
        ],
        default_idx=0,
    )
    fast = mode.startswith("Fast")

    print()
    print("Available columns:", ", ".join(COLUMN_SOURCES))
    cols_raw = _ask("Columns (space-separated)", " ".join(DEFAULT_COLUMNS))
    columns = [c for c in cols_raw.split() if c in COLUMN_SOURCES]
    if not columns:
        columns = DEFAULT_COLUMNS

    print()
    fmt = _ask_choice("Output format?", ["both", "csv", "xlsx"], 0)

    print()
    combine = False
    if len(urls) > 1:
        combine = _ask_yes_no("Combine all playlists into one file?", default=False)

    out_dir = _ask("Output folder", str(Path.cwd()))
    out_path = Path(out_dir)
    out_path.mkdir(parents=True, exist_ok=True)

    # --- Run ---
    print()
    print(f"Exporting {len(urls)} playlist(s) in {'fast' if fast else 'complete'} mode...")
    if not fast:
        print("(Complete mode is rate-limited; large playlists can take a while.)")

    if combine:
        out_stem = _ask("Combined output filename (no extension)", "playlists")
        entries = fetch([u for _, u in urls], fast=fast,
                        cookies_browser=cookies_browser, cookies_file=cookies_file)
        if not entries:
            print("No tracks found.")
            return 1
        table = build_table(entries, columns)
        stem = out_path / _safe_filename(out_stem)
        if fmt in ("csv", "both"):
            write_csv(table, stem.with_suffix(".csv"))
        if fmt in ("xlsx", "both"):
            write_xlsx(table, stem.with_suffix(".xlsx"))
    else:
        for title, url in urls:
            entries = fetch([url], fast=fast,
                            cookies_browser=cookies_browser, cookies_file=cookies_file)
            if not entries:
                print(f"  (no tracks found for {url})")
                continue
            table = build_table(entries, columns)
            name = title or entries[0].get("playlist_title") or "playlist"
            stem = out_path / _safe_filename(name)
            if fmt in ("csv", "both"):
                write_csv(table, stem.with_suffix(".csv"))
            if fmt in ("xlsx", "both"):
                write_xlsx(table, stem.with_suffix(".xlsx"))

    print()
    print("Done.")
    return 0


# -------- non-interactive CLI -------------------------------------------

def cli(argv: list[str]) -> int:
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("urls", nargs="*", help="One or more playlist URLs (omit for interactive mode)")
    p.add_argument("--out", default="playlist", help="Output file stem (default: playlist)")
    p.add_argument("--format", choices=["csv", "xlsx", "both"], default="both")
    p.add_argument("--columns", nargs="+", default=DEFAULT_COLUMNS,
                   help=f"Columns to include. Available: {', '.join(COLUMN_SOURCES)}")
    p.add_argument("--fast", action="store_true",
                   help="Use flat-playlist mode (fast, but artist/album often blank).")
    p.add_argument("--cookies-from-browser", dest="cookies_browser", default=None,
                   choices=SUPPORTED_BROWSERS,
                   help="Use cookies from this browser.")
    p.add_argument("--cookies", dest="cookies_file", default=None,
                   help="Path to a Netscape-format cookies.txt file.")
    p.add_argument("--sleep", type=float, default=1.5)
    p.add_argument("--max-sleep", type=float, default=4.0)
    p.add_argument("-i", "--interactive", action="store_true",
                   help="Force interactive wizard.")
    args = p.parse_args(argv)

    if args.interactive or not args.urls:
        return interactive()

    unknown = [c for c in args.columns if c not in COLUMN_SOURCES]
    if unknown:
        sys.exit(f"Unknown column(s): {unknown}. Available: {list(COLUMN_SOURCES)}")

    entries = fetch(args.urls, fast=args.fast,
                    cookies_browser=args.cookies_browser,
                    cookies_file=args.cookies_file,
                    sleep=args.sleep, max_sleep=args.max_sleep)
    if not entries:
        sys.exit("No tracks found.")
    table = build_table(entries, args.columns)
    stem = Path(args.out)
    if args.format in ("csv", "both"):
        write_csv(table, stem.with_suffix(".csv"))
    if args.format in ("xlsx", "both"):
        write_xlsx(table, stem.with_suffix(".xlsx"))
    return 0


if __name__ == "__main__":
    sys.exit(cli(sys.argv[1:]))

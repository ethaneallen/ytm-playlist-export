# YouTube Playlist Exporter

Export any YouTube or YouTube Music playlist to **CSV** or **XLSX** with
columns for **Artist, Album, Song (Track), Title, Duration, URL** — fully
customizable. Useful for searching, deduplicating, or sharing what's in
your playlists.

- No Google API key required
- Works with public, unlisted, private (with login), and age-gated tracks
- Lists playlists from your own channel — pick which ones to export
- Interactive wizard or scriptable CLI

Built on top of [yt-dlp](https://github.com/yt-dlp/yt-dlp).

---

## Quick start

### Windows
1. Install [Python 3.10+](https://www.python.org/downloads/) (check "Add Python to PATH").
2. Download this repo (Code → Download ZIP, then extract).
3. Double-click `run.bat`.

### macOS / Linux
```bash
git clone https://github.com/<you>/playlist-export.git
cd playlist-export
./run.sh
```

The first run creates a virtual environment and installs dependencies
(`yt-dlp`, `openpyxl`). After that it just launches the app.

---

## Using the wizard

When you start with no arguments, you'll be asked:

1. **How to authenticate** (optional)
   - `cookies.txt` file (recommended)
   - Read cookies directly from a browser
   - None (public playlists only)
2. **Where the playlists are**
   - Paste one or more playlist URLs, **or**
   - Enter a channel URL / `@handle` and pick from a list
3. **Speed mode** — Complete (accurate Artist/Album, slower) or Fast (seconds, but Artist/Album often blank)
4. **Columns**, **format** (csv / xlsx / both), **output folder**

Output files are named after each playlist's title (or you can combine
everything into one file).

---

## Authentication: exporting `cookies.txt`

Required for: private playlists, age-gated tracks, listing your own
account's playlists.

1. Install a cookies extension in your browser:
   - **Chrome / Edge**: [Get cookies.txt LOCALLY](https://chromewebstore.google.com/detail/get-cookiestxt-locally/cclelndahbckbenkjhflpdbgdldlbecc)
   - **Firefox**: [cookies.txt](https://addons.mozilla.org/firefox/addon/cookies-txt/)
2. Open `https://www.youtube.com` while signed in.
3. Click the extension → Export → save as `cookies.txt` next to `run.bat`.

> **Security:** `cookies.txt` contains your YouTube login session.
> Never share or commit it. The included `.gitignore` excludes it.

The "Read cookies directly from a browser" option doesn't need an
extension, but on Windows it can fail if Chrome locks its cookie
database — `cookies.txt` is more reliable.

---

## Command-line use

```bash
# Single playlist
python playlist_export.py "https://music.youtube.com/playlist?list=PLxxxxx" \
    --out my_list --format csv

# Multiple playlists with auth, custom columns
python playlist_export.py URL1 URL2 \
    --cookies cookies.txt \
    --columns artist album track title url \
    --format both --out combined

# Fast mode (no per-track lookup)
python playlist_export.py "URL" --fast
```

### Available columns
`playlist`, `artist`, `album`, `track`, `title`, `duration`, `url`,
`id`, `uploader`, `release`

- `track` = song name as tagged on YouTube Music (preferred for searching).
- `title` = raw video title (fallback when `track` is empty).
- `artist` falls back to channel/uploader if no artist tag is present.

### Flags
| Flag | Description |
|---|---|
| `--out STEM` | Output filename without extension (default: `playlist`) |
| `--format csv\|xlsx\|both` | Output format(s) |
| `--columns ...` | Columns to include (space-separated) |
| `--fast` | Flat playlist mode — fast but Artist/Album often blank |
| `--cookies PATH` | Use a `cookies.txt` file |
| `--cookies-from-browser BROWSER` | Read cookies from chrome/edge/firefox/etc. |
| `--sleep N` | Min seconds between video requests (default: 1.5) |
| `--max-sleep N` | Max seconds between video requests (default: 4.0) |
| `-i, --interactive` | Force interactive wizard |

---

## Notes & tips

- **Rate limits**: YouTube may temporarily block you (~1 hour) if you
  fetch thousands of tracks too quickly. The default 1.5–4 s sleep helps;
  raise it if you still hit limits.
- **Large playlists**: Complete mode on a 1,000-track playlist takes
  roughly 30–60 minutes. Let it run; partial output is **not** saved.
- **Progress**: yt-dlp prints `Fetching: <url>` to stderr; per-track
  progress is silent by default.
- **Excel formatting**: XLSX files have a frozen header row, autofilter,
  and colored header so you can sort/filter immediately.

---

## License

MIT — see [LICENSE](LICENSE).

This project uses [yt-dlp](https://github.com/yt-dlp/yt-dlp) (Unlicense)
and [openpyxl](https://openpyxl.readthedocs.io/) (MIT).

# Browser Bookmarks Reader

A small Python utility that reads bookmarks from **Chrome**, **Firefox**, or
**Safari** and exports them to a styled Excel (`.xlsx`) file with three
columns: **Folder Path**, **Name**, and **URL**.

You can export every bookmark or restrict the export to a specific folder
(and all of its subfolders) inside the bookmark tree. Folders that don't
contain any URLs (i.e. empty folders) still appear in the output as a row
with the folder path filled in and the Name and URL columns left blank, so
the structure of the bookmark tree is preserved.

---

## Features

- Reads bookmarks directly from each browser's local storage — no extensions,
  no manual exports needed.
  - **Chrome**: parses the `Bookmarks` JSON file in the `Default` profile.
  - **Firefox**: queries `places.sqlite` (copies it to a temp location first
    so a running browser doesn't block access) and resolves the internal
    root GUIDs to friendly names like *Bookmarks Toolbar* / *Bookmarks Menu*.
  - **Safari**: parses `~/Library/Safari/Bookmarks.plist`.
- Cross-platform paths for Chrome and Firefox (macOS / Windows / Linux).
- Folder filter is **case-insensitive** and supports nested paths
  (e.g. `Bookmarks Bar/Work/Reading`).
- Excel output uses a styled header row and frozen top row for easy scanning.

---

## Requirements

- Python **3.10+** (uses `from __future__ import annotations` and modern
  type hints).
- [`openpyxl`](https://pypi.org/project/openpyxl/) for writing the Excel file.

A virtual environment (`.venv/`) is already configured in this project.

### Install dependencies

```bash
# from the project root
.venv/bin/pip install openpyxl
```

---

## Usage

Run the script and answer the prompts:

```bash
.venv/bin/python main.py
```

You'll be asked for three things:

1. **Browser** — `Chrome`, `Firefox`, or `Safari` (default: `Chrome`).
2. **Folder path** — the folder inside the bookmark tree to export, e.g.
   `Bookmarks Bar/Work`. Leave blank to export **all** bookmarks.
3. **Output Excel file** — defaults to `<browser>_bookmarks.xlsx` in the
   current working directory.

The script prints how many bookmarks were exported and where the file was
written.

---

## Examples

### Example 1 — Export every Chrome bookmark

```text
$ .venv/bin/python main.py
Browser Bookmarks Reader
------------------------
Browser (Chrome / Firefox / Safari) [Chrome]: Chrome
Folder path (e.g. 'Bookmarks Bar' or 'Bookmarks Bar/Work'; blank = all) []:
Output Excel file [/Users/me/projects/BooksMarksReader/chrome_bookmarks.xlsx]:

Wrote 312 bookmark(s) to /Users/me/projects/BooksMarksReader/chrome_bookmarks.xlsx
```

### Example 2 — Export only the *Work* folder from Chrome's bookmarks bar

```text
$ .venv/bin/python main.py
Browser Bookmarks Reader
------------------------
Browser (Chrome / Firefox / Safari) [Chrome]: Chrome
Folder path (e.g. 'Bookmarks Bar' or 'Bookmarks Bar/Work'; blank = all) []: Bookmarks Bar/Work
Output Excel file [/Users/me/projects/BooksMarksReader/chrome_bookmarks.xlsx]: ~/Desktop/work_links.xlsx

Wrote 24 bookmark(s) to /Users/me/Desktop/work_links.xlsx
```

### Example 3 — Export a nested subfolder from Firefox

```text
$ .venv/bin/python main.py
Browser Bookmarks Reader
------------------------
Browser (Chrome / Firefox / Safari) [Chrome]: Firefox
Folder path (e.g. 'Bookmarks Bar' or 'Bookmarks Bar/Work'; blank = all) []: Bookmarks Toolbar/Research/Papers
Output Excel file [/Users/me/projects/BooksMarksReader/firefox_bookmarks.xlsx]:

Wrote 8 bookmark(s) to /Users/me/projects/BooksMarksReader/firefox_bookmarks.xlsx
```

### Example 4 — Folder not found (script lists what *does* exist)

If the folder path doesn't match anything, the utility prints every folder
it found so you can pick the right one:

```text
Folder path (...) []: Bookmarks Bar/Werk

No bookmarks found under folder path 'Bookmarks Bar/Werk'.
Folders that exist in this browser:
  - Bookmarks Bar
  - Bookmarks Bar/Work
  - Bookmarks Bar/Work/Reading
  - Other Bookmarks
```

### Example 5 — Safari on macOS

Safari's bookmarks file is protected by macOS privacy controls. Grant your
terminal app **Full Disk Access** in *System Settings → Privacy & Security
→ Full Disk Access*, then run:

```text
$ .venv/bin/python main.py
Browser (Chrome / Firefox / Safari) [Chrome]: Safari
Folder path (...) []:
Output Excel file [...]:

Wrote 47 bookmark(s) to /Users/me/projects/BooksMarksReader/safari_bookmarks.xlsx
```

---

## Output format

The generated Excel file has a single sheet named **Bookmarks** with three
columns, in this order:

| Folder Path                  | Name      | URL                       |
| ---------------------------- | --------- | ------------------------- |
| Bookmarks Bar                | Anthropic | https://anthropic.com     |
| Bookmarks Bar/Work           | Internal  | https://intranet/x        |
| Bookmarks Bar/Work/Reading   | Paper     | https://arxiv.org/abs/1   |
| Bookmarks Bar/Work/Archive   |           |                           |

The last row in the example above is an **empty folder** — `Archive`
contains no bookmarks, so the Name and URL columns are left blank but the
folder is still recorded so you can see the full tree.

The header row is bold on a blue background and the top row is frozen for
scrolling.

---

## Where the bookmarks come from

| Browser   | macOS                                                                 | Windows                                                                       | Linux                                          |
| --------- | --------------------------------------------------------------------- | ----------------------------------------------------------------------------- | ---------------------------------------------- |
| Chrome    | `~/Library/Application Support/Google/Chrome/Default/Bookmarks`       | `%LOCALAPPDATA%\Google\Chrome\User Data\Default\Bookmarks`                    | `~/.config/google-chrome/Default/Bookmarks`    |
| Firefox   | `~/Library/Application Support/Firefox/Profiles/<profile>/places.sqlite` | `%APPDATA%\Mozilla\Firefox\Profiles\<profile>\places.sqlite`               | `~/.mozilla/firefox/<profile>/places.sqlite`   |
| Safari    | `~/Library/Safari/Bookmarks.plist`                                    | —                                                                             | —                                              |

For Firefox the script picks the `*.default-release` profile first, then
falls back to `*.default`, then any profile that contains `places.sqlite`.

For Chrome the script supports multiple profiles. When you run it, the CLI
lists every profile it finds and lets you pick one by directory name (e.g.
`Profile 2`), by email, or by display-name substring. Chrome stores
locally-saved bookmarks in a file called `Bookmarks` and Google-account
synced bookmarks in `AccountBookmarks`; the reader merges both so nothing
is missed.

### Chrome profiles on this machine

| Profile directory | Display name   | Signed-in account                          |
| ----------------- | -------------- | ------------------------------------------ |
| `Profile 1`       | salesforce.com | `mtanguturi@salesforce.com` *(also: `rishith.tanguturi@manabadi.siliconandhra.org`)* |
| `Profile 2`       | Mohan Reddy    | `mohanreddy.tanguturi@gmail.com` *(also: `sourmokshith@gmail.com`)* |
| `Profile 3`       | Person 1       | `mohan.tanguturi@ieee.org`                 |

> The selector is fuzzy — any of these works to pick Profile 2:
> `Profile 2`, `mohanreddy.tanguturi@gmail.com`, `mohanreddy`, `Mohan Reddy`.

#### Example — export the *Devotional* folder from the Mohan Reddy profile

```text
$ .venv/bin/python main.py
Browser (Chrome / Firefox / Safari) [Chrome]: Chrome
Available Chrome profiles:
  - Default     (Your Chrome)
  - Profile 1   (mtanguturi@salesforce.com)
  - Profile 2   (mohanreddy.tanguturi@gmail.com)
  - Profile 3   (mohan.tanguturi@ieee.org)
Chrome profile (...): mohanreddy.tanguturi@gmail.com
Folder path (...): Bookmarks Bar/TMR/Categories/Devotional
Output Excel file [...]:

Wrote 3 bookmark(s) to /Users/me/projects/BooksMarksReader/chrome_bookmarks.xlsx
```

> **Privacy note:** the table above lists email addresses that live on this
> machine. If you plan to commit this README to a shared/public repo, move
> that table to a local-only file (e.g. `PROFILES.local.md` and add it to
> `.gitignore`) or remove it before pushing.

---

## Troubleshooting

- **`Could not find Chrome bookmarks file ...`** — Chrome has never been
  launched on this machine, or it was installed for a different user
  account. Open Chrome at least once to create a profile.
- **`Chrome profile '...' not found`** — the profile selector didn't match
  any directory name, email, or display name. Re-run and just press Enter
  at the profile prompt to see the full list of available profiles.
- **The folder you expect isn't there** — the bookmarks may live in the
  Google-account-synced file (`AccountBookmarks`) of a different profile
  than the one you picked. Try selecting the Chrome profile that's signed
  in to the Google account where you originally saved them.
- **`Operation not permitted` for Safari** — macOS is blocking access.
  Grant your terminal Full Disk Access (see Example 5).
- **Firefox returns zero bookmarks** — make sure Firefox has at least
  synced/loaded once; the script auto-detects `*.default-release` profiles
  but you can also delete unused profiles from `about:profiles`.
- **Folder path matches nothing** — folder names are case-insensitive but
  must be exact. Use the listing the script prints on a miss to find the
  right path.

---

## Project layout

```
BooksMarksReader/
├── main.py        # the utility (loaders + filter + Excel writer + CLI)
├── README.md      # this file
└── .venv/         # local virtualenv (created by PyCharm / uv / venv)
```

---

## License

Personal/internal use.

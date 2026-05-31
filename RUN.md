# How to Run Browser Bookmarks Reader

## Step 1 — Create the virtual environment

```bash
python3 -m venv .venv
```

## Step 2 — Install dependencies

```bash
.venv/bin/pip install openpyxl
```

## Step 3 — Run the script

```bash
.venv/bin/python main.py
```

---

## Example — Export all Chrome bookmarks for Mohan Reddy

```text
Browser Bookmarks Reader
------------------------
Browser (Chrome / Firefox / Safari) [Chrome]:
Available Chrome profiles:
  - Default    (Your Chrome)
  - Profile 1  (mtanguturi@salesforce.com)
  - Profile 2  (mohanreddy.tanguturi@gmail.com)
  - Profile 3  (mohan.tanguturi@ieee.org)
Chrome profile (directory name, email, or display name) [Profile 2]:
Folder path (e.g. 'Bookmarks Bar' or 'Bookmarks Bar/Work'; blank = all) []:
Output Excel file [/Users/swethatanguturi/bookmarks-reader/chrome_bookmarks.xlsx]:

Wrote 312 bookmark(s) to /Users/swethatanguturi/bookmarks-reader/chrome_bookmarks.xlsx
```

> Just press **Enter** at each prompt to accept the default shown in brackets.

---

## Prompts explained

| Prompt | What to enter | Example |
|---|---|---|
| Browser | `Chrome`, `Firefox`, or `Safari` | `Chrome` |
| Chrome profile | Directory name, email, or display name | `mohanreddy.tanguturi@gmail.com` |
| Folder path | Bookmark folder to export; blank = all | `Bookmarks Bar/Work` |
| Output file | Where to save the `.xlsx` file | `~/Desktop/bookmarks.xlsx` |

---

## Your Chrome profiles

| Profile | Account |
|---|---|
| Profile 1 | mtanguturi@salesforce.com |
| Profile 2 | mohanreddy.tanguturi@gmail.com |
| Profile 3 | mohan.tanguturi@ieee.org |
| Profile 24 | mohan.tanguturi@ieee.org |

---

## Notes

- Steps 1 and 2 only need to be done **once**. After that, just run Step 3 each time.
- The output file is an Excel `.xlsx` with columns: **Folder Path**, **Name**, **URL**.
- For **Safari**, grant your terminal Full Disk Access in *System Settings → Privacy & Security → Full Disk Access* first.
- For **Firefox**, the script automatically copies the database so you don't need to close Firefox before running.

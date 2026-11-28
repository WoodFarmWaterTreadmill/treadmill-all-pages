# Wood Farm Treadmill Pages

A lightweight replacement for the three separate diary repositories. This repository contains the public-facing pages and a local script that reads your Excel master workbook, generates the JSON files, and pushes only those generated files to GitHub.

**The master Excel workbook stays on your desktop. It is not copied into this repository or uploaded to GitHub.**

## No-install browser updater (Mac)

Open the browser updater at:

https://woodfarmwatertreadmill.github.io/treadmill-all-pages/update/

Choose your Excel workbook, paste a fine-grained GitHub token restricted to this repository with Contents read/write permission, and select **Update website**. The workbook is read locally in your browser; only the generated public diary and availability files are sent to GitHub. The token is used for that update only and is not stored by the page.

Create a fine-grained token at https://github.com/settings/personal-access-tokens/new. Select only this repository and grant Contents: Read and write. Keep the token private and set an expiry.

## One-time setup (optional command-line method)


1. Clone this repository to your computer.
2. Install Python 3.10+ and Git.
3. Open Terminal (Mac) or Terminal / PowerShell (Windows) in the repository folder.
4. Create a virtual environment and install the dependency:

   **Mac:**
   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   python -m pip install -r requirements.txt
   ```

   **Windows:**
   ```powershell
   py -m venv .venv
   .venv\Scripts\activate
   python -m pip install -r requirements.txt
   ```

5. Make sure Git is authenticated to your GitHub account.
6. Enable GitHub Pages (Settings → Pages → Deploy from a branch → `main` / root).

## Updating the pages on a Mac

After the one-time setup, either drag your latest `.xlsx` workbook onto `update_diaries.command`, or run:

```bash
./.venv/bin/python update_diaries.py "/path/to/Treadmill master excel.xlsx"
```

If macOS blocks the launcher the first time, right-click it in Finder, choose Open, and confirm.

## Updating the pages on Windows

Drag the workbook onto `update_diaries.bat`, or run:

```powershell
.venv\Scripts\python.exe update_diaries.py "C:\path\to\Treadmill master excel.xlsx"
```

## Test without publishing

Add `--no-push` to generate files locally without committing or pushing:

```bash
.venv/bin/python update_diaries.py "/path/to/workbook.xlsx" --no-push
```

## What the script does

- Finds the header row containing Date / Operator / Time.
- Reads future appointments with a date, employee and time.
- Treats rows with a date, employee and time but no horse, owner, session type or product as intentionally open slots for client enquiries.
- Generates one JSON diary per employee found in the workbook (including staff whose next appointment is not in the future).
- Creates or refreshes each employee's HTML diary page automatically.
- Generates the staff directory and client availability JSON.
- Adds new staff links to `/staff/` automatically on the next upload.
- Commits and pushes only the generated public-page data.
- Never copies the source workbook into the repository.

## Pages

- `/` — client availability and enquiry links
- `/staff/` — staff diary directory
- `/future-booked/` — all future booked appointments, grouped by date
- `/staff/shelly/` — Shelly's diary
- `/staff/michael/` — Michael's diary
- Additional employee diary pages are created automatically when the update script runs.

## Data and privacy

Only date, time, employee, horse, owner, product and session type are published. Invoice numbers, revenue, payment status, yard holds and the original workbook are not published.

The staff diary pages are public, as they were in the previous setup. GitHub Pages static pages do not provide per-employee authentication by themselves.

## Before switching over

Check the generated pages against your current pages and confirm operator spellings in the workbook. The script does not silently merge names such as `Muchael` into `Michael`.

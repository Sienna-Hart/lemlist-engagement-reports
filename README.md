# Lemlist Engagement Reports

A Python tool that turns Lemlist campaign activity into one ready-to-use Excel report, showing who replied, clicked and opened, and which companies are actually engaging with outreach emails.

## The problem

Lemlist shows opens and clicks one event at a time. Our team needed a quick view of **who** was engaging, **how often**, and **which companies** were warming up, without manual exports. Two things made the raw data misleading:

- **Bot activity.** Email security scanners "open" and "click" links automatically, inflating engagement.
- **Missing company names.** Leads uploaded straight into Lemlist often had no company field filled in, so many showed up as "Unknown Company."

## What it does

- Asks whether you want **all** active campaigns or **specific** ones (specific opens a checkbox window)
- Pulls the last **10 days** of **responses, clicks and opens** from the Lemlist API
- **Filters out bot opens and clicks** using Lemlist's bot detection flag
- **Fills in each person's details**: name, email, phone, company, job title, country, territory and LinkedIn. Missing companies fall back to the lead's full Lemlist record, then the email domain (skipping Gmail, Outlook, etc.)
- Builds **one styled Excel workbook with one tab per campaign** (named after the campaign). Each tab lists:
  - **Responses** first, including the reply text
  - then **Clicks**
  - then **Opens**

  with one row per person showing how many times they acted, most active first
- **Highlights** people with 3+ clicks or opens, and replies in green
- Saves the workbook into a folder named with the run date, e.g. `2026-12-08/Lemlist Report 2026-12-08 10-05.xlsx`
- Handles API pagination, rate limits and time zones, and stops paging early once it passes the 10-day window

<!-- Add a screenshot of a report here (use fake or blurred data):
![Example report](screenshot.png) -->

## Impact

<!-- Replace with your own numbers, e.g.: -->
_Replaced a manual weekly export process about 2 hours per week and gave the sales team a ranked list of engaged leads and accounts to follow up with._

## How to run it

1. Install [Python 3](https://www.python.org/downloads/). On Windows, tick **"Add python.exe to PATH"** during install.
2. Copy `config.example.txt` to `config.txt` and paste your Lemlist API key into it (Lemlist → profile icon → Settings → Integrations → Generate).
3. Double-click `Run Lemlist Report.bat`. On the first run it installs `openpyxl` automatically.
   (Or run `python -m pip install openpyxl`, then `python lemlist_report.py`.)
4. Type `all` or `specific`. When it finishes, the dated folder with the report opens automatically.

## Settings

Options at the top of `lemlist_report.py`:

| Setting | What it does |
| --- | --- |
| `DAYS_BACK` | How many days of activity to include (default 10) |
| `HIGHLIGHT_AT` | Highlight people with this many clicks/opens or more (default 3) |
| `EXCLUDE_BOTS` | Drop bot-flagged opens and clicks |
| `LOOKUP_LEAD_DETAILS` | Look up each person's full Lemlist record for title, phone and company |
| `ACTIVE_STATUSES` | Which campaign statuses count as active |

Run `python lemlist_report.py --debug` to print the raw fields Lemlist returns, for troubleshooting.

## Tech

Python · openpyxl · Lemlist REST API · tkinter

`config.txt` and generated reports are excluded via `.gitignore`, so API keys and lead data never end up in the repository.

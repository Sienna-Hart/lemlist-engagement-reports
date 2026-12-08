"""
Lemlist Report
--------------
Asks: ALL active campaigns, or SPECIFIC ones?
Then pulls the last 10 days of Responses, Clicks and Opens from lemlist
(bot opens/clicks removed) and saves ONE Excel file, one tab per campaign, in:

    Desktop / Lemlist Analytics / <today's date> / Lemlist Report <date> <time>.xlsx

Needs: config.txt (your lemlist API key) in the same folder as this script.
Run:   python lemlist_report.py
"""
import base64
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ----------------------------------------------------------------------------
# SETTINGS (safe to change)
# ----------------------------------------------------------------------------
DAYS_BACK = 10                 # how many days of activity to include
HIGHLIGHT_AT = 3               # highlight people with this many clicks/opens or more
EXCLUDE_BOTS = True            # remove opens/clicks lemlist marks as bots
LOOKUP_LEAD_DETAILS = True     # one extra lookup per person for title, phone, company...
ACTIVE_STATUSES = {"running"}  # which campaigns count as "active"
OUTPUT_ROOT = os.path.dirname(os.path.abspath(__file__))   # dated folders go next to this script
DEBUG = "--debug" in sys.argv  # python lemlist_report.py --debug  -> prints lemlist's field names

PAGE_SIZE = 100
MAX_PAGES = 500
FREE_EMAIL_DOMAINS = {
    "gmail.com", "googlemail.com", "yahoo.com", "yahoo.ca", "hotmail.com", "hotmail.ca",
    "outlook.com", "live.com", "msn.com", "aol.com", "icloud.com", "me.com", "proton.me",
    "protonmail.com", "gmx.de", "gmx.com", "web.de", "comcast.net", "att.net", "charter.net",
    "rogers.com", "bell.net", "shaw.ca", "telus.net",
}

# The three sections on every tab, in this order
SECTIONS = [
    ("emailsReplied", "RESPONSES", "Replies"),
    ("emailsClicked", "CLICKS", "Clicks"),
    ("emailsOpened", "OPENS", "Opens"),
]


# ----------------------------------------------------------------------------
# 1. API KEY
# ----------------------------------------------------------------------------
def get_api_key():
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.txt")
    try:
        with open(path, "r", encoding="utf-8-sig") as f:
            key = f.read().strip()
        if key and "PASTE" not in key.upper():
            return key
    except FileNotFoundError:
        pass
    print("[Error] No lemlist API key yet.")
    print(f"Open {path} in Notepad, paste your own lemlist API key")
    print("(lemlist > profile icon bottom-left > Settings > Integrations > Generate), then save.")
    return None


# ----------------------------------------------------------------------------
# 2. TALKING TO LEMLIST
# ----------------------------------------------------------------------------
def api_get(api_key, path, retries=3, quiet=False):
    url = f"https://api.lemlist.com/api/{path}"
    token = base64.b64encode(f":{api_key}".encode()).decode()
    for attempt in range(1, retries + 1):
        req = urllib.request.Request(url, headers={"Authorization": f"Basic {token}"})
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                return json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            if e.code == 429 and attempt < retries:          # too many requests: wait, retry
                time.sleep(2 * attempt)
                continue
            if e.code == 401:
                print("[Error] lemlist rejected the API key in config.txt (401).")
            elif not quiet:
                print(f"[API error] {e.code} on {path}")
            return None
        except Exception as e:
            if attempt < retries:
                time.sleep(1)
                continue
            if not quiet:
                print(f"[API error] {path}: {e}")
            return None


def as_list(payload):
    if isinstance(payload, list):
        return payload
    if isinstance(payload, dict):
        for k in ("campaigns", "activities", "data", "results"):
            if isinstance(payload.get(k), list):
                return payload[k]
    return []


def parse_time(s):
    try:
        return datetime.fromisoformat(str(s).replace("Z", "+00:00"))
    except Exception:
        return None


def get_campaigns(api_key):
    rows, seen, offset = [], set(), 0
    for _ in range(MAX_PAGES):
        batch = as_list(api_get(api_key, f"campaigns?version=v2&limit={PAGE_SIZE}&offset={offset}"))
        new = [c for c in batch if c.get("_id") not in seen]
        if not new:
            break
        seen.update(c.get("_id") for c in new)
        rows.extend(new)
        if len(batch) < PAGE_SIZE:
            break
        offset += PAGE_SIZE
    return rows


def get_activities(api_key, camp_id, typ, since_utc):
    """All activities of one type for one campaign, newer than since_utc."""
    rows, seen, offset = [], set(), 0
    for _ in range(MAX_PAGES):
        batch = as_list(api_get(
            api_key,
            f"activities?version=v2&campaignId={camp_id}&type={typ}&limit={PAGE_SIZE}&offset={offset}"))
        new = [a for a in batch if a.get("_id") not in seen]
        if not new:
            break
        seen.update(a.get("_id") for a in new)
        rows.extend(new)
        if len(batch) < PAGE_SIZE:
            break
        times = [t for t in (parse_time(a.get("createdAt")) for a in batch) if t]
        if len(times) > 1 and times[0] >= times[-1] and min(times) < since_utc:
            break                               # newest-first and we've gone past the window
        offset += PAGE_SIZE
        time.sleep(0.2)
    return [a for a in rows if (parse_time(a.get("createdAt")) or since_utc) >= since_utc]


# ----------------------------------------------------------------------------
# 3. PERSON DETAILS (company, title, phone, LinkedIn...)
# ----------------------------------------------------------------------------
def _norm(k):
    return "".join(ch for ch in str(k).lower() if ch.isalnum())


def _walk(obj):
    if isinstance(obj, dict):
        yield obj
        for v in obj.values():
            yield from _walk(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from _walk(v)


def find(records, names):
    """First non-empty value whose field name matches one of names (ignores case, _ and -)."""
    want = [_norm(n) for n in names]
    for wanted in want:                          # respect the order of names
        for rec in records:
            for d in _walk(rec):
                for k, v in d.items():
                    if _norm(k) == wanted and isinstance(v, (str, int, float)):
                        v = str(v).strip()
                        if v and v.lower() not in {"unknown", "n/a", "na", "none", "null", "-"}:
                            return v
    return ""


def lead_details(api_key, email, cache):
    if email in cache:
        return cache[email]
    payload = api_get(api_key, f"leads/{urllib.parse.quote(email)}?version=v2", retries=2, quiet=True)
    if DEBUG and not cache:
        print(f"   [debug] lead record for {email}: {json.dumps(payload)[:1500]}")
    cache[email] = payload or {}
    time.sleep(0.15)
    return cache[email]


def person_info(api_key, email, acts, cache):
    recs = list(acts)
    if LOOKUP_LEAD_DETAILS:
        recs.append(lead_details(api_key, email, cache))
    company = find(recs, ["leadCompanyName", "companyName", "company", "accountName", "organization"])
    if not company:
        domain = email.split("@")[-1].lower()
        company = domain if domain not in FREE_EMAIL_DOMAINS else ""
    return {
        "first": find(recs, ["leadFirstName", "firstName"]),
        "last": find(recs, ["leadLastName", "lastName"]),
        "email": email,
        "phone": find(recs, ["leadPhone", "phone", "phoneNumber", "mobilePhone"]),
        "company": company,
        "title": find(recs, ["leadJobTitle", "jobTitle", "title", "position"]),
        "country": find(recs, ["country", "leadCountry", "countryCode"]),
        "territory": find(recs, ["territory", "salesTerritory"]),
        "linkedin": find(recs, ["linkedinUrl", "leadLinkedinUrl", "linkedin"]),
    }


def reply_text(a):
    txt = find([a], ["text", "message", "body", "replyText", "snippet", "content"])
    txt = re.sub(r"<[^>]+>", " ", txt)
    txt = re.split(r"\n\s*(?:On .{5,200}wrote:|From: |-----Original Message-----)", txt)[0]
    return re.sub(r"\s+", " ", txt).strip()[:500]


# ----------------------------------------------------------------------------
# 4. CHOOSING CAMPAIGNS
# ----------------------------------------------------------------------------
def ask_all_or_specific():
    while True:
        ans = input("\nDo you want ALL active campaigns or SPECIFIC ones? Type all or specific: ").strip().lower()
        if ans in ("all", "a"):
            return "all"
        if ans in ("specific", "s"):
            return "specific"
        print("  Please type all or specific.")


def pick_with_checkboxes(campaigns):
    import tkinter as tk
    result = []
    root = tk.Tk()
    root.title("Lemlist Report - tick the campaigns you want")
    root.attributes("-topmost", True)
    tk.Label(root, text="Tick the campaigns you want, then click Run:",
             font=("Segoe UI", 11, "bold")).pack(padx=12, pady=(12, 6), anchor="w")
    box = tk.Frame(root)
    box.pack(fill="both", expand=True, padx=12)
    canvas = tk.Canvas(box, width=520, height=min(28 * len(campaigns), 450), highlightthickness=0)
    bar = tk.Scrollbar(box, orient="vertical", command=canvas.yview)
    inner = tk.Frame(canvas)
    inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0, 0), window=inner, anchor="nw")
    canvas.configure(yscrollcommand=bar.set)
    canvas.pack(side="left", fill="both", expand=True)
    bar.pack(side="right", fill="y")
    canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))
    ticks = []
    for c in campaigns:
        v = tk.BooleanVar(value=False)
        tk.Checkbutton(inner, text=c.get("name", "?"), variable=v, anchor="w",
                       font=("Segoe UI", 10)).pack(fill="x", anchor="w")
        ticks.append(v)

    def run():
        result.extend(c for c, v in zip(campaigns, ticks) if v.get())
        root.destroy()

    btns = tk.Frame(root)
    btns.pack(fill="x", padx=12, pady=12)
    tk.Button(btns, text="Select all", command=lambda: [v.set(True) for v in ticks]).pack(side="left")
    tk.Button(btns, text="Clear", command=lambda: [v.set(False) for v in ticks]).pack(side="left", padx=6)
    tk.Button(btns, text="Cancel", command=root.destroy).pack(side="right")
    tk.Button(btns, text="Run", font=("Segoe UI", 10, "bold"), command=run).pack(side="right", padx=6)
    root.after(100, root.focus_force)
    root.mainloop()
    return result


def pick_by_number(campaigns):
    for i, c in enumerate(campaigns, 1):
        print(f"  {i}. {c.get('name', '?')}")
    raw = input("Type the numbers you want (e.g. 1,3,5 or 2-4): ").strip()
    picked = set()
    for part in raw.split(","):
        part = part.strip()
        try:
            if "-" in part:
                a, b = part.split("-", 1)
                picked.update(range(int(a), int(b) + 1))
            elif part:
                picked.add(int(part))
        except ValueError:
            pass
    return [campaigns[n - 1] for n in sorted(picked) if 1 <= n <= len(campaigns)]


# ----------------------------------------------------------------------------
# 5. EXCEL
# ----------------------------------------------------------------------------
NAVY = PatternFill("solid", start_color="1F3A5F")
SECTION_FILL = PatternFill("solid", start_color="D9E2F3")
HIGHLIGHT = PatternFill("solid", start_color="FFE699")
REPLY_FILL = PatternFill("solid", start_color="E2EFDA")
THIN = Side(style="thin", color="D0D0D0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

COLUMNS = [  # (header, key, width)
    ("Times", "count", 8), ("First name", "first", 14), ("Last name", "last", 16),
    ("Email", "email", 32), ("Phone", "phone", 16), ("Company", "company", 26),
    ("Job title", "title", 28), ("Country", "country", 9), ("Territory", "territory", 10),
    ("LinkedIn", "linkedin", 30), ("Last activity", "last_at", 17),
    ("Email subject", "subject", 40), ("Step", "step", 6), ("Sent by", "sender", 16),
]


def safe_sheet_name(name, used):
    base = re.sub(r"[\[\]:*?/\\]", "-", name).strip().strip("'")[:31] or "Campaign"
    out, n = base, 2
    while out.lower() in used:
        suffix = f" ({n})"
        out = base[:31 - len(suffix)] + suffix
        n += 1
    used.add(out.lower())
    return out


def summarize(acts, api_key, cache, typ):
    """Group activities by person -> one row each, most active first."""
    by_person = {}
    for a in acts:
        email = str(a.get("leadEmail") or "").strip().lower()
        if email:
            by_person.setdefault(email, []).append(a)
    rows = []
    for email, items in by_person.items():
        items.sort(key=lambda a: str(a.get("createdAt", "")), reverse=True)
        latest = items[0]
        info = person_info(api_key, email, items, cache)
        t = parse_time(latest.get("createdAt"))
        info.update({
            "count": len(items),
            "last_at": t.astimezone().strftime("%Y-%m-%d %H:%M") if t else "",
            "subject": find([latest], ["subject", "emailSubject"]),
            "step": find([latest], ["sequenceStep", "stepIndex"]),
            "sender": find([latest], ["sendUserName", "sendUserEmail"]),
        })
        if typ == "emailsReplied":
            info["reply"] = reply_text(latest)
        rows.append(info)
    rows.sort(key=lambda r: (-r["count"], r["company"].lower(), r["last"].lower()))
    return rows


def write_tab(ws, camp_name, sections, since_local, now_local):
    cols = COLUMNS
    ws["A1"] = camp_name
    ws["A1"].font = Font(size=14, bold=True)
    ws["A2"] = (f"Activity from {since_local:%b %d} to {now_local:%b %d, %Y} "
                f"(last {DAYS_BACK} days) · bot opens/clicks removed · "
                f"highlighted = {HIGHLIGHT_AT}+ times")
    ws["A2"].font = Font(italic=True, color="666666")
    r = 4
    for typ, title, label in sections:
        rows = sections[(typ, title, label)]
        extra = [("Reply", "reply", 60)] if typ == "emailsReplied" else []
        heads = cols + extra
        ws.cell(row=r, column=1, value=f"{title} — {len(rows)} {'person' if len(rows) == 1 else 'people'}")
        ws.cell(row=r, column=1).font = Font(bold=True, size=12, color="1F3A5F")
        for c in range(1, len(heads) + 1):
            ws.cell(row=r, column=c).fill = SECTION_FILL
        r += 1
        for c, (h, _, _) in enumerate(heads, 1):
            cell = ws.cell(row=r, column=c, value=h if h != "Times" else label)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = NAVY
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER
        r += 1
        if not rows:
            ws.cell(row=r, column=1, value=f"No {label.lower()} in the last {DAYS_BACK} days.").font = \
                Font(italic=True, color="888888")
            r += 1
        for row in rows:
            hl = REPLY_FILL if typ == "emailsReplied" else (HIGHLIGHT if row["count"] >= HIGHLIGHT_AT else None)
            for c, (_, key, _) in enumerate(heads, 1):
                cell = ws.cell(row=r, column=c, value=row.get(key, ""))
                cell.border = BORDER
                cell.alignment = Alignment(vertical="top", wrap_text=(key == "reply"))
                if hl:
                    cell.fill = hl
            ws.cell(row=r, column=1).font = Font(bold=True)
            ws.cell(row=r, column=1).alignment = Alignment(horizontal="center", vertical="top")
            r += 1
        r += 1
    widths = cols + [("Reply", "reply", 60)]
    for c, (_, _, w) in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=c).column_letter].width = w


# ----------------------------------------------------------------------------
# MAIN
# ----------------------------------------------------------------------------
def main():
    print("=== Lemlist Report ===")
    api_key = get_api_key()
    if not api_key:
        input("Press Enter to close.")
        return

    print("Reading your campaigns from lemlist...")
    campaigns = [c for c in get_campaigns(api_key)
                 if str(c.get("status", "")).lower() in ACTIVE_STATUSES]
    if not campaigns:
        print("No active campaigns found (or the API key didn't work).")
        input("Press Enter to close.")
        return
    campaigns.sort(key=lambda c: c.get("name", "").lower())
    print(f"Found {len(campaigns)} active campaigns.")
    if DEBUG:
        print(f"   [debug] campaign fields: {sorted(campaigns[0].keys())}")

    if ask_all_or_specific() == "specific":
        try:
            campaigns = pick_with_checkboxes(campaigns)
        except Exception as e:
            print(f"(Checkbox window didn't open: {e}. Pick by number instead.)")
            campaigns = pick_by_number(campaigns)
        if not campaigns:
            print("Nothing selected.")
            input("Press Enter to close.")
            return

    now_local = datetime.now().astimezone()
    since_local = (now_local - timedelta(days=DAYS_BACK)).replace(hour=0, minute=0, second=0, microsecond=0)
    since_utc = since_local.astimezone(timezone.utc)

    wb = Workbook()
    wb.remove(wb.active)
    used_names, cache, bots = set(), {}, 0
    for i, camp in enumerate(campaigns, 1):
        name = camp.get("name", "Unknown campaign")
        print(f"[{i}/{len(campaigns)}] {name}")
        sections = {}
        for typ, title, label in SECTIONS:
            acts = get_activities(api_key, camp.get("_id"), typ, since_utc)
            if DEBUG and acts:
                print(f"   [debug] {typ} fields: {sorted(acts[0].keys())}")
            if EXCLUDE_BOTS and typ != "emailsReplied":
                human = [a for a in acts if str(a.get("bot", "")).strip().lower() not in ("true", "1", "yes")]
                bots += len(acts) - len(human)
                acts = human
            sections[(typ, title, label)] = summarize(acts, api_key, cache, typ)
            print(f"   {label}: {len(sections[(typ, title, label)])} people")
        write_tab(wb.create_sheet(safe_sheet_name(name, used_names)), name, sections, since_local, now_local)

    folder = os.path.join(OUTPUT_ROOT, now_local.strftime("%Y-%m-%d"))
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, f"Lemlist Report {now_local:%Y-%m-%d %H-%M}.xlsx")
    wb.save(path)
    print(f"\nDone. Removed {bots} bot opens/clicks.")
    print(f"Saved: {path}")
    try:
        os.startfile(folder)                     # opens the folder (Windows)
    except Exception:
        pass
    input("Press Enter to close.")


if __name__ == "__main__":
    main()

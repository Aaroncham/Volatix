"""
Reddit Lead Finder — Retail Investor Intent Signals
======================================================
Surfaces Reddit posts where people are actively asking for the kind of
thing Volatix does — "review my portfolio", "am I too concentrated",
"portfolio risk" — so you can reach out to them personally.

IMPORTANT — READ BEFORE RUNNING
--------------------------------
Reddit's free API tier (100 queries/minute per OAuth client) is scoped to
personal/non-commercial use. Using it for business lead generation is,
strictly, commercial use — Reddit's terms say that requires a separately
negotiated paid agreement. This script is built to run at deliberately low
volume (a handful of subreddits, one fetch each, a few times a week) rather
than continuous/high-volume polling, but the underlying ToS position
doesn't change with volume. If this ever becomes a meaningful, ongoing
part of how Volatix generates leads, it's worth revisiting — either
applying for Reddit's commercial API access, or leaning more on the other
channels (podcast hosts, competitor review mining) that don't carry this
same restriction.

This script does NOT scrape Reddit or bypass authentication — Reddit
blocks unauthenticated access and treats unauthorized scraping as a ToS
violation. It only uses the official API via PRAW (Reddit's own Python
library), with your own registered OAuth app.

NO AUTOMATED OUTREACH — by design, this script only surfaces leads into a
spreadsheet. It never sends Reddit messages/DMs. Reddit's spam detection
and community norms are unforgiving of bot-like unsolicited contact —
worse than Twitch, even. Reach out to people manually, the same way you
would to the content creators.

SETUP
-----
1. Register a Reddit app at https://www.reddit.com/prefs/apps
   -> "are you a developer? create an app..." -> type: "script"
   -> redirect uri can just be http://localhost:8080

2. pip install praw openpyxl python-dotenv

3. Add these three lines to creator_var.env (same file used by the
   content creator scraper — no need for a separate one):
   REDDIT_CLIENT_ID=...
   REDDIT_CLIENT_SECRET=...
   REDDIT_USER_AGENT=windows:volatix-lead-finder:v1.0 (by /u/YOUR_REDDIT_USERNAME)

   Reddit requires a descriptive user agent identifying the app and you —
   generic ones get rate-limited harder.

OUTPUT
------
A single workbook, reddit_leads.xlsx, in the same folder as this script,
with the same "Leads" + "Run Log" sheet structure as creators.xlsx —
Outreach Status is preserved across runs, new leads are highlighted.
"""

import os
import time
from datetime import date, datetime, timezone

import praw
import prawcore
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

try:
    from dotenv import load_dotenv
    _ENV_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "creator_var.env")
    load_dotenv(dotenv_path=_ENV_PATH)
except ImportError:
    pass

# ── CONFIG ────────────────────────────────────────────────────────────────

REDDIT_CLIENT_ID = os.environ.get("REDDIT_CLIENT_ID", "")
REDDIT_CLIENT_SECRET = os.environ.get("REDDIT_CLIENT_SECRET", "")
REDDIT_USER_AGENT = os.environ.get("REDDIT_USER_AGENT", "")

# Kept deliberately small and specific — this is a low-volume, occasional
# script, not a continuous monitor.
SUBREDDITS = [
    "UKPersonalFinance",
    "FIREUK",
    "investing",
    "Bogleheads",
    "stocks",
    "personalfinance",
    "StockMarket",
]

# Phrases that signal someone actually wants a portfolio/risk review —
# i.e. exactly what Volatix does. Matched against title + post body.
INTENT_PHRASES = [
    "review my portfolio",
    "rate my portfolio",
    "critique my portfolio",
    "portfolio review",
    "too concentrated",
    "overexposed",
    "am i overexposed",
    "am i too concentrated",
    "portfolio risk",
    "diversify my portfolio",
    "asset allocation help",
    "portfolio feedback",
]

# Same idea as the creator scraper — drop posts that are really about
# something off-target even if they matched an intent phrase above.
CONTENT_EXCLUDE_TERMS = [
    "crypto", "cryptocurrency", "bitcoin", "ethereum", "altcoin", "nft",
]

POSTS_PER_SUBREDDIT = 100   # how many recent posts to scan per subreddit
MIN_UPVOTES = 0             # raise this to filter out very low-engagement posts

# Optional: copy the finished workbook to a second location (see
# creator_scraper.py's SHARED_OUTPUT_PATH for the full explanation).
SHARED_OUTPUT_PATH = os.environ.get("REDDIT_SHARED_OUTPUT_PATH", "").strip()

OUTPUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "reddit_leads.xlsx")
SHEET_NAME = "Leads"
LOG_SHEET_NAME = "Run Log"
COLUMNS = [
    "Subreddit", "Title", "Post URL", "Author", "Upvotes", "Matched Phrases",
    "Snippet", "Posted Date", "Outreach Status", "First Seen", "Last Seen",
]
OUTREACH_STATUS_OPTIONS = [
    "", "Contacted", "Replied - Interested", "Replied - Not Interested",
    "Declined", "Signed Up",
]


def is_relevant(text):
    lowered = text.lower()
    return not any(term in lowered for term in CONTENT_EXCLUDE_TERMS)


def find_matched_phrases(text):
    lowered = text.lower()
    return [p for p in INTENT_PHRASES if p in lowered]


# ── REDDIT ────────────────────────────────────────────────────────────────

def get_reddit_client():
    reddit = praw.Reddit(
        client_id=REDDIT_CLIENT_ID,
        client_secret=REDDIT_CLIENT_SECRET,
        user_agent=REDDIT_USER_AGENT,
    )
    reddit.read_only = True
    return reddit


def scrape_reddit():
    if not (REDDIT_CLIENT_ID and REDDIT_CLIENT_SECRET and REDDIT_USER_AGENT):
        print("[Reddit] Skipped — REDDIT_CLIENT_ID/SECRET/USER_AGENT not set.")
        return []

    reddit = get_reddit_client()
    results = []

    for sub_name in SUBREDDITS:
        try:
            subreddit = reddit.subreddit(sub_name)
            count = 0
            matched_count = 0
            # One fetch per subreddit covers every intent phrase at once —
            # far more quota-friendly than searching per-phrase.
            for submission in subreddit.new(limit=POSTS_PER_SUBREDDIT):
                count += 1
                title = submission.title or ""
                body = submission.selftext or ""
                combined = f"{title} {body}"

                matches = find_matched_phrases(combined)
                if not matches:
                    continue
                if not is_relevant(combined):
                    continue
                if submission.score < MIN_UPVOTES:
                    continue

                author = str(submission.author) if submission.author else "[deleted]"
                posted = datetime.fromtimestamp(
                    submission.created_utc, tz=timezone.utc
                ).date().isoformat()

                results.append({
                    "subreddit": sub_name,
                    "title": title,
                    "post_url": f"https://www.reddit.com{submission.permalink}",
                    "author": author,
                    "upvotes": submission.score,
                    "matched_phrases": ", ".join(matches),
                    "snippet": (title + " — " + body)[:200].replace("\n", " "),
                    "posted_date": posted,
                })
                matched_count += 1

            print(f"  r/{sub_name} -> scanned {count} posts, {matched_count} matched")
        except prawcore.exceptions.PrawcoreException as e:
            print(f"  r/{sub_name} -> ERROR: {e}")
        time.sleep(0.5)  # polite pacing between subreddits

    print(f"[Reddit] {len(results)} posts matched criteria.")
    return results


# ── WORKBOOK (persistent, builds each run) ──────────────────────────────

def load_existing(path):
    if not os.path.exists(path):
        return {}
    wb = load_workbook(path)
    if SHEET_NAME not in wb.sheetnames:
        return {}
    sheet = wb[SHEET_NAME]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}
    idx = {h: i for i, h in enumerate(header_row)}
    existing = {}
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if not row or "Post URL" not in idx or not row[idx["Post URL"]]:
            continue
        url = row[idx["Post URL"]]
        existing[url] = {h: row[i] for h, i in idx.items() if i < len(row)}
    return existing


def merge_results(existing, new_results):
    """Update existing rows in place, add brand-new ones. Preserves manual
    edits to 'Outreach Status' and the original 'First Seen' date."""
    today = date.today().isoformat()
    merged = {url: dict(rec) for url, rec in existing.items()}
    new_urls = set()

    for r in new_results:
        url = r["post_url"]
        if url in merged:
            rec = merged[url]
            rec["Upvotes"] = r["upvotes"]
            rec["Matched Phrases"] = r["matched_phrases"]
            rec["Last Seen"] = today
        else:
            merged[url] = {
                "Subreddit": r["subreddit"],
                "Title": r["title"],
                "Post URL": url,
                "Author": r["author"],
                "Upvotes": r["upvotes"],
                "Matched Phrases": r["matched_phrases"],
                "Snippet": r["snippet"],
                "Posted Date": r["posted_date"],
                "Outreach Status": "",
                "First Seen": today,
                "Last Seen": today,
            }
            new_urls.add(url)

    return merged, new_urls


def write_workbook(path, merged, new_urls, run_stats=None):
    if os.path.exists(path):
        wb = load_workbook(path)
        if SHEET_NAME in wb.sheetnames:
            del wb[SHEET_NAME]
        sheet = wb.create_sheet(SHEET_NAME, 0)
    else:
        wb = Workbook()
        sheet = wb.active
        sheet.title = SHEET_NAME

    header_font = Font(name="Arial", bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="CC4125")  # Reddit-orange-ish, just for visual distinction from creators.xlsx
    new_row_fill = PatternFill("solid", fgColor="FFF2CC")
    default_font = Font(name="Arial")
    link_font = Font(name="Arial", color="0563C1", underline="single")

    sheet.append(COLUMNS)
    for cell in sheet[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    rows = sorted(
        merged.values(),
        key=lambda r: (r.get("Subreddit", ""), -int(r.get("Upvotes") or 0)),
    )

    url_col_idx = COLUMNS.index("Post URL") + 1

    for rec in rows:
        row_idx = sheet.max_row + 1
        sheet.append([rec.get(col, "") for col in COLUMNS])
        is_new = rec.get("Post URL") in new_urls
        for col_idx in range(1, len(COLUMNS) + 1):
            cell = sheet.cell(row=row_idx, column=col_idx)
            cell.font = default_font
            if is_new:
                cell.fill = new_row_fill

        url_cell = sheet.cell(row=row_idx, column=url_col_idx)
        if url_cell.value:
            url_cell.hyperlink = url_cell.value
            url_cell.font = link_font

    widths = [16, 45, 42, 18, 9, 30, 55, 12, 20, 12, 12]
    for i, w in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(i)].width = w

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    status_col_letter = get_column_letter(COLUMNS.index("Outreach Status") + 1)
    options_formula = '"' + ",".join(o if o else " " for o in OUTREACH_STATUS_OPTIONS) + '"'
    dv = DataValidation(type="list", formula1=options_formula, allow_blank=True)
    sheet.add_data_validation(dv)
    dv.add(f"{status_col_letter}2:{status_col_letter}10000")

    if run_stats:
        if LOG_SHEET_NAME not in wb.sheetnames:
            log_sheet = wb.create_sheet(LOG_SHEET_NAME)
            log_sheet.append(["Run Date/Time", "New Leads", "Total Tracked", "Posts Scanned"])
            for cell in log_sheet[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center")
            for i, w in enumerate([20, 12, 14, 14], start=1):
                log_sheet.column_dimensions[get_column_letter(i)].width = w
            log_sheet.freeze_panes = "A2"
        else:
            log_sheet = wb[LOG_SHEET_NAME]

        log_sheet.append([
            run_stats["timestamp"], run_stats["new_count"],
            run_stats["total_count"], run_stats["scanned_count"],
        ])
        for cell in log_sheet[log_sheet.max_row]:
            cell.font = default_font

    wb.save(path)


# ── SHARING ───────────────────────────────────────────────────────────────

def copy_to_shared_location(source_path, shared_path):
    if not shared_path:
        return
    import shutil
    try:
        parent = os.path.dirname(shared_path)
        if parent:
            os.makedirs(parent, exist_ok=True)
        shutil.copy2(source_path, shared_path)
        print(f"Copied workbook -> {shared_path}")
    except OSError as e:
        print(f"WARNING: could not copy workbook to shared location ({shared_path}): {e}")


# ── MAIN ──────────────────────────────────────────────────────────────────

def main():
    results = scrape_reddit()

    existing = load_existing(OUTPUT_FILE)
    merged, new_urls = merge_results(existing, results)

    run_stats = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "new_count": len(new_urls),
        "total_count": len(merged),
        "scanned_count": len(SUBREDDITS) * POSTS_PER_SUBREDDIT,
    }
    write_workbook(OUTPUT_FILE, merged, new_urls, run_stats)
    copy_to_shared_location(OUTPUT_FILE, SHARED_OUTPUT_PATH)

    print(f"\nDone. {len(merged)} total leads tracked ({len(new_urls)} new this run).")
    print(f"Workbook: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()

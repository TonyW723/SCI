# SCI — Safety Coaching Competitor & Market Watch

A weekly Claude Code Routine that tracks what competitors of Safety
Coach International (SCI) are doing, plus genuinely new activity in the
safety coaching market, and reports it as a short digest with a
"so what for SCI" view.

## Why not scrape LinkedIn directly?

LinkedIn requires a login to browse most content and its Terms of
Service prohibit automated scraping; there is no public API for
searching third-party company posts. Instead, this monitor uses public
web search (and, where the environment allows, reading competitors'
public web pages) to surface company announcements and publicly
indexed LinkedIn posts/articles, which is reliable and ToS-clean.

## How it is set up

- **Branch:** everything lives on `main` (the default branch). There are
  no other working branches.
- **Session:** one dedicated Claude Code session ("Safety Coaching
  Monitor"), created with this repo attached at `main`.
- **Schedule:** a Routine wakes that session every Monday at 01:00 UTC
  (9am Perth) and asks it to follow the run procedure below.
- **Watchlist:** `monitor/watchlist.json` — the named competitors, each
  with a `baseline` (last known state of its coaching offer) that each
  run compares against. Also lists businesses to **exclude** (SCI
  itself). Tony edits this file to add or remove competitors.
- **Reports:** `monitor/reports/` — the cumulative Excel tracker
  (rebuilt weekly) and monthly Word reports, in SCI branding.
- **State:** `monitor/seen.json` — every item already reported, used so
  each digest shows only new items. Entries from 2026-12-09 onward also
  carry `type`, `region` and `published_date`.

## Weekly run procedure

The session follows these steps on every run. Edit this section to
change what the monitor does; the next run picks it up.

1. **Health check.** `git fetch origin main`, check out `main`, and
   `git pull`. If the fetch or pull fails, stop: send a push
   notification starting "Safety monitor FAILED:" with the exact error,
   and repeat it as the first line of the reply.
2. **Search window.** From the latest `date_first_seen` in
   `monitor/seen.json` to today. If that is more than 7 days, cover the
   whole gap (a run was missed).
3. **Competitor watch (main part of the run).** For each competitor in
   `monitor/watchlist.json`:
   - Check for changes against its `baseline`: new or changed courses,
     programs or public dates; pricing; accreditations (e.g. NEBOSH,
     IOSH); books, reports or research; partnerships, major clients or
     case studies; new markets or offices; leadership hires.
   - Read the competitor's own website with
     `python3 -I monitor/fetch_text.py <url>` (goes through the session
     proxy; the competitor hosts are on the environment's allowlist —
     the WebFetch tool cannot resolve them, so don't use it). Also look
     at their news/blog/events pages where linked. Add web search on the
     competitor's name plus terms like "coaching", "safety leadership",
     "course", "2026"/"2027". Where a competitor has a `fetch_note`,
     follow it. If a site fails, say so in the digest.
     A new competitor needs its host added to the environment allowlist
     (ask Tony to approve).
   - Only report a change you can tie to a source. If a competitor's
     website is "TBC", search its name and note in the digest that the
     website is still unconfirmed.
   - When a change is reported, update that competitor's `baseline` and
     `baseline_date`.
4. **Open discovery (secondary).** Search the public web (never log in
   to or scrape LinkedIn) for new safety coaching activity using:
   "safety coaching", "safety coach" (business/service context),
   "behavioural/behavior-based safety coaching", "safety culture
   coaching", "workplace safety coaching", "safety leadership
   coaching" — combined with `linkedin.com`, the current month/year,
   "launch", "announces", "new program" where useful. Include an item
   **only if** it has a publication or event date inside the search
   window (or an upcoming event first announced in it). Do not log
   evergreen service pages or old articles. Prioritise Australia/NZ;
   include international items only when they signal a trend or come
   from a potential new entrant to the AU market.
5. **Dedup and exclude.** Market items: drop anything whose URL is
   already in `monitor/seen.json`, or from a business already logged
   unless it is a genuinely new development. Competitor items: dedup
   against the competitor's `baseline` (not by URL); log them with the
   URL plus `#YYYY-MM-DD` of the run so later changes on the same page
   are not dropped. Always drop anything from businesses in the
   watchlist's `exclude` list (SCI itself).
6. **Digest.** Reply in this structure, kept brief:
   - **Headline** (2–3 lines): the week's most important signal for SCI.
   - **Competitor moves:** competitor, what changed, link, and one line
     "So what for SCI".
   - **Market signals:** new entrants, trends, events — same format.
   - If nothing is new, say so in one line. Never pad a quiet week.
   - Note any competitor that could not be checked (and why).
7. **Save.** Append new items to `monitor/seen.json` (`url`, `business`,
   `summary`, `date_first_seen` = today, `type` = `competitor` or
   `market`, `region`, `published_date` where known, `so_what` = the
   digest's "So what for SCI" line), and save any
   updated baselines in `monitor/watchlist.json`. Commit as
   `Weekly monitor: N new items (YYYY-MM-DD)` and push to `main`. If
   nothing changed, skip the commit. If the push fails, send a
   "Safety monitor FAILED:" push notification with the error.
8. **Reports.** Build the SCI-branded reports (brand settings in
   `monitor/brand.py`, logo in `monitor/assets/`):
   - If `import docx, openpyxl` fails, run
     `python3 -m pip install -q python-docx openpyxl defusedxml`.
   - **Every run:** `python3 monitor/build_excel.py YYYY-MM-DD` (today)
     rebuilds `monitor/reports/SCI Competitor Watch.xlsx` from
     `seen.json` and `watchlist.json`. Recalculate it with the xlsx
     skill's `recalc.py` when available, and check it reports no errors.
   - **First run of each month:** write
     `monitor/reports/narrative/YYYY-MM.json` for the previous month
     (same keys as `2026-12.json`: covers, headline, price_intro,
     market_none, actions, coverage), in Tony's voice: Australian
     English, no em dashes, no banned words (check with
     `brand.style_check`). Then run
     `python3 monitor/build_word.py YYYY-MM YYYY-MM-DD` to produce
     `SCI Competitor Watch - <Month YYYY>.docx`. Render it to PDF and
     look at it; keep it to 2 to 3 pages by cutting words, not text size.
   - Attach the Excel file (and the Word report when one is made) to
     the reply with SendUserFile.
   - Upload the same files to OneDrive per `monitor/onedrive.json`
     (replace existing). If the upload is refused, say so in one line
     in the digest and carry on; don't retry.
   - Commit the reports with the run's other changes.
9. **Notify.** Send a push notification with a one-line summary that
   leads with the most important item (e.g. "Safety monitor: ISCL
   launched 2027 cohorts; 2 other items").
10. **Monthly roll-up.** On the first run of each month, add a short
   "Last month in review" section to the digest: 3–5 bullets on trends
   across competitors and the market, and any suggested watchlist
   additions or removals for Tony to approve.
11. Keep replies brief; this session runs indefinitely and its history
    grows each week.

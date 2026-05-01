Welcome to the bcn-transit-tracker wiki!
<html><head></head><body><h1>BCN Transit Tracker — Wiki</h1>
<p><strong>Bay City News | Data Team</strong>
Maintained by Andres Jimenez Larios (@alariosjx)</p>
<hr>
<h2>Table of Contents</h2>
<ol>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#1-what-is-this-system">What is this system?</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#2-understanding-the-excel-deliverable">Understanding the Excel deliverable</a>
<ul>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#summary-tab--start-here">Summary tab — start here</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#master-tab--full-dataset">Master tab — full dataset</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#monthly-pivot-tab">Monthly Pivot tab</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#year-over-year-tab">Year-over-Year tab</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#readme-tab">ReadMe tab</a></li>
</ul>
</li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#3-understanding-the-numbers">Understanding the numbers</a>
<ul>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#what-is-an-exit">What is an "exit"?</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#what-is-upt">What is UPT?</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#why-do-bartgov-and-ntd-numbers-differ">Why do bart.gov and NTD numbers differ?</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#what-does-provisional-mean">What does "provisional" mean?</a></li>
</ul>
</li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#4-how-we-collect-the-data">How we collect the data</a>
<ul>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#source-1--bart-daily-exits-page">Source 1 — BART daily exits page</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#source-2--bart-official-monthly-xls">Source 2 — BART official monthly XLS</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#source-3--national-transit-database-ntd">Source 3 — National Transit Database (NTD)</a></li>
</ul>
</li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#5-how-we-clean-and-format-the-data">How we clean and format the data</a>
<ul>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#daily--monthly-aggregation">Daily → monthly aggregation</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#merging-sources">Merging sources</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#variance-flagging">Variance flagging</a></li>
</ul>
</li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#6-sanity-checks--how-we-verify-the-numbers">Sanity checks — how we verify the numbers</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#7-automation--how-this-runs-without-anyone-touching-it">Automation — how this runs without anyone touching it</a></li>
<li><a href="https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#8-for-developers--adding-a-new-agency">For developers — adding a new agency</a></li>
</ol>
<hr>
<h2>1. What is this system?</h2>
<p>The BCN Transit Tracker is an automated pipeline that pulls Bay Area transit ridership data from official sources every weekday, cleans and cross-checks it, and produces a reporter-ready Excel file that anyone on the team can open and use — no coding required.</p>
<p><strong>What it produces:</strong></p>

File | What it is
-- | --
data/public/bcn_transit_master.xlsx | Five-tab Excel — the main reporter deliverable
data/public/bart_monthly.csv | Clean BART monthly ridership, ready to paste anywhere
data/public/datawrapper/bart_monthly_timeseries.csv | Ready to upload to Datawrapper or Flourish
data/public/datawrapper/bart_yoy_comparison.csv | Year-over-year comparison, formatted for bar charts
data/public/datawrapper/bart_recovery_tracker.csv | % of 2019 baseline, for recovery line charts


<p>Each workflow can also be triggered manually from the <strong>Actions</strong> tab on GitHub — click the workflow, then "Run workflow."</p>
<p><strong>What happens during a daily run:</strong></p>
<ol>
<li>GitHub spins up a fresh Ubuntu server</li>
<li>Checks out the repo</li>
<li>Installs Python dependencies from <code>requirements.txt</code></li>
<li>Runs <code>scrapers/agencies/bart.py</code> — fetches daily page + XLS files</li>
<li>Runs <code>scrapers/agencies/ntd.py</code> — queries Socrata API</li>
<li>Runs <code>merge/build_master.py</code> — merges sources, flags variances</li>
<li>Runs <code>export/to_excel.py</code> — builds the reporter Excel + Datawrapper CSVs</li>
<li>Commits any updated files in <code>data/public/</code> back to the repo</li>
</ol>
<p>The Excel in <code>data/public/bcn_transit_master.xlsx</code> on GitHub is always the most recent automated run.</p>
<p><strong>If a workflow fails:</strong></p>
<p>Go to the Actions tab, click the failed run, and read the error log. Common causes:</p>
<ul>
<li>bart.gov changed their page structure (check the HTML parsing)</li>
<li>NTD Socrata API is down (temporary — will self-resolve)</li>
<li>A new month's XLS isn't published yet (expected — falls back to daily sum)</li>
</ul>
<hr>
<h2>8. For developers — adding a new agency</h2>
<p>The system is designed to add agencies one at a time. Each agency needs:</p>
<ol>
<li>
<p><strong>A scraper</strong> — copy <code>scrapers/agencies/_template.py</code> and implement the four functions: <code>fetch()</code>, <code>parse()</code>, <code>normalize()</code>, <code>run()</code></p>
</li>
<li>
<p><strong>A config entry</strong> in <code>merge/config.py</code>:</p>
</li>
</ol>
<pre><code class="language-python">"muni": {
    "agency_name": "San Francisco Municipal Railway",
    "ntd_id": "90154",
    "ntd_modes": ["MB", "CC", "CR", "LR"],
    "primary_source": "agency_direct",
}
</code></pre>
<ol start="3">
<li>
<p><strong>Verification</strong> — run the scraper locally and compare against publicly reported numbers before merging</p>
</li>
<li>
<p><strong>A PR</strong> — another reporter should spot-check the numbers before it goes into the automated pipeline</p>
</li>
</ol>
<p>Current agency roadmap: BART (live) → Muni → AC Transit → Caltrain → VTA</p>
<hr>
<p><em>Questions? Contact Andres Jimenez Larios | ajlarios@baycitynews.com</em>
<em>GitHub: https://github.com/alariosjx/bcn-transit-tracker</em></p></body></html># BCN Transit Tracker — Wiki

**Bay City News | Data Team**
Maintained by Andres Jimenez Larios (@alariosjx)

---

## Table of Contents

1. [[What is this system?](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#1-what-is-this-system)](#1-what-is-this-system)
2. [[Understanding the Excel deliverable](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#2-understanding-the-excel-deliverable)](#2-understanding-the-excel-deliverable)
   - [[Summary tab — start here](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#summary-tab--start-here)](#summary-tab--start-here)
   - [[Master tab — full dataset](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#master-tab--full-dataset)](#master-tab--full-dataset)
   - [[Monthly Pivot tab](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#monthly-pivot-tab)](#monthly-pivot-tab)
   - [[Year-over-Year tab](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#year-over-year-tab)](#year-over-year-tab)
   - [[ReadMe tab](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#readme-tab)](#readme-tab)
3. [[Understanding the numbers](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#3-understanding-the-numbers)](#3-understanding-the-numbers)
   - [[What is an "exit"?](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#what-is-an-exit)](#what-is-an-exit)
   - [[What is UPT?](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#what-is-upt)](#what-is-upt)
   - [[Why do bart.gov and NTD numbers differ?](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#why-do-bartgov-and-ntd-numbers-differ)](#why-do-bartgov-and-ntd-numbers-differ)
   - [[What does "provisional" mean?](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#what-does-provisional-mean)](#what-does-provisional-mean)
4. [[How we collect the data](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#4-how-we-collect-the-data)](#4-how-we-collect-the-data)
   - [[Source 1 — BART daily exits page](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#source-1--bart-daily-exits-page)](#source-1--bart-daily-exits-page)
   - [[Source 2 — BART official monthly XLS](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#source-2--bart-official-monthly-xls)](#source-2--bart-official-monthly-xls)
   - [[Source 3 — National Transit Database (NTD)](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#source-3--national-transit-database-ntd)](#source-3--national-transit-database-ntd)
5. [[How we clean and format the data](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#5-how-we-clean-and-format-the-data)](#5-how-we-clean-and-format-the-data)
   - [[Daily → monthly aggregation](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#daily--monthly-aggregation)](#daily--monthly-aggregation)
   - [[Merging sources](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#merging-sources)](#merging-sources)
   - [[Variance flagging](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#variance-flagging)](#variance-flagging)
6. [[Sanity checks — how we verify the numbers](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#6-sanity-checks--how-we-verify-the-numbers)](#6-sanity-checks--how-we-verify-the-numbers)
7. [[Automation — how this runs without anyone touching it](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#7-automation--how-this-runs-without-anyone-touching-it)](#7-automation--how-this-runs-without-anyone-touching-it)
8. [[For developers — adding a new agency](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#8-for-developers--adding-a-new-agency)](#8-for-developers--adding-a-new-agency)

---

## 1. What is this system?

The BCN Transit Tracker is an automated pipeline that pulls Bay Area transit ridership data from official sources every weekday, cleans and cross-checks it, and produces a reporter-ready Excel file that anyone on the team can open and use — no coding required.

**What it produces:**

| File | What it is |
|---|---|
| `data/public/bcn_transit_master.xlsx` | Five-tab Excel — the main reporter deliverable |
| `data/public/bart_monthly.csv` | Clean BART monthly ridership, ready to paste anywhere |
| `data/public/datawrapper/bart_monthly_timeseries.csv` | Ready to upload to Datawrapper or Flourish |
| `data/public/datawrapper/bart_yoy_comparison.csv` | Year-over-year comparison, formatted for bar charts |
| `data/public/datawrapper/bart_recovery_tracker.csv` | % of 2019 baseline, for recovery line charts |

Everything in `data/public/` is committed to GitHub and updated automatically every weekday morning.

---

## 2. Understanding the Excel deliverable

Open `data/public/bcn_transit_master.xlsx`. The first tab you see is **Summary** — that's intentional. Start there.

### Summary tab — start here

The Summary tab is written for reporters, not data analysts. Every row is one agency. Every column answers a specific question in plain language.

| Column | What it tells you |
|---|---|
| **Agency** | The transit agency |
| **Latest Month** | The most recent month of data available |
| **Ridership** | Total exits or boardings for that month |
| **Source** | Where the number came from (bart.gov or NTD) |
| **YoY Change** | How this month compares to the same month last year, with raw numbers |
| **Month-over-Month** | How this month compares to the prior month |
| **Recovery vs 2019** | What percentage of pre-pandemic ridership has returned |
| **Noteworthy** | Plain-language flags — what's worth paying attention to |

**Color coding:**
- 🟢 Green row — strong year-over-year growth (more than 10% up)
- 🔴 Red row — notable decline (more than 10% down) or data quality concern
- 🟡 Yellow row — large month-over-month swing, provisional data, or a REVIEW flag worth checking

**Example of what you'll see:**

> Bay Area Rapid Transit | March 2026 | 5,403,169 | bart.gov | ▲ 20.0% vs Mar 2025 | ▼ 1.4% vs Feb 2026 | 50.1% of Mar 2019 | Provisional — partial month

This tells you: BART had its best month since before the pandemic, up 20% year-over-year, but we only have partial data for April so that number may change.

---

### Master tab — full dataset

Every row is one agency for one month, going back to 2002. This is the source of truth — all other tabs derive from this one.

Key columns to know:

| Column | Meaning |
|---|---|
| `value` | The primary ridership number (exits from bart.gov, or NTD UPT) |
| `source` | Where the number came from |
| `ntd_value` | What the National Transit Database reports for the same month |
| `variance_pct` | Percentage difference between `value` and `ntd_value` |
| `flag` | Blank (normal), REVIEW (5–10% variance), or INVESTIGATE (>10% variance) |
| `is_provisional` | True = incomplete month, number will change |

**Important:** A REVIEW flag does not mean the data is wrong. For BART specifically, exits (what bart.gov reports) will always run about 7–8% lower than NTD's adjusted UPT figure. This is expected and documented. See [[Why do bart.gov and NTD numbers differ?](https://claude.ai/chat/94afb30f-b655-4ae7-bd1c-1559b55d354b#why-do-bartgov-and-ntd-numbers-differ)](#why-do-bartgov-and-ntd-numbers-differ) below.

---

### Monthly Pivot tab

Wide format — one row per agency, columns are months in reverse chronological order (newest on the left). Good for a quick scan of trends across many months. Not designed for charting — use the Datawrapper CSVs for that.

---

### Year-over-Year tab

Shows the percentage change for each month compared to the same month in the prior year. Rows are sorted newest first. Color coded: green means up more than 5%, red means down more than 5%.

---

### ReadMe tab

Methodology notes and contact info. Always check this if you're publishing numbers — it explains the sources, what each flag means, and who to contact with questions.

---

## 3. Understanding the numbers

### What is an "exit"?

When BART reports ridership on bart.gov, they count **paid exits** — the number of times a passenger tapped out at a fare gate. One round trip counts as two exits (one at the destination, one on the way home). This is how BART has always counted ridership and is the most reliable daily figure they publish.

### What is UPT?

UPT stands for **Unlinked Passenger Trips** — the standard federal metric for transit ridership. One UPT = one boarding on any transit vehicle. BART reports exits to the federal government, which are then adjusted upward by the National Transit Database to account for transfers and other factors. This is why NTD numbers are consistently about 7–8% higher than bart.gov numbers.

### Why do bart.gov and NTD numbers differ?

Two reasons:

1. **Measurement difference:** bart.gov counts exits. NTD counts boardings (UPT). BART applies an adjustment factor when submitting to NTD.

2. **Timing and reconciliation:** NTD data lags by about two months and goes through a validation process. The final NTD figure may differ slightly from what was originally reported daily on bart.gov.

For most reporting purposes, use the **bart.gov XLS figure** for recent months — it's the official number BART puts in press releases and board presentations. Use **NTD** for historical comparisons going back before 2025, since that's the only source with consistent long-run data.

### What does "provisional" mean?

The current month's data is always provisional because the month isn't over yet. The scraper estimates the full-month total by projecting from the days available. This projection may be off by a few percent. Once the month ends and BART publishes their official XLS (usually by the 5th of the following month), the provisional number is replaced with the official figure automatically.

---

## 4. How we collect the data

### Source 1 — BART daily exits page

**URL:** `https://www.bart.gov/news/articles/2025/news20250109-1`

BART maintains a single webpage with HTML tables showing daily paid exit counts for every month going back about 16 months. The page is updated every weekday.

**What our scraper does:**
1. Fetches the HTML of that page
2. Finds all tables on the page (one per month)
3. Reads each row: date (like `3/25/26`) and exits (like `227,307`)
4. Groups by month and sums the daily totals

This gives us a running tally for the current month and a complete count for recent past months.

**Limitation:** The daily page only goes back about 16 months. For anything older, we rely on NTD.

---

### Source 2 — BART official monthly XLS

**URL pattern:** `https://www.bart.gov/sites/default/files/YYYY-MM/Ridership_YYYYMM.xlsx`

About a week after each month ends, BART publishes an official origin-destination matrix Excel file. This file contains the final, reconciled exit count for every station pair — and a Grand Total row at the bottom that is the authoritative monthly ridership number.

**Why we use this instead of summing the daily page:**

The daily page is updated in real time and sometimes reflects provisional or corrected numbers. The official XLS is BART's final word. For March 2026, the daily sum gave us 5,261,842 while the official XLS showed 5,403,169 — a 141,000 difference. We always prefer the XLS for completed months.

**What our scraper does:**
1. For each completed month in the daily data, constructs the expected XLS URL
2. Downloads the file
3. Finds the row labeled "Grand Total" in the "Total Trips" sheet
4. Takes the last numeric value in that row (the system-wide monthly total)
5. Falls back to the daily sum if the XLS isn't available yet

---

### Source 3 — National Transit Database (NTD)

**API endpoint:** `https://data.transportation.gov/resource/8bui-9xvu.csv`

**About page:** `https://data.transportation.gov/Public-Transit/Complete-Monthly-Ridership-with-Adjustments-and-Es/8bui-9xvu/about_data`

The NTD is the federal government's official transit data repository, maintained by the Federal Transit Administration. Every transit agency that receives federal funding is required to submit monthly ridership data. The data goes through validation and adjustment before publication, with about a two-month lag.

We access it through the U.S. Department of Transportation's open data portal (data.transportation.gov), which has a Socrata API that returns clean CSV — no authentication required, no Cloudflare blocking.

**What our scraper does:**
1. Queries the API filtering to BART's NTD ID (`90003`)
2. Requests up to 50,000 rows (all historical data)
3. Parses the CSV — columns include `date`, `mode`, `upt`, `vrm`, `vrh`
4. Filters to Heavy Rail (`HR`) mode — BART's core subway service
5. Uses UPT as the primary ridership metric

**Why NTD matters:**

NTD is the only source with consistent data going back to 2002. bart.gov only goes back 16 months. For any historical analysis — COVID recovery story, decade comparisons, long-run trend lines — NTD is the foundation.

---

## 5. How we clean and format the data

### Daily → monthly aggregation

The BART daily page gives us individual days. We need monthly totals. The scraper:

1. Parses each date string (`3/25/26` → March 25, 2026)
2. Groups all days by their month
3. For **completed months**: uses the official XLS Grand Total (see above)
4. For the **current month**: sums all available days and marks the result provisional

### Merging sources

The merge script (`merge/build_master.py`) combines BART daily data with NTD data:

1. Loads the latest BART raw CSV from `data/raw/`
2. Loads the latest NTD raw CSV from `data/raw/`
3. For each month, determines which source to use as the primary value:
   - If we have a bart.gov XLS figure, that's primary
   - If not, we fall back to NTD
4. Records both values side by side so reporters can see both
5. Calculates the variance between the two

### Variance flagging

For any month where we have both a bart.gov figure and an NTD figure, the system calculates the percentage difference and applies a flag:

| Flag | Threshold | What it means |
|---|---|---|
| *(blank)* | < 5% | Within normal range — no action needed |
| REVIEW | 5–10% | Worth a look before publishing |
| INVESTIGATE | > 10% | Do not publish without understanding the difference |

For BART, the consistent ~7–8% variance between exits and NTD UPT is expected and not a concern. The flags are more useful when we add other agencies where the methodology may differ.

---

## 6. Sanity checks — how we verify the numbers

Before any data goes into the master dataset, we cross-check it against official sources.

**Check 1 — XLS vs daily sum**

Every completed month, we compare the sum of daily exits from the bart.gov page against the Grand Total from the official monthly XLS. If they diverge by more than a rounding difference, we use the XLS (which is authoritative) and log the discrepancy.

*Real example:* In March 2026, the daily sum gave 5,261,842. The official XLS showed 5,403,169 — a 141,327 difference. We use 5,403,169. BART's own press release confirmed this number.

**Check 2 — bart.gov vs NTD**

After building the master dataset, any month with both a bart.gov figure and an NTD figure gets a variance check. Results are written to `data/processed/_variance_flags.csv`. Currently BART shows 14 REVIEW flags (all in the expected 7–8% range).

**Check 3 — News story verification**

When BART publishes a press release announcing monthly ridership, we compare their headline number against what's in our dataset. If they match (within rounding), we're confident the pipeline is working correctly.

*Example:* BART's April 2026 press release said March 2026 ridership was 5,403,140 exits. Our XLS-sourced figure is 5,403,169 — a 29-exit rounding difference. ✓

**Check 4 — Recovery % sanity**

The recovery percentage (ridership as a share of 2019 baseline) should be between 30% and 100% for most months post-2021. Values outside this range indicate a data error.

---

## 7. Automation — how this runs without anyone touching it

Three GitHub Actions workflows run automatically:

| Workflow | When it runs | What it does |
|---|---|---|
| `scrape-daily.yml` | Weekdays at 6 AM PT | Scrapes BART daily exits, builds master, exports Excel |
| `scrape-monthly.yml` | 5th of each month at 7 AM PT | Scrapes NTD, rebuilds master with updated historical data |
| `build-deliverables.yml` | On any push to the repo | Rebuilds Excel and public CSVs |

Each workflow can also be triggered manually from the **Actions** tab on GitHub — click the workflow, then "Run workflow."

**What happens during a daily run:**

1. GitHub spins up a fresh Ubuntu server
2. Checks out the repo
3. Installs Python dependencies from `requirements.txt`
4. Runs `scrapers/agencies/bart.py` — fetches daily page + XLS files
5. Runs `scrapers/agencies/ntd.py` — queries Socrata API
6. Runs `merge/build_master.py` — merges sources, flags variances
7. Runs `export/to_excel.py` — builds the reporter Excel + Datawrapper CSVs
8. Commits any updated files in `data/public/` back to the repo

The Excel in `data/public/bcn_transit_master.xlsx` on GitHub is always the most recent automated run.

**If a workflow fails:**

Go to the Actions tab, click the failed run, and read the error log. Common causes:
- bart.gov changed their page structure (check the HTML parsing)
- NTD Socrata API is down (temporary — will self-resolve)
- A new month's XLS isn't published yet (expected — falls back to daily sum)

---

## 8. For developers — adding a new agency

The system is designed to add agencies one at a time. Each agency needs:

1. **A scraper** — copy `scrapers/agencies/_template.py` and implement the four functions: `fetch()`, `parse()`, `normalize()`, `run()`

2. **A config entry** in `merge/config.py`:
```python
"muni": {
    "agency_name": "San Francisco Municipal Railway",
    "ntd_id": "90154",
    "ntd_modes": ["MB", "CC", "CR", "LR"],
    "primary_source": "agency_direct",
}
```

3. **Verification** — run the scraper locally and compare against publicly reported numbers before merging

4. *** — another reporter should spot-check the numbers before it goes into the automated pipeline

Current agency roadmap: BART (live) → Muni → AC Transit → Caltrain → VTA

---

*Questions? Contact Andres Jimenez Larios | andres@baycitynews.com*
*GitHub: https://github.com/alariosjx/bcn-transit-tracker*
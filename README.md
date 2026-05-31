# Elementor → Figma URL Mapper — User Guide

This tool takes a list of Elementor (WordPress) page URLs and tells you which
Figma design file each one was built from. It produces a colour-coded Excel
spreadsheet with the matches.

Folder location: **`C:\Users\shiva\FigmaURL\`** — everything lives here.

---

## What this tool does, in plain English

1. **Visits each Elementor page** in a real browser and writes down what it
   sees — the page title, headings, image filenames, and visible text.
2. **Compares each page to ~100 Figma designs** whose text content has
   already been extracted and saved in this folder.
3. **Asks Claude (an AI)** to look at the top 5 candidates per page and pick
   the real match, in plain language, with a one-sentence reason why.
4. **Writes everything to an Excel file** with colour coding so you can
   quickly see which matches are confident and which need a human to check.

You don't need to understand the internals to use it.

---

## How to use it (the only steps you need)

Open **PowerShell** (press the Windows key, type `powershell`, press Enter).
Then follow these three steps every time.

### Step 1 — Paste your Elementor URLs

Open the file **`C:\Users\shiva\FigmaURL\elementor_urls.txt`** in Notepad.
Paste your list of Elementor URLs into it, one URL per line. Save and close
the file. Empty lines and `#` comments are ignored.

> Tip: any URLs that are already in there from the last run can be left or
> deleted — it doesn't matter. The tool ignores duplicates.

### Step 2 — Set your Claude API key (one-time only)

In PowerShell, run this command **once**. Replace `sk-ant-…` with the real
key from https://console.claude.com/settings/keys :

```powershell
[System.Environment]::SetEnvironmentVariable("ANTHROPIC_API_KEY", "sk-ant-YOUR-KEY-HERE", "User")
```

Then close that PowerShell window and open a new one (so the new key takes
effect). You only have to do this once per machine. If you ever rotate the
key, run the command again with the new key.

### Step 3 — Run the tool

In PowerShell, run these two commands in order. Wait for each to finish
before running the next.

```powershell
cd C:\Users\shiva\FigmaURL
python scrape_elementor_playwright.py
```

A Chrome window will open and visit each page in your list. **Don't close
it** — let it work. This takes about **10 seconds per page**, so 100 URLs
takes around 15 minutes, 300 URLs around 50 minutes. You'll see progress
text in PowerShell.

When it finishes, run:

```powershell
python match_and_excel.py
```

This takes another **5 seconds per page** and costs about **$0.008 per page**
in Claude API fees (so 300 pages ≈ $2.40 charged to your Claude account).
You'll see live progress as Claude judges each match.

When it finishes, open:

**`C:\Users\shiva\FigmaURL\elementor_figma_mapping.xlsx`**

That's your answer.

---

## What the Excel looks like

Each row is one Elementor page. The columns are:

| Column | What it means |
|---|---|
| **Elementor URL** | The page you provided |
| **Page Title** | The page's title (what shows in the browser tab) |
| **Top Headings / Image Hints** | Snippets the tool saw on the page, useful for sanity-checking |
| **Best Figma Match** | The Figma file name the tool thinks this page was built from |
| **Best Figma URL** | Click to open that Figma file |
| **Match Score %** | A 0-100 confidence number (the tool's own scoring) |
| **Status** | One-word verdict — see colours below |
| **LLM Confidence** | Claude's own confidence — `high`, `medium`, `low`, or `none` |
| **LLM Reasoning** | One sentence from Claude explaining why it picked that file |
| **Alt Match 1 / 2** | The 2nd and 3rd best candidates if the top one looks wrong |

### Row colours

| Colour | Meaning | What to do |
|---|---|---|
| **Green** | Auto-match — high confidence | Trust it. Spot-check 1 in 10 if you want. |
| **Yellow** | Review — plausible but not certain | Open the Figma URL and confirm. Read the "LLM Reasoning" column. |
| **Red** | Flagged — the tool couldn't find a real match | Either the Elementor page was empty/broken, or no Figma file in the corpus matches. Check by hand. |

### When the LLM says "none"

If the LLM Confidence column says **`none`**, it means Claude looked at the
top 5 candidates and concluded *none of them is really about the same topic*.
It still puts something in the Best Match column (the least-bad pick) for
completeness, but you should treat it as "no good match exists yet — that
design probably hasn't been built in Figma."

---

## Output files you'll see in the folder

| File | Keep / Delete | What it is |
|---|---|---|
| **`elementor_figma_mapping.xlsx`** | Keep | Your final deliverable |
| `elementor_urls.txt` | Keep | The URLs you provided |
| `elementor_pages.json` | Keep | Raw data scraped from the Elementor pages |
| `figma_data_cache.json` | Keep | Pre-extracted text from the 103 Figma files (don't lose this) |
| `llm_verdicts_cache.json` | Keep | Saves money — if you re-run the matcher, Claude won't re-judge URLs it already judged |
| `*.log` files | Safe to delete | Debug logs from past runs |

---

## Re-running the tool

If you change the URL list and re-run:

- **Step 1** — update `elementor_urls.txt`
- **Step 2** — already done (your API key is saved)
- **Step 3** — run both Python scripts again

The tool is smart about not redoing work:

- The Playwright scraper re-scrapes every URL fresh (it doesn't cache).
- The matcher reuses Claude judgements from `llm_verdicts_cache.json`. So
  URLs you've already judged cost $0 the second time. Only *new* URLs are
  sent to Claude.

If you want to force a full re-judgement (e.g. after upgrading the matcher),
delete `llm_verdicts_cache.json` first.

---

## Adding more Figma files (only if you need to)

If your team adds new Figma designs you want to map *against*, this is more
involved — you need to:

1. Add the new Figma URLs to `figma_urls.txt` (one per line)
2. Make sure you're logged into Figma in the Chrome instance the tool uses
3. Run the Figma extractor:

```powershell
node kiwi_orchestrator.mjs
```

This visits each Figma file in Chrome, captures the design's text content,
and adds it to `figma_data_cache.json`. After it finishes, just re-run
`match_and_excel.py` and the new files will be in the candidate pool.

Skip this section unless you actually need to add Figma files. The 103 files
already cached should cover the existing project.

---

## Things to know

**Cost.** Roughly **$0.008 per Elementor URL** in Claude API charges.
300 URLs ≈ $2.40. The Playwright scrape itself is free.

**Time.** Roughly **15 seconds per URL** total (scrape + judge). 300 URLs
takes about 1 hour 15 minutes. You can leave it running and come back.

**It's resumable.** If a run crashes, the verdict cache means you won't be
re-charged for already-judged URLs on the next run. Just re-run the matcher.

**API key safety.** Don't paste your API key into emails or chat tools. If
you ever think it leaked, immediately rotate it at the Claude console.

---

## Troubleshooting

| Symptom | Likely cause | Fix |
|---|---|---|
| `python: command not found` | PowerShell can't see Python | Open a new PowerShell window. If still failing, Python may not be installed correctly. |
| `LLM judge disabled (ANTHROPIC_API_KEY not set)` | The matcher can't find your API key | Re-run the Step 2 command in a fresh PowerShell window. |
| Many `FAIL: HTTP 404` lines during scrape | The Elementor page actually doesn't exist | Normal — those URLs will appear as Red in the Excel. Not your fault. |
| Chrome opens but pages won't load | Site is blocking automation | The tool uses a real browser and usually works, but some hosting providers (like InfinityFree) occasionally block requests. Retry later. |
| Excel says "Auto=0 Review=0 Flag=303" with all green | All pages got 0 score (no Figma content extracted) | Check that `figma_data_cache.json` still exists and isn't empty. |
| The tool finishes but `LLM Reasoning` column is empty | API key wasn't set or quota exceeded | Confirm Step 2; check your Claude account balance at console.claude.com |

---

## Quick reference — the exact commands

Open PowerShell. Then:

```powershell
# Go to the folder
cd C:\Users\shiva\FigmaURL

# Step 1: paste your URLs into elementor_urls.txt (open in Notepad)
notepad elementor_urls.txt

# Step 2: run the scraper
python scrape_elementor_playwright.py

# Step 3: run the matcher
python match_and_excel.py

# Open the result
start elementor_figma_mapping.xlsx
```

That's everything.

# J&H Outdoors Shopify Enrichment Tool -- Setup Guide

This project already comes seeded with 26+ vendor catalogs, mapped and tested.
You're not starting from zero -- follow these steps to get it running on your
machine.

## 1. Install Claude Code
```
npm install -g @anthropic-ai/claude-code
claude --version   # confirms install
```
Requires Node.js 18+. Sign in with your existing Claude Pro/Max/Team account on
first run (no separate API key needed).

## 2. Get this project onto your machine
Unzip the project folder anywhere, e.g. `~/jho_shopify_tool/`. Open a terminal
there. You should see `pipeline.py`, `watcher.py`, `price_update_report.py`,
`CLAUDE.md`, and a `data/` folder already containing `vendor_catalogs/` (the
26+ mapped catalogs) and `vendor_field_mappings.json` (their column mappings).

## 3. Install Python dependencies
```
pip install watchdog openpyxl requests plyer Pillow
```

## 4. Open Claude Code in this folder
```
cd jho_shopify_tool
claude
```
Claude Code reads `CLAUDE.md` automatically on start and picks up the full
project context -- the field-mapping architecture, the hard-learned rules
(retired Shopify categories, Google taxonomy being separate, metaobject
fields that reject plain text), the image-sourcing workflow, all of it.
You don't need to re-explain any of this in your first prompt.

## 5. Run your first enrichment (manual, to confirm everything works)
```
python pipeline.py inbox/shopify/some_export.csv
```
Or just point it at any Shopify export CSV you have. Check the output in
`output/<filename>_enriched.csv`. If this runs without errors and produces a
file with `Flag`, `Match Note`, `Content Note`, etc. columns, the setup is
working.

## 6. Start the watcher (auto-run on file drop -- optional but recommended)
```
python watcher.py
```
Leave this terminal window open. From here on:
- Drop a **Shopify export CSV** into `inbox/shopify/` -> it processes
  automatically, output lands in `output/`.
- Drop a **new vendor catalog .xlsx** into `inbox/vendor/` -> it gets moved
  into `data/vendor_catalogs/`, retention runs automatically (keeps 3 most
  recent seasons per vendor), and a reminder prints that it needs a
  `vendor_field_mappings.json` entry before it's used correctly (see step 8).

### Running it in the background permanently (optional)
If you don't want to keep a terminal window open:

**macOS (launchd):** create `~/Library/LaunchAgents/com.jho.shopifywatcher.plist`
pointing at `python3 /full/path/to/watcher.py`, then `launchctl load` it.

**Linux (systemd):** create a user service unit that runs
`python3 /full/path/to/watcher.py`, then `systemctl --user enable --now` it.

**Windows:** use Task Scheduler with a trigger of "At log on" running
`python watcher.py` from the project directory.

Ask Claude Code to write the exact service file for your OS if you want this --
it can see your file paths and generate it correctly.

## 7. Handling flagged images
The pipeline flags rows needing images but doesn't guess blindly -- image
sourcing is a Claude Code follow-up task, not part of the automated run. After
a run, open a Claude Code session and ask it to work through the flagged image
rows in `output/<file>_enriched.csv`. See "Image sourcing" in `CLAUDE.md` for
the exact process (vendor's own site preferred, 3-signal confirmation before
trusting a match, real 404 check via `check_image_url()` before writing
anything in, tiered plain-fetch-then-browser-automation strategy for
JavaScript-heavy vendor sites).

## 8. Adding a new vendor catalog (or a new season)
1. Drop the .xlsx into `inbox/vendor/` (or directly into `data/vendor_catalogs/`).
2. Ask Claude Code to inspect its columns and add an entry to
   `data/vendor_field_mappings.json` -- see "New vendor onboarding workflow"
   in `CLAUDE.md` for exactly what this involves and what to watch for
   (schema surprises even within the same vendor, value-format mismatches
   like `"One size"` vs `"OS"`, multi-brand files, non-seasonal catalogs).
3. This is a one-time cost per file -- once mapped, every future pipeline run
   uses it automatically, and a new season from the same vendor is usually a
   2-minute job (confirm the schema still matches, add one JSON entry).

## 9. The buyer price update report (separate from the main pipeline)
```
python price_update_report.py inbox/shopify/some_export.csv
```
Produces a simple xlsx (Item Name, SKU in `PAT-#####` format, Existing Price,
Catalog Price, Catalog Source) listing only items with a real price
difference -- checks every catalog ever loaded for that style, across all
seasons, and excludes preseason catalogs from "what's the correct price."
Separate tool from the main pipeline's auto-updating Price/Cost Discrepancy
columns -- see CLAUDE.md for how the two differ.

## 10. Before importing any output CSV into Shopify
Delete these columns first -- they're for your review only, not real Shopify
fields: `Flag`, `Match Note`, `Content Note`, `Category Note`, `Type Note`,
`Image Note`, `Catalog Source`, `Copy Source`, `Price Discrepancy`,
`Cost Discrepancy`, `Ready to Go Live`.

## 11. Testing changes before trusting them
Whenever you or Claude Code change `pipeline.py`, re-run against a few real
files you already have results for (Patagonia, TNF, Carve exports are good
regression tests) and compare the flagged-row count to the last known-good
number. A silent jump or drop usually means something changed that shouldn't
have. This project's whole history is full of real bugs caught exactly this
way -- treat it as the normal workflow, not an extra step.

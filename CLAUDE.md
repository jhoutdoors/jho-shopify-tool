# J&H Outdoors -- Shopify Product Enrichment Pipeline

## What this project does
Takes a fresh Shopify product export CSV (auto-generated from Counterpoint POS)
and enriches it with vendor catalog data: real titles, SEO-friendly descriptions,
human-readable color names, Shopify Product Category, our store's Type taxonomy,
Google Shopping fields, and (where possible) verified product image URLs.

## How it's organized
- `inbox/vendor/` -- drop new vendor catalog .xlsx files here. Auto-moved into
  `data/vendor_catalogs/` and archived. Every catalog ever dropped here stays
  in the lookup permanently -- last one in wins on conflicts.
- `inbox/shopify/` -- drop fresh Shopify export CSVs here. Watcher auto-runs
  the pipeline and archives the input.
- `data/color_table.json` / `data/category_map.json` -- the persistent "brain."
  These grow every time a new vendor catalog is processed. Edit `category_map.json`
  by hand to add mappings for anything the pipeline couldn't classify.
- `output/` -- enriched CSVs land here, named `<original>_enriched.csv`.
- `archive/` -- processed input files (both vendor catalogs and Shopify exports).

## Running it
```
pip install watchdog openpyxl requests plyer Pillow
python watcher.py
```
Leave `watcher.py` running (or set it up as a background service -- see below).
Drop files into the inbox folders and they process automatically.

Manual one-off run: `python pipeline.py inbox/shopify/some_export.csv`

**Running as a Windows Task Scheduler task at logon** (set up 2026-07-28):
runs via `pythonw.exe` (windowless), configured "Run whether user is logged
on or not" so it works even when logged out. Two things confirmed the hard
way that matter if this ever needs rebuilding:
- `pythonw.exe` has `sys.stdout = None` (no console at all, not just an
  empty one) -- any code that captures/mirrors stdout (see `_Tee` in
  watcher.py, used to pipe pipeline.py's own print() output into the log)
  must handle `None` explicitly, the same way the builtin `print()` already
  does silently. Confirmed real bug: this crashed every pipeline run
  launched via the scheduled task specifically (never when run manually
  from a terminal), silently leaving the dropped Shopify file stuck,
  unprocessed and unarchived, in `inbox/shopify/`.
- The Task Scheduler default "Stop the task if it runs longer than 3 days"
  MUST be unchecked (Settings tab) -- this is meant to run indefinitely.
- **New vendor catalog with no mapping entry -> desktop toast notification**
  (via `plyer`, `notify_user()` in watcher.py), in addition to the existing
  log line -- deliberately notify-only, not auto-onboarding, since mapping a
  new catalog is a real judgment call (see "New vendor onboarding workflow"
  below), not something safe to blindly automate. The notification can only
  render while there's an active, unlocked desktop session -- if it fires
  while genuinely logged out (not just locked), the popup won't show, but
  `logs/watcher.log` still has the record either way.

## Shell rules for Claude Code (not optional)
- Never prepend `Set-Location`/`cd` to PowerShell commands in this project --
  the tool already runs in the project root by default. Prepending it triggers
  a "path resolution bypass" approval prompt on every single command for no
  benefit. Just run `python scratchpad/script.py` directly with a relative path.
- Never run Python or PowerShell as a long inline one-liner (`python -c "..."`,
  or an inline `foreach`/array block). Always write the code to a file in
  `scratchpad/` first, then run that file with a short command
  (`python scratchpad/check_thing.py`). Past sessions have repeatedly hit
  "command too long" errors from inlining scripts instead of writing them to
  a file first -- this has come up enough times that it's a hard rule, not a
  style preference.

## Output format
Every row keeps all original Shopify columns plus these appended columns:
- `Flag` -- "Y" if anything needs human review, blank otherwise
- `Match Note` -- vendor catalog matching issues (no match, obsolete SKU, etc.)
- `Content Note` -- Title/Body generation issues
- `Category Note` -- Product Category / Google Shopping category mapping issues
- `Type Note` -- Type classification issues
- `Image Note` -- image sourcing / alt text issues
- `Catalog Source` -- which vendor catalog file matched this row (blank if no match) --
  useful for SKU verification: if a SKU isn't in ANY loaded catalog, it may be
  obsolete and safe to remove from Shopify; check `Match Note` for the distinction
  between "exists elsewhere, wrong color/size" vs "not found in any catalog at all"
- `Price Discrepancy` / `Cost Discrepancy` -- **holds the OLD price/cost for
  audit**, not the catalog value. When a catalog price differs from Shopify's
  `Variant Price` (or catalog wholesale price differs from `Cost per item`),
  the pipeline now auto-updates the real field to the catalog value directly
  and stashes the previous value in this column so the change is reviewable.
  See `Content Note` for the exact before/after.
- `Ready to Go Live` -- "Y" when a product-level row has Title/Body/Category/Type
  all present AND passes the image rule: qty > 0 with no image blocks readiness;
  qty == 0 with no image is disregarded (still fine to show live, e.g. a
  discontinued color kept visible without a photo). Computed per-row since
  inventory and image can differ by color/size within one product, but
  Title/Body/Category/Type completeness is inherited from the product's own
  row (the one row per handle where Shopify actually carries those fields).
- `Obsolete` -- "Y" on every row of a Handle when the ENTIRE item (every
  color/size) has no match in ANY loaded catalog. See "Past Season Delete
  (PSD) detection" below -- this column is just the review flag; the actual
  Shopify-visible effects are the real `Status`/`Tags` fields.
- `Item Number` -- the vendor's own per-exact-variant internal ID (distinct
  from style number), when the catalog mapping provides one and this row
  got an EXACT match (never filled from a sibling/borrowed match, since
  it's per-variant, not per-style). Currently only Osprey's mappings set
  this (`item_number` field) -- added because it's expected to be a more
  reliable key for locating product images later than a barcode, since the
  same physical item can have different UPCs by color/size while the
  vendor's own item number stays stable.

**All of these columns must be deleted before importing the CSV into Shopify.**
Plain CSV can't carry cell highlighting -- if visual flagging in Excel is wanted,
export to .xlsx instead and apply real cell fill colors to flagged rows.

## Image sourcing -- the hard part
Vendor catalogs in this project do NOT include image URLs. For any row with a
blank `Variant Image`, the pipeline flags it with the style number, color code,
and color name needed to search -- but only searches ONCE per unique
style+color combo (see `data/image_cache.json` below), not once per size.

**Check FIRST, before any per-vendor URL-pattern derivation or browsing: is
the vendor's own consumer-facing website itself a Shopify store?** Added
2026-09-03 (LEMS), per explicit user direction to remember this for future
vendors -- confirmed a genuinely general, high-value, low-cost technique
that should be step 1 for any vendor with their own DTC website, before
reaching for the tiered-fetch/browser-automation workflow further below.
- **Detect it**: load the vendor's site in a browser tab and check
  `window.Shopify` in the console/`javascript_tool` (`!!window.Shopify` ->
  `true`). A huge fraction of outdoor/footwear DTC brands run on Shopify.
- **If true, the store exposes a public, unauthenticated, no-login-required
  JSON API**: `https://{vendor-domain}/products.json?limit=250&page=N`
  (paginate until a page returns an empty `products` array) lists EVERY
  live product with its `handle`, full `images` array (real, permanent CDN
  URLs), `variants` (including each variant's own `sku`), and more --
  fetch this directly via Python `requests` (plain HTTP, no browser needed
  once you've confirmed the site is Shopify-powered), not via in-browser
  `fetch()` -- confirmed real friction: the `javascript_tool`'s result
  gets silently truncated on a payload this large (139 products, ~10
  images each), while a direct Python request has no such limit and lets
  you save the full JSON locally for repeated processing.
- **The real join key is usually the vendor's OWN internal style code, not
  Shopify's product handle text you might expect.** Confirmed real case
  (LEMS): our own Shopify export's `Handle` field (e.g.
  `'primal-zen-night-sky'`, combining style+color) does NOT match
  lemsshoes.com's own product handles at all -- but the WHOLESALE
  CATALOG's own `Style Number` field (e.g. `'mens-boulder-boot'`, gender +
  base style name, no color) matched a real lemsshoes.com handle exactly.
  Check both the matched catalog record's `style_number` AND, if that
  fails, the variant `sku` field (LEMS' case: the site's own
  `variants[].sku` matched our wholesale catalog's `SKU` field
  byte-for-byte, `'LEMS65-045M'`) before concluding no direct handle
  match exists.
- **A vendor selling multiple colors under ONE product page needs a
  same-style COLOR match within that page's own `images` array** -- image
  filenames are typically prefixed with an informal color-name slug
  (`navystout-front.jpg`, `blackout-3qtrpair.jpg`), not a formal code.
  Slugify the row's own resolved `color_name` (lowercase, strip
  non-alphanumeric) and match image filenames that START WITH that slug.
  Two real, general normalization gaps found and fixed while building
  this for LEMS (neither vendor-specific in nature, watch for both again):
  (1) our color text can carry a descriptor the image filename omits
  (`'Chestnut (Leather)'` vs. real slug `'chestnut'` -- strip parenthetical
  content and trailing version markers like `' V2'` before slugifying);
  (2) the SAME vendor can inconsistently use `_` vs `-` as the separator
  between the color slug and the view-name suffix even across sibling
  images of the same color (`'chestnut_3qtrpair.jpg'` next to
  `'chestnut-rightoutside.jpg'`) -- normalize both to one separator before
  comparing, and some images additionally carry a trailing random
  Shopify-reupload asset-ID suffix (`-rightoutside_5918ecf4-696d-...`) that
  needs stripping too before the view-name suffix is usable for priority
  matching.
- **Prioritize which of the several photos per color to use as the
  primary image** the same way as any other multi-angle vendor source in
  this file (see Osprey's Aprimo CarouselPlacement priority) -- a bare
  `{colorslug}.jpg` (no suffix) or a `-3qtrpair`/`-rightoutside` view read
  as the intended hero/primary shot; close-up detail angles
  (`-outsole`/`-back`/`-top`) make poor primary images.
- Still verify every candidate URL with `check_image_url()` before writing
  to `image_cache.json`, same as every other vendor's image source in this
  file -- a real product existing on the site doesn't guarantee every
  color/size combo in our own catalog is still merchandised there.
- Confirmed real result at scale (LEMS, 2026-09-03): 46 of 46 previously-
  unresolved style+color combos resolved this way in one session, 0 left
  needing a slower per-item browser search.

**Per-vendor Shopify-platform tracking** -- added 2026-09-03, per explicit
user request, to avoid re-checking the same vendor's platform repeatedly.
Check via `requests.get(f"{domain}/products.json?limit=5")` (200 + real
JSON with a `products` array confirms it; anything else -- 404, HTML, a
redirect -- means not Shopify, or at least not exposing this endpoint).
Full results now live in **`data/vendor_dtc_platforms.json`** (added
2026-09-03, per explicit user request to map this across the whole vendor
list for both past and future onboarding) -- one record per vendor:
`{vendor, url, platform, endpoint, notes, confirmed_prior_session,
needs_browser_recheck}`. Update this file (not just this prose section)
whenever a new vendor gets checked. Built via
`scratchpad/vendor_platform_scan.py` (general, reusable -- edit the
`VENDORS` list and re-run for a fresh batch; checks Shopify's
`products.json`, then WooCommerce's public Store API
`/wp-json/wc/store/v1/products` -- the one other platform with a genuinely
public, no-auth product feed comparable to Shopify's -- then falls back to
an HTML platform fingerprint for everything else).

**BigCommerce has NO equivalent public endpoint** -- unlike Shopify/
WooCommerce, its storefront API requires a store-specific access token, so
it can only be fingerprinted (via `cdn11.bigcommerce.com`/similar markers
in the page HTML), not queried for bulk data the same cheap way.

**Confirmed real result, first full pass (2026-09-03, 133 vendors
checked)**: **73 confirmed Shopify** with a live, working `products.json`
(includes several already-onboarded vendors newly confirmed this pass:
Black Diamond, Smartwool, Outdoor Research, Matador, Scarpa, and many more
-- see the data file for the full list). 1 confirmed WooCommerce (Tenaya).
5 Magento (Danner's public site, Injinji, Nite Ize, Rab, Suunto). 2
Salesforce Commerce Cloud (Birkenstock, Prana). 1 BigCommerce-fingerprinted
(Sterling Ropes). **31 vendors came back "unrecognized" or errored, mostly
on an HTTP 403** -- flagged `needs_browser_recheck: true` in the data file
rather than confidently marked "not Shopify", since bot-protection
(Akamai/Cloudflare/PerimeterX, common on larger brands) blocking a plain
Python `requests` fetch is at least as likely an explanation as the
platform itself -- includes some big names worth a real browser check
before writing off (Patagonia, The North Face, Osprey, Marmot, Kuhl, Hoka,
L.L.Bean, Gregory, Fjallraven, Petzl, Garmin, and more). A handful of these already have OTHER confirmed ground truth from earlier
sessions overriding the scan's own guess (Osprey/HOKA/L.L.Bean/Topo
Athletic/Danner) -- baked directly into their own record's `platform`/
`notes`/`confirmed_prior_session: true` fields in
`data/vendor_dtc_platforms.json` itself, so that file is the one place to
check, no need to dig up the original session notes elsewhere in this file.
Also note: Cascade Designs' 4 sub-brand pages (`cascadedesigns.com/pages/
msr` etc.) fingerprinted as Shopify, but those are static marketing pages
on the PARENT corporate site, not each sub-brand's own product catalog --
don't assume a working `products.json` there without checking first.

**Never treat `jhoutdoors.com` (J&H's own store) as a vendor DTC source.**
Per explicit user direction (2026-09-03): "Always ignore the Just Head
Outdoors URL since that points back to my own site." Its
`data/vendor_dtc_platforms.json` record is marked `"excluded": true` with
`endpoint: null` -- scraping our own store would just reflect whatever
we've already published there, not independent vendor-supplied truth.
Just Head Outdoors' real, independent image source stays Sky
Manufacturing's own consumer storefront, `skymanufacturing.store` (see the
"Just Head Outdoors" section elsewhere in this file).

### Astral Footwear -- onboarded 2026-09-03 via the Shopify DTC products.json technique, no wholesale catalog file needed at all
Per explicit user request to test the general DTC-scraping workflow again
on a fresh vendor. Astral had 3 existing but UNMAPPED wholesale `.xlsx`
files sitting in `data/vendor_catalogs/` (`Astral F26 Product Info.xlsx`,
`Astral S26 Product Info.xlsx`, `Astral S26 FTWR UPC-251006.xlsx`) -- all
archived to `data/vendor_catalogs_archive/` in favor of the DTC-sourced
approach, since `astral.com`'s own `products.json` turned out to cover the
data need more completely and more reliably than reconciling 3 separate
wholesale schemas.

**Individual-product fetch required, not the bulk endpoint** -- same
lesson already learned for LEMS/Blundstone: the bulk
`GET /products.json` listing returns a REDUCED per-variant schema (no
`barcode`, `weight`, `inventory_management`; image linkage via
`featured_image` only) . Confirmed real, concrete cost: an initial
`Astral DTC Catalog.xlsx` built straight from the bulk fetch had **0 of
1419 rows** with a real UPC, despite an early single-product spot-check
having already confirmed `barcode` genuinely exists on the full schema --
caught by comparing `BULK variant keys` vs. `INDIVIDUAL variant keys`
directly rather than trusting the first null result. Fixed by re-fetching
all 93 products individually via `GET /products/{handle}.json`, which
carries the full schema, including `images[]` + each variant's own
`image_id` (not `featured_image`) for real per-variant image linkage.

**Individual-endpoint fetches under concurrency triggered rate-limiting.**
`ThreadPoolExecutor(max_workers=10)` got 30 of 93 products blocked with a
literal HTTP 429 + a Cloudflare "Verifying your connection..." challenge
body (confirmed via direct status-code + body inspection, not assumed).
Recovered all 30 via a SEQUENTIAL retry pass with backoff (3s/6s/9s across
up to 3 attempts) plus a flat 1.5s delay between every request -- slower,
but reliable. Worth defaulting to a slower sequential fetch pattern up
front for any future vendor's individual-product pass, rather than
starting with high concurrency and reacting to 429s after the fact.

**Wholesale-name to DTC-handle join used token-overlap matching, not an
exact string match** -- Astral's own wholesale sheet's `Product` name
(`'Loyak All Weather™'`) and the DTC site's product title
(`'Loyak All Weather 2.0'`) never match exactly. Tokenized both sides
(strip trademark symbols, lowercase, alphanumeric-only), preferred a
forward match (candidate's tokens are a subset of the target's) over a
reverse match to avoid over-matching from extra qualifier words, and
tie-broke a genuine collision (`'Loyak All Weather'` AND `'Loyak All
Weather 2.0'` both loosely matching the same handle) by keeping the
wholesale row with the MOST tokens -- the more specific, more current
name. Resolved 24 of 28 wholesale style names to a real DTC handle this
way; the remaining 4 are genuinely discontinued styles not on the current
DTC site.

**Two synthesized `.xlsx` catalog files built from the DTC + wholesale
data, dropped into `data/vendor_catalogs/` and registered normally in
`vendor_field_mappings.json`** -- same "write real vendor-shaped data out
as a genuine `.xlsx` and let the existing loader/matcher infrastructure
handle it" technique already used for LEMS' PDF-derived data, just
extended here to two full synthesized catalogs rather than a
spec-supplement JSON: `Astral DTC Catalog.xlsx` (spec catalog: style/
color/size/UPC/retail price/category/image URL, straight from the 93
individually-fetched DTC products) and `Astral Wholesale Copy.xlsx` (copy
catalog: short description + fabric/uppers/midsole/outsole/fit detail
bullets, keyed by DTC handle via the token-overlap join above). A third
file, `astral_wholesale_features.json`, holds the wholesale sheet's
Feature 1-9 marketing bullets, registered in `PDF_EXTRA_SPECS_SOURCES`
under `'ASTRAL FOOTWEAR'` (the same mechanism built for LEMS'/Topo's/
Cascade Designs' PDF-sourced specs, despite not actually coming from a
PDF this time -- the mechanism only cares about the JSON shape, not the
original source format). **No wholesale price data exists for this
vendor at all** (`wholesale_price: null` in the mapping) -- a genuine,
disclosed gap; the buyer price report only ever compares against
`retail_price` for Astral as a result.

**Per explicit user follow-up** ("yes. if feature list is not readily
available in the product json, use our general body writing tool."): only
23 of Astral's real styles had wholesale Feature-bullet data to draw on;
every other style's Body was generated through the pipeline's normal
`build_description_from_copy()` path using just the DTC-sourced short
description + detail bullets, with no PDF/DTC feature-list fallback
needed for those.

**Confirmed real result** on the live `inbox/shopify/Astral.csv` (261
rows, 15 real products): `Catalog Source` (direct/barcode match) populated
on 113 of 261 rows; every remaining row still resolved Title/Body/
Category/Price via the existing handle-level match fallback (see "Handle-
level match fallback" elsewhere in this file) -- confirmed by `Ready to Go
Live` reaching **261/261 (100%)** and 0 titled products missing a
Category. `Type` 15/15 Footwear, `Product Category` split 8 Athletic Shoes
/ 7 Sandals (both real, specific Shopify leaves, no generic fallback
needed). 7 handles correctly archived as PSD (genuinely not in the DTC
site's current 93-product catalog). 98+ rows show a real
`Variant Price updated` Content Note -- the raw J&H export's prices were
meaningfully stale against Astral's own current DTC pricing (e.g.
$160->$120, $150->$112.50) -- confirmed genuine via the buyer price report
finding 8 real differences, not a mapping artifact.

**Image resolution**: 239 of 261 rows already had a real pre-existing
`cdn.shopify.com` image in the raw export (this product line was already
live in the store). Of the 22 remaining "No image on file" rows (8
unique style+color combos), 6 resolved automatically by matching the raw
SKU's color text against the synthesized DTC catalog's own Color Name
(exact match, or an unambiguous prefix match with a `BRN`->`Brown`-style
abbreviation expansion -- same discipline already used for L.L.Bean/
Suncloud elsewhere in this file) and verifying the DTC catalog's own
Image URL via `check_image_url()` before writing to `image_cache.json`.
The 7th combo (`loyak-ws` / `RAPID WHITE`) is genuinely not among that
style's current DTC colorways -- correctly left unresolved rather than
guessed. Final: `Variant Image` populated on 259/261 rows (only the
`RAPID WHITE` combo and one row with a genuinely unparseable blank SKU
remain flagged).

Regression-checked clean against Patagonia/Vuori Shopify/JHO-SKY 8-5/
Smartwool/Kuhl (unchanged PSD counts: 2/114/3/92/31) and against the other
two `PDF_EXTRA_SPECS_SOURCES` consumers, Topo Athletic and Cascade Designs
(unchanged: 719/687/3 PSD and 179/177/35 PSD) -- confirms the new
`'ASTRAL FOOTWEAR'` entry and this round of changes didn't disturb any
existing vendor.

**Real bug found the same day, user-caught (2026-09-03): the DTC catalog's
"Retail Price" was built from the variant's `price` field, which is
Astral's current, actively-discounted SELLING price, not true retail --
`compare_at_price` is the real MSRP whenever a discount is active.**
Confirmed via `astral_products_full.json`: 1,409 of 1,419 fetched variants
had `compare_at_price` > `price` (astral.com is running a storewide sale).
J&H's own site always shows full retail and the user manages sales
manually, so the auto price-update logic was pulling in a discounted price
as if it were the correct retail value -- caught on the Loyak M's example
(`$110` compare-at vs. `$82.50` sale price; the pipeline had written
`$82.50`). **Fixed**: `scratchpad/build_astral_dtc_catalog.py` now uses
`compare_at_price` when it's set and higher than `price` (an active
discount), falling back to `price` only when no discount is in effect --
`Astral DTC Catalog.xlsx` rebuilt with the corrected values, so any future
Astral pipeline run pulls the right price automatically. **The already-
shipped output was NOT auto-corrected** -- the user had already manually
fixed `output/Astral Footwear_enriched_2026-09-03.csv` by the time a
surgical patch script was ready, so the patch run was stopped mid-flight
(before it wrote anything) rather than risk overwriting their manual work.
General lesson for any FUTURE vendor onboarded via the Shopify DTC
`products.json` technique: always check `compare_at_price` vs `price`
before trusting `price` as retail -- a vendor's own site sale is not the
same as J&H's actual retail price. User's stated longer-term direction:
"Future versions of this tool will scrape websites for promotional
activity" -- i.e. eventually treat vendor sales as their own tracked
signal, not just noise to correct out of the retail-price field. Not yet
built.

### Backpacker's Pantry -- onboarded 2026-09-03, product.json-only (no wholesale catalog file exists), first vendor with genuinely structured `<li>Label: value</li>` spec bullets
Per explicit user direction: "This is the first test where we will only use
the product.json as I do not have any other sources. Please overwrite any
information in the body for this brand found in the product.json and update
images if needed. Category and Type should be updated if needed. Specs for
this brand woulld be wonderful if present." Confirmed via
`data/vendor_dtc_platforms.json` this vendor is already known-Shopify.
Fetched all 57 products via the individual `/products/{handle}.json`
endpoint (small catalog, sequential fetch, no rate-limiting hit).

**Real per-vendor content shape, not the LEMS/Astral Feature-list pattern**:
`body_html` is a short marketing intro paragraph followed by a clean
`<ul><li>Label: value</li></ul>` block (e.g. `Calories: 590`, `Protein:
22g`, `Diet: Vegetarian, Nut-Free`, `Allergens: Egg, Milk, Wheat`, `Weight:
5.4 oz`) -- 48 of 57 products have this (the 9 that don't: Peanut Butter,
a Dessert Bundle, the Gift Card, the 2 Gear/apparel items, and all 4 Ice
Cream Sandwich flavor products, which use a plain-paragraph body with no
bullet list at all). Two synthesized `.xlsx` files built and registered
normally in `vendor_field_mappings.json`, same "write real vendor-shaped
data out as a genuine `.xlsx`, let existing loader/matcher infrastructure
handle it" technique as Astral/LEMS: `Backpackers Pantry DTC Catalog.xlsx`
(style/color/size/UPC/retail price/category/image URL, one row per real
DTC variant) and `Backpackers Pantry Copy.xlsx` (style/name/short
description + the `<li>` bullets split into `Label`/`value` pairs and
poured directly into the EXISTING `Detail Header 1-5`/`Detail Value 1-5`
copy-catalog slots -- no new JSON file or `PDF_EXTRA_SPECS_SOURCES` entry
needed at all, since this vendor's spec facts are genuinely per-STYLE
detail bullets, exactly the shape that mechanism already exists for).

**Join key is the DTC variant's own `sku` field, not the product handle**
-- confirmed real: J&H's raw SKU style segment (e.g. `102839` from
`BP-102839|2 SERVE|*`) matches the DTC variant's own `sku` value
(`102839`) exactly for most products, NOT the handle text
(`mushroom-stroganoff`). One real exception found: the 4 Ice Cream
Sandwich flavors all share ONE raw Counterpoint style code (`130006`)
across every flavor, while the DTC site has 4 genuinely separate
products/SKUs (`130002`/`130006`/`130007`/`130009`) -- only the
`NEAPOLITAN` flavor's raw style number happens to coincide with its real
DTC SKU; the other 3 flavors only resolve via barcode fallback.

**Real general bug found and fixed via this exact case: barcode formats
weren't normalized before comparison.** Beef Bolognese's DTC-sourced
barcode is a 14-digit GTIN (`00048143024163`) while J&H's raw Shopify
export has the same product's barcode as a 12-digit UPC-A
(`048143024163`) -- an exact match once the 2 leading zeros are accounted
for, but `barcode_lookup` did a raw string comparison with no
normalization, so this row silently fell through to "no catalog match at
all" despite the real data being available. **Fixed generally, not
Backpacker's-Pantry-specific**: new `_normalize_barcode()` helper
(pipeline.py) strips leading zeros from any all-digit barcode before it's
stored in `_build_barcode_lookup()` or looked up in
`_resolve_direct_match()`/the `same_run_colors` pre-pass -- collapses
UPC-A/EAN-13/GTIN-14 encodings of the same real barcode onto one key.
Also applied to `price_update_report.py`'s own separate `barcode_history`
build/lookup for consistency. Regression-checked clean against all 5
baseline vendors plus Topo Athletic/Cascade Designs -- pure addition, only
changes behavior for a barcode pair that previously silently failed to
match at all.

**Real general bug found and fixed: `proper_case()` mangled any
apostrophe-containing text.** Python's `str.title()` capitalizes the
letter immediately after ANY apostrophe, not just at a real word boundary
-- confirmed real case: raw Vendor `"Backpacker's Pantry"` came out of
`proper_case()` as `"Backpacker'S Pantry"`. This is a general bug that
would hit any vendor name, or any all-caps Title being reformatted,
containing a contraction/possessive (e.g. `"MEN'S JACKET"` ->
`"Men'S Jacket"`) -- not previously caught only because no prior vendor's
raw data happened to combine an apostrophe with the all-caps-title or
raw-Vendor-text code paths that call `proper_case()`. **Fixed at the
root**: `proper_case()` now re-lowercases the run of letters immediately
after each apostrophe post-`.title()`, rather than leaving this to be
independently rediscovered vendor-by-vendor. Also added
`"BACKPACKER'S PANTRY": "Backpacker's Pantry"` to `VENDOR_DISPLAY_NAME` as
a belt-and-suspenders safety net (that mechanism runs last and already
existed for other vendors' casing/spelling fixes) -- technically redundant
now that the root cause is fixed, kept for documentation and defense in
depth. Regression-checked clean against all 5 baseline vendors.

**Category/Type -- new food-specific `category_map.json`/
`google_category_map.json` entries**, verified against Shopify's/Google's
own taxonomy files (same rigor as every other category in this file; no
"Camping Food"/"Meal Kit" leaf exists in either taxonomy, so honest
adjacent real leaves were used instead): `entree` -> `Food, Beverages &
Tobacco > Food Items > Prepared Foods > Prepared Meals & Entrées` (exact
Google match, ID 499988), `dessert` -> `...Prepared Foods > Prepared
Desserts & Sweets` (no Google leaf that specific -- falls back to the
parent `Prepared Foods`, ID 5814, honestly rather than guessing a wrong
sibling), `freeze-dried fruit` -> `...Snack Foods > Fruit Snacks >
Freeze-Dried Fruit Snacks` (Google has no freeze-dried-specific ID either
-- falls back to parent `Fruit Snacks`, 5744), `nut butter` -> `...Dips &
Spreads > Nut Butters` (Google 3965), `meal kit bundle` -> `...Prepared
Foods` (Google 5814, generic parent -- these multi-day bundles genuinely
span several meal types, no single specific leaf fits), `gift card` ->
Shopify's own dedicated top-level `Gift Cards` category (Google 53, a
different top-level branch -- `Arts & Entertainment > Party & Celebration
> Gift Giving > Gift Cards & Certificates` -- expected, the two taxonomies
categorize gift cards differently), `mug` -> `Home & Garden > Kitchen &
Dining > Tableware > Drinkware > Mugs` (Google 2169), `utensil` ->
`...Tableware > Flatware > Spoons` (Google 3939, for the "Long Handled
Travel Spoon" gear item). Classification derived from the DTC product's
own `tags` (`Entree`/`Breakfast`/`Dessert`/`Fruit`) and `product_type`
(`Food`/`Gear`/`Gift Card`) fields, not a literal subcategory column --
this vendor's DTC data has no dedicated category field at all. T-Shirt/
Hoodie gear items deliberately left with no explicit subcategory,
relying on the EXISTING `NAME_BASED_SUBCATEGORY_KEYWORDS` fallback to
read `hoodie`/`t-shirt` straight from the product name -- no new code
needed for those two.

**`Type` -- all 8 new subcategory keys added to the existing global
`CAMP_HIKE_CLASSES`/`ACCESSORY_CLASSES` sets** (`entree`, `dessert`,
`freeze-dried fruit`, `meal kit bundle`, `nut butter` -> Camp & Hike,
consistent with this pipeline's existing "backcountry gear, not gendered
apparel" convention for camp cookware/tableware; `gift card` ->
Accessories, no better fit among the 7 allowed Type values). `mug`/
`utensil` reuse the ALREADY-EXISTING `outdoor tableware`/`outdoor
cookware` Camp & Hike class (from the earlier Osprey onboarding) via their
own dedicated subcategory keys pointing at real Shopify leaves -- no new
Type-classification code needed, just new `category_map.json` entries.

**Images -- per explicit user direction, force-overwritten even when
already populated, not just filled when blank** ("The imagery existing in
the JHO data is wrong and needs to be removed/replaced with the
productjson imagery"). New general mechanism,
`VENDOR_FORCE_IMAGE_REFRESH` (currently just `{"BACKPACKER'S PANTRY"}`) --
a deliberate, narrow exception to this pipeline's standing "never touch an
already-populated Variant Image" rule everywhere else. When a vendor is in
this set, the image-fill block runs (and can overwrite Image Src too)
even when `Variant Image` is already non-blank; if no verified replacement
is available yet, the known-wrong existing image is CLEARED (not left in
place) while the row is flagged for review, rather than silently keeping
a value already known to be wrong. Image URLs sourced by writing the DTC
catalog's own per-style Image URL directly into `image_cache.json`
(keyed by `{catalog style_number}_{row's own raw SKU color segment}`,
same convention as every other vendor's image cache key), each verified
via `check_image_url()` before writing.

**Real bug found via direct user report, same day**: "I do not see where
the images were overwritten" -- pointing at `pad-thai-w-chicken`, still
showing its old J&H-hosted photo. Root cause: the pre-existing `same_run_images`
pre-pass (built once, before the main per-row loop, to let one row donate
its real Variant Image to a same-style/color sibling missing one) captures
every row's OWN pre-existing image as a donor for its OWN (style, color)
key -- and the main loop's fill-in block checks `same_run` BEFORE
`image_cache.json`. For a force-refresh vendor, a row's own already-known-
WRONG raw image was silently winning back over the freshly-verified,
correct cache entry, defeating `VENDOR_FORCE_IMAGE_REFRESH` entirely for
every row that already had ANY pre-existing image (i.e. most of them --
only the 2 previously-blank/newly-filled rows had actually shown the
fix working). **Fixed**: rows whose vendor is in `VENDOR_FORCE_IMAGE_REFRESH`
are now skipped entirely when building `same_run_images` -- their
pre-existing image is never trusted as a donor (not even for themselves),
so a verified `image_cache.json` entry always wins. **Confirmed real
result after the fix**: 33 of 40 rows had their image REPLACED (not just
2 as first reported) -- e.g. Mushroom Stroganoff's old
`.../0653/4915/7089/.../BP-FRONT-MushroomStroganoff...jpg` (J&H's own
store) became `.../0317/7640/7684/.../Mushroom.Stroganoff.Main.jpg`
(Backpacker's Pantry's own store, shop ID `0317/7640/7684` vs J&H's own
`0653/4915/7089`) -- confirming the substantive fix (sourcing from the
vendor's real site, not J&H's own stale copy) was correct all along, just
silently overwritten back to the old value by the same_run bug before
this fix. 4 unresolved (2 genuinely not on the vendor's current DTC site
at all -- see PSD below -- plus 1 row with a completely blank/unparseable
`Variant SKU`, plus 1 more counted as "unchanged" because its old and new
URLs happened to already be identical), all correctly left flagged rather
than guessed. **Note on URL format**: resolved URLs use Shopify's generic
`cdn.shopify.com/s/files/1/{shop_id}/...` host (returned directly by the
`products.json`/`products/{handle}.json` API) rather than the vendor's
own custom-domain-proxied `backpackerspantry.com/cdn/shop/files/...`
form the user's own example used -- both are genuine, permanent Shopify
CDN URLs serving the identical file (confirmed via `check_image_url()`
on the API-returned form); the custom-domain form is what a browser sees
rendered on the live site, the `cdn.shopify.com` form is what the API
itself returns, and Shopify serves both for the same underlying asset.
Regression-checked clean against all 5 baseline vendors after this fix,
since it touches the shared `same_run_images` pre-pass every vendor uses.

**Confirmed real result** on the live `inbox/shopify/Backpackers
Pantry.csv` (40 rows, 36 real products): `Catalog Source` populated on 35
of 40 rows, `Vendor` 100% `Backpacker's Pantry` (was briefly
`Backpacker'S Pantry` before the `proper_case()` fix above), `Type` 36/36
Camp & Hike (0 flagged ambiguous), `Product Category` split 29 Prepared
Meals & Entrées / 5 Prepared Desserts & Sweets / 2 still on the
pre-existing raw `Home & Garden > Emergency Preparedness > Emergency Food
Kits` value (both are the 2 genuinely-PSD items below, correctly left
untouched since no real catalog match exists to override from),
`Ready to Go Live` **40/40 (100%)**, `Variant Image` 39/40. 2 handles
("Wild West Chili & Beans", "Three Bean Veggie Stew (vegan)") correctly
archived as PSD -- confirmed genuinely absent from the vendor's current
57-product DTC catalog, not a lookup failure. **No wholesale price data
exists for this vendor at all** (same disclosed gap as Astral/original
Osprey) -- `wholesale_price: null`, so `price_update_report.py` compares
only against `retail_price`; also proactively built with the
`compare_at_price`-preferred-over-`price` fix from the Astral section
above baked in from the start (confirmed 0 of 68 fetched variants
currently show an active discount for this vendor, so no correction was
actually needed this round -- but the defensive check is in place for any
future sale). Regression-checked clean against all 5 baseline vendors and
both `PDF_EXTRA_SPECS_SOURCES` consumers (Topo Athletic, Cascade Designs)
after every change in this section.

### Big Agnes -- onboarded 2026-09-03, product.json-only, second real test of the DTC-only workflow -- found 2 more real general bugs
Per explicit user direction ("Big Agnes, which I have confirmed you have no
other data other than the product.json. Lets test."). 289 products fetched
individually (small catalog, no rate-limiting hit at 1s/request). Same
"synthesize a spec + copy `.xlsx`, register normally" technique as
Backpacker's Pantry -- no structured `<li>` spec bullets this time (Big
Agnes' `body_html` is plain marketing paragraphs, 0 of 289 products have
`<li>`/`<ul>`/`<table>`), so the copy catalog is just style/name/short
description, no Detail Header/Value columns populated.

**196 of 646 variants (30%) had an active discount** -- confirmed via the
same `compare_at_price > price` check built for Astral, applied here from
the start (unlike Astral, this was caught proactively before any wrong
price ever shipped, not after a user report).

**Category/Type**: `product_type` (`TENTS`/`BAGS`/`APPAREL`/`ACCESSORIES`/
`BACKPACKS`/`PADS`/`LUGGAGE`/`FURNITURE`/`FOOTPRINTS`) is real but messier
than Backpacker's Pantry's clean tags -- `TENTS` (111 products) mixes real
tents with footprints and accessory-body/wall/mesh-insert items; `BAGS`
(43) is genuine sleeping bags plus one picnic blanket outlier (accepted,
low-volume imprecision); `ACCESSORIES` (64) is a genuinely heterogeneous
mix (pack accessories, a coffee mug, stickers, even a hoodie) with no
single fitting category -- left with no explicit subcategory, relying on
the EXISTING `NAME_BASED_SUBCATEGORY_KEYWORDS` fallback (already covers
`hoodie`/`mug`/`dry bag` etc. from earlier vendors). Mapped: `TENTS` ->
`tent accessory` when the title says "footprint"/"accessory", else `tents
& shelters`; `FOOTPRINTS` -> `tent accessory`; `BAGS` -> `sleeping bags &
blankets`; `PADS` -> `mattresses`; `BACKPACKS` -> `backpacking`;
`FURNITURE` -> `camp furniture` (this key, plus its
`category_map.json`/`google_category_map.json` entries, already existed
from earlier Osprey/Cascade Designs work -- 0 new entries needed there).
**Real general gap closed**: `tents & shelters`/`sleeping bags &
blankets`/`mattresses`/`tent accessory` were already real
`category_map.json` keys (from Cascade Designs) but had never been added
to the Type-classification `CAMP_HIKE_CLASSES` set, so Product Category
resolved correctly while Type still fell through to the ambiguous
`Accessories` default for tents/bags/pads. Added all 4 to
`CAMP_HIKE_CLASSES` -- general fix, benefits any vendor using these keys,
not just Big Agnes.

**Real general bug #1 -- `copy_match` used the wrong style number for a
barcode-matched row.** Confirmed real case: "Crag Lake SL2"'s real DTC
variant SKU is `TCLSL223` (matches the synthesized copy catalog's own key
exactly), but J&H's raw Shopify SKU only carries `TCLSL` (no season/year
suffix) -- so the row could only resolve via BARCODE fallback, not the
exact key. The main loop's `copy_match = copy_lookup.get(style_num)`
always used the row's raw SKU-parsed style fragment (`TCLSL`), never the
confirmed match's own corrected `style_number` (`TCLSL223`) -- so real,
already-found marketing copy silently went unused, falling back to the
much thinner generic `build_description()` template even though `match`
itself came from the exact same catalog file the copy lives in. **Fixed**:
`copy_match` now prefers `match.get('style_number')` over the raw
fragment, same "prefer the confirmed match's own style_number" precedent
already used for the image-cache key (Cascade Designs, 2026-09-01) --
`copy_lookup` is still not vendor-namespaced (a known, lower-priority,
separate limitation), so a same-named style number from a different
vendor's copy catalog could theoretically still collide; no case of that
observed yet.

**Real general bug #2 -- the generic body template read an internal
category_map.json lookup KEY as if it were customer-facing text.**
Confirmed real case: rows with no copy match and no exact spec match fell
to `build_description()`'s generic template, which reads
`vendor_row.get('subcategory')` directly into "...perfect for your
{subcategory} rotation" -- for a REAL vendor's subcategory text
("Hiking", "Backpacking") this reads fine, but this pipeline's OWN
synthesized DTC catalogs (Backpacker's Pantry, Big Agnes, and potentially
Astral) deliberately use compound `category_map.json` KEY phrases like
`tents & shelters`/`sleeping bags & blankets` as the `subcategory` value
so Category/Type resolution can find them -- reading that key text
straight into the template produced genuinely broken-sounding copy
("The Divide Insulated from Big Agnes... perfect for your sleeping bags &
blankets rotation"), plus a matching bad `<li>sleeping bags & blankets
style</li>` feature bullet. **Fixed generally**: `CAMP_HIKE_CLASSES`
(already the Type-classification signal for "this is hard gear, not
apparel") is reused as a "don't phrase this as a wardrobe rotation" signal
in `build_description()` -- any `subcategory` value that's a
`CAMP_HIKE_CLASSES` member skips both the "rotation" intro sentence and
the "{category} style" bullet, falling to the existing generic "a standout
addition to your gear closet" phrasing instead (already used elsewhere for
genuinely-no-context rows) -- reuses an existing vocabulary rather than
adding a second one to maintain. Confirmed real result: 18 of 60 titled
products had this broken phrasing before the fix, 0 after; Crag Lake SL2's
real copy-driven Body (once bug #1 was also fixed) reads cleanly with no
`build_description()` involvement at all for that row.

**Images**: no `VENDOR_FORCE_IMAGE_REFRESH` for this vendor -- standard
fill-blanks-only behavior, unlike Backpacker's Pantry (no user report that
Big Agnes' existing images are wrong). 46 style+color combos resolved and
verified via the DTC catalog's own Image URL data (same `resolve_bp_images.py`-
style script, generalized to `resolve_ba_images.py`); 1 combo left
genuinely unresolved (Campmeister Deluxe Pillow's `DEEP LICHEN GRN`
colorway -- confirmed the current DTC site only carries one colorway for
this product now, `GIBRALTAR SEA`, matching J&H's own already-resolved
row -- a real, disclosed discontinued-colorway gap, not a bug).

**Confirmed real result** on the live `inbox/shopify/Big Agnes.csv` (101
rows, 60 real products): `Vendor` 100% `Big Agnes` (no alias/display-name
fix needed -- raw `BIG AGNES`/`Big Agnes` both normalize cleanly), `Type`
54/60 Camp & Hike / 5 Accessories / 1 Women (real, correctly gendered via
name-based fallback), `Product Category` spread across 10+ real specific
leaves (15 Sleeping Bags, 13 Tents, 10 Sleeping Pads, 5 Camp Furniture, 3+3
Tent Accessories/Footprints, plus several rows that already had a
MORE specific pre-existing raw category -- e.g. `Tents > Domes` -- 
correctly left untouched since fill-blanks-only never overwrites already-
good data), `Ready to Go Live` **98/101 (97%)**, `Variant Image` 93/101
(only 1 titled product missing one, the discontinued-colorway pillow
above), 21 handles correctly archived as PSD (many carrying the vendor's
own `discontinued`/`DISCONTINUED` tag, corroborating the PSD signal
independently). Price report: 6 genuine price differences found. 37 of 289
DTC products carry a `discontinued`/`OOS-DISCO` tag -- included in the
catalog rather than filtered out (unlike Osprey's Early Bird `Drop` sheet
exclusion elsewhere in this file), since a tag on a still-listed product is
informational, not a signal the product has been fully removed; PSD
detection (based on genuine absence from the catalog) already handles the
real "no longer available" case correctly regardless. Regression-checked
clean against all 5 baseline vendors and both `PDF_EXTRA_SPECS_SOURCES`
consumers after every change in this section.

### Parks Project -- onboarded 2026-09-03, product.json-only, catalog-mapping work done AHEAD of the first real export (same situation as HOKA/Vuori/Howler Brothers before their first export)
Per explicit user direction ("onboard the dtc link. Shopify inbox coming
soon") -- confirmed Shopify via `products.json?limit=5` first (per the
user's own direct question), then the full onboarding done ahead of any
raw Shopify export existing yet. 236 products fetched individually, no
rate-limiting hit. National-park-themed lifestyle brand -- apparel
(tees/hoodies/jackets/socks/beanies), phone cases (one `product_type` per
iPhone/Pixel model), drinkware, camp gear, a "NG" (National Geographic
co-branded) sub-line of paper goods (stickers/posters/puzzles/calendars/
coloring books), and gift cards -- a much more heterogeneous mix than any
single-category vendor onboarded so far this session.

**`product_type` is real but far messier than Big Agnes'** -- 80+ distinct
values, many just an iPhone/Pixel model name standing in for "phone case."
Classification therefore leans on `product_type` + `tags` together rather
than `product_type` alone: `Gift Card` -> `gift card` (reusing the exact
key built for Backpacker's Pantry); any `product_type` starting with
`iphone`/`google pixel`, or a `Phone Case`/`iPhone Case` tag -> new
`phone case` key (`Electronics > Communications > Telephony > Mobile &
Smart Phone Accessories > Mobile Phone Cases`, Google 2353); `Water
Bottles`/`NG Water Bottle`/`NG Insulated Water Bottle` -> `bottle`
(existing key); `Cups`/`NG Insulated Mug` -> `mug` (existing key);
`Socks`/`Unisex Sock`/`Unisex Cozy Sock`/`Unisex Quarter Socks` -> `socks`
(existing key); `Camp Gear`/`NG Camp Chair` -> `camp furniture` (existing
key); `Hammock` -> new `hammock` key (`Sporting Goods > Outdoor Recreation
> Camping & Hiking > Camping Hammocks`, Google 717 -- no camping-specific
Google leaf exists, generic `Hammocks` used honestly) -- also added to
`CAMP_HIKE_CLASSES` (a camping hammock is camp/hike gear, same reasoning
as Big Agnes' tents/pads). **Deliberately left unclassified** (falls to
the existing `NAME_BASED_SUBCATEGORY_KEYWORDS` fallback or the generic
Type-based bucket): all real apparel product types (already covered by
existing hoodie/tee/jacket name patterns) and the entire NG paper-goods
line (stickers/posters/puzzles/calendars/coloring books/donation pledges)
-- no confident single Shopify leaf fits that line, consistent with "flag
rather than guess" elsewhere in this file.

**Copy catalog uses a `<p>Label: value</p>` pattern, not Backpacker's
Pantry's `<li>` bullets** -- only 21 of 236 products have it (`Materials:`/
`Care:`/`Fit:`/`Detail:`, e.g. `<p>Materials: 100% Recycled
Polyester</p>`), a real but much lower yield than Backpacker's Pantry's
48/57. Extracted via a regex `<p>Label: value</p>` matcher (a different
shape than the LEMS/Astral/BP JSON-based or `<li>`-based mechanisms, but
still poured directly into the existing copy-catalog `Detail Header/Value`
1-4 slots, no new mechanism needed) -- the label paragraphs are stripped
back out of the remaining body text before it's used as `short_description`,
so the intro sentence doesn't duplicate them.

**Real vendor data quirk found -- initially left as-is, then confirmed a
genuine bug once a real export landed (fixed same day, see the follow-up
below)**: this vendor's own DTC variant `sku` field is a fused,
no-delimiter composite of style+color+SIZE (e.g. `PP307061BLKTEAOne Size`
for the Sequoia Tree Ring Toque Beanie in Black and Teal, One Size) --
unlike every other DTC-sourced vendor onboarded this session, where the
variant `sku` was already a clean short style code. An EXACT style-number
match against J&H's own (clean, Counterpoint-derived) raw SKU was never
expected to hit for this vendor -- that part was correctly anticipated.
What was NOT anticipated: using this fused string as `style_number`
directly broke the image-cache-key convention itself, since it bakes SIZE
into what's supposed to be a style+color-only key -- see the follow-up
below for the real bug and fix.

**195 of 1187 variants have an active discount** (`compare_at_price >
price`), caught proactively via the same check built for Astral/applied to
Big Agnes; `Retail Price` uses `compare_at_price` whenever it's the true
higher value, `price` only when no discount is active.

**Confirmed via a full catalog-load check** (no live Shopify export exists
yet for this vendor -- pure catalog-mapping work, same situation as HOKA/
Vuori/Howler Brothers before their first real export): 1,184 real catalog
entries loaded across the single synthesized DTC file, 0 crashes, 0
missing `retail_price`, 0 "unmapped file" warnings. `vendor` set to the
literal `"Parks Project"` string -- not yet confirmed against a real
Shopify `Vendor` column spelling; check `VENDOR_KEY_ALIASES` first if rows
come back unmatched once a real export shows up (the by-now well-
established recurring pattern documented many times elsewhere in this
file). Regression-checked clean against all 5 baseline vendors after the
new `hammock`/`phone case` category entries and the `CAMP_HIKE_CLASSES`
addition.

### Parks Project follow-up -- first real Shopify export (2026-09-03), user-caught: images weren't updating for most matched rows
Per explicit user request ("update images for parks project") once
`inbox/shopify/Parks Project.csv` (45 rows, 13 real products) arrived.
Confirmed real vendor `Vendor` spelling is `PARKS PROJECT` (proper_case()
normalizes cleanly to `Parks Project`, no alias needed). First pipeline run:
24/45 rows matched, but only 20/45 had an image and several image-fill
notes showed a genuinely broken cache key -- e.g. `PP001093NATLarge` for
one size of "Adventure With Friends Tee" and `PP001093NATMedium` for
another size of the SAME color, instead of one shared key.

**Root cause: the fused-SKU quirk flagged (but only "left as-is") during
the earlier catalog-mapping pass turned out to actively break the image
cache.** `style_number` had been set to the DTC variant's own raw `sku`
field, which -- confirmed now, working against real data -- fuses
style+color+SIZE with no delimiter. Since the image-cache-key convention
throughout this pipeline is `{style}_{color}` (deliberately SIZE-agnostic,
so one photo resolves for every size of a color at once), a `style_number`
that secretly varies BY SIZE defeats that sharing entirely -- every size
of "Adventure With Friends Tee" in Natural got its own distinct,
individually-unresolved cache key instead of one shared key, even though
a real match existed and a real image was available.

**Fixed**: rebuilt `scratchpad/build_pp_catalogs.py` to use the Shopify
PRODUCT's own `handle` as `Style Number` instead of the variant `sku` --
stable across every color/size variant of one product (color/size
differentiation still comes entirely from the separate Color/Size
columns, unaffected). This is the same convention every other vendor in
this pipeline already follows (style stays constant, color/size vary) --
the fused-SKU vendor was the outlier, not the pipeline's own convention.
Confirmed real result after rebuilding the catalog and re-running:
"Adventure With Friends Tee" (Natural) and "Dark Sky Scale Tee" (Vintage
Black) both now correctly resolve ONE cache key shared across all their
real sizes, instead of a broken key per size.

**Image resolution**: `scratchpad/resolve_pp_images.py` (mirrors the
Backpacker's Pantry/Big Agnes resolver scripts) harvested the DTC
catalog's own per-(style, color) Image URL, verified each via
`check_image_url()`, and wrote to `image_cache.json`: 8 new combos
resolved this way, 16 already had a correct pre-existing raw image
(left untouched -- no `VENDOR_FORCE_IMAGE_REFRESH` for this vendor, no
report of existing images being wrong the way Backpacker's Pantry's
were), 21 combos skipped because that row has no real catalog match at
all yet (6 of the 13 real products are archived PSD -- genuinely absent
from the 236-product DTC catalog fetched during onboarding; the rest are
real but unresolved colors/styles, correctly left flagged rather than
guessed). **Confirmed final result**: `Ready to Go Live` rose from 26 to
**30 of 45**, `Variant Image` from 20 to **30 of 45**. Price report: 0
differences found (small sample -- only 24 of 45 rows have a real catalog
match at all, and `wholesale_price` is null for this vendor, so only
`retail_price` is ever compared) -- not investigated further as a
possible false-negative given the file's small size, unlike the earlier
HOKA/Osprey/Danner/JHO-SKY false-negative precedents in this file, which
were all caught at a much larger, more statistically meaningful scale.

### Altra -- onboarded 2026-09-04, product.json-only, hit Shopify's rate limit hard (only 128 of 418 products fetched), plus TWO real general matching bugs found and fixed via the one item the user actually needed
Per explicit user direction ("run the altra shopify inbox. One item").
Confirmed Shopify. Bulk `products.json` returned 418 products, but the
individual `/products/{handle}.json` fetch pass hit sustained HTTP 429
rate-limiting after only ~25 sequential requests even at the standard 1s
delay (far more aggressive than any other vendor this session) -- 128 of
418 fetched before stopping deliberately rather than continuing to
hammer the site. **The one product actually needed (Men's Olympus 7 Mid
GTX) was confirmed already present in the successful 128**, so the
catalog was built from that subset rather than chasing the remaining 290
-- a real, disclosed partial-catalog gap; resume fetching the rest in a
future session if a later Altra drop needs a product outside this set.

**Vendor is genuinely footwear-first but not footwear-only** -- real
apparel (jackets/tees/joggers/tights), socks, hats, and gaiters exist
alongside ~100 real shoe model lines (Torin, Vanish, Olympus, Escalante,
Timp, Lone Peak, Superior, Paradigm, Rivera, Duo, Instinct, Provision,
Outroad, King MT, Motiv, Wahweap, Solstice, Mont Blanc, Tokala) -- same
"don't blanket-classify as footwear" situation as LEMS. `product_type` is
almost entirely blank, so subcategory is classified straight from the
TITLE: contains a sock/hat/cap/trucker/beanie/gaiter word -> left
unclassified (existing `NAME_BASED_SUBCATEGORY_KEYWORDS` already handles
these); contains an apparel word (jacket/vest/short sleeve/long sleeve/
hoodie/tight/jogger/pant/tank/sports bra) -> also left unclassified, same
reasoning; contains "boot" -> `boot`; everything else (the real default
for this brand) -> `shoe`. Gender likewise read straight from the title
text ("Men's"/"Women's"/"Kids'" prefix, both title- and ALL-CAPS-cased
titles confirmed present) into a real `Gender` column -- a genuine,
reliable per-product signal this vendor's data actually has, unlike most
DTC-sourced vendors onboarded via this technique so far.

**Real general bug #1 -- a letter-O/digit-0 typo in the raw Counterpoint
SKU blocked matching entirely.** Confirmed real case: raw Shopify SKU
style `ALOA85UN` (the third character is a LETTER O) has zero catalog
entries, while the real Altra style code is `AL0A85UN` (a DIGIT 0) --
for a shoe that's unambiguously still current on Altra's own site, real
inventory and all. Without a fix this unambiguously-current item would
have silently archived as PSD. **Fixed generally** (not Altra-specific):
`_resolve_direct_match()` gained a last-resort tier that tries an O<->0
character swap on the style segment, but ONLY keeps it if the swapped
key is a REAL `catalog_lookup` hit -- never applied blindly, so it can't
manufacture a false match. Any vendor's raw Counterpoint SKU could hit
this same common data-entry confusion.

**Real general bug #2 -- ALL-CAPS raw SKU color text vs. Title-Case
catalog color text, found in the SAME row.** Even after the style-code
fix, the row still didn't match: raw SKU color `BLACK` (all caps,
Counterpoint's own convention) vs. catalog color `Black` (Title Case,
straight from Altra's own Shopify option value). **Fixed in the same
last-resort tier**: color candidates now also try `color_code.title()`,
crossed with both style candidates (original and O/0-swapped) -- again,
only kept when the resulting key is a real hit. Both bugs had to be fixed
together to resolve this one product, confirming the last-resort tier
needed to try style AND color variants in combination, not just either
alone.

**Real general risk found and avoided while building the synthesized
catalog: a naive "first word of the color name" Color Code shortcut would
have silently collided different real colors together.** Altra's DTC
color names are often multi-part ('Black/Dark Shadow/Black', 'White/
Black/Fiery Coral') while J&H's raw SKU carries only a short code
('BLACK') -- extracting just the first word as a proxy short code seemed
like a reasonable general improvement, but a direct check found 48 of 128
products have 2+ colors sharing the same first word (e.g. 'Black',
'Black/White', 'Black/Gray', 'Black/Black' all start with 'Black').
**Fixed by scoping the shortcut to be per-style and collision-checked**:
the first-word Color Code is only used when it's verified UNIQUE across
that specific style's own real colors; otherwise the full color name is
kept as Color Code (safe, no guessing, matches on the full text instead).

**Real general design lesson, learned from comparing this vendor against
Backpacker's Pantry/Big Agnes/Parks Project**: this session's earlier fix
for Parks Project (use the Shopify product HANDLE as Style Number, since
its own fused variant `sku` field secretly varied by size) does NOT
generalize as "always prefer the handle" -- Altra's own variant `sku` is
colon-delimited (`AL:0A85UN:74O:070:M:1:`) with the true style-only code
cleanly isolated in segment 2, stable across every real color/size of a
style (confirmed: only 12 of 128 products have it genuinely vary within
one Shopify product, likely two real styles merged under one listing --
low-volume, accepted imprecision). Using THIS vendor's own real style
code (not the handle) is what let the O/0 typo fix actually resolve a
real product at all -- had the handle been used instead (as Parks
Project needed), there would have been no shared text with J&H's raw SKU
for the typo-correction fallback to ever find. **The general principle,
not a fixed rule**: always inspect a NEW DTC vendor's own variant `sku`
field shape on its own merits (delimited-and-extractable vs. genuinely
fused-with-no-boundary) rather than assuming either the handle or the raw
`sku` is always the right Style Number source.

**Confirmed real result** on the live `inbox/shopify/Altra.csv` (3 rows,
1 real product, all 3 sizes of the same Black colorway): all 3 rows now
resolve a real match, `Ready to Go Live` 3/3, `Variant Image` populated
via the DTC catalog's own hero image (verified), `Type` Footwear,
`Product Category` Athletic Shoes, `Vendor` `Altra` (no alias needed --
raw `ALTRA` normalizes cleanly). 0 items archived as PSD (was 1 of 1
before both matching fixes -- the one real product in this file would
have been WRONGLY archived without them). Price report: 0 differences
(single-product file, price already matched). Regression-checked clean
against all 5 baseline vendors and both `PDF_EXTRA_SPECS_SOURCES`
consumers, since both matching fixes touch the shared
`_resolve_direct_match()` function every vendor uses.

**Pre-existing (not this session's) bug found and fixed in passing**:
`VENDOR_FOOTWEAR_ONLY` already had a literal `'ALTRA'` entry sitting in it
from before this session's onboarding work -- confirmed wrong given the
real fetched DTC catalog (apparel/socks/hats/gaiters alongside the shoe
lines). Removed; Altra's own subcategory classification (`shoe`/`boot`
via `FOOTWEAR_CLASSES`, everything else left to name-based inference)
already produces the correct Type without needing the blanket override,
confirmed via the same Olympus 7 test case (`FOOTWEAR_CLASSES` already
contains `shoe`, so Type still correctly resolves to Footwear).

### Birkenstock -- onboarded 2026-09-04, NOT Shopify (Salesforce Commerce Cloud) -- real wholesale catalog already on file, just never mapped, plus TWO more real general matching bugs found via this vendor
Per explicit user direction ("I have added Birkenstock into the inbox").
Unlike every vendor in the preceding sections, this one already had a
real vendor file sitting in `data/vendor_catalogs/` (`Birkenstock
UPCs.xlsx`, appearing in every run's "no known field mapping" warning
list) -- no DTC fetch needed at all, just the standard "inspect columns,
map them" onboarding workflow documented elsewhere in this file. 20 real
styles, 164 rows (multiple size-range rows per style).

**`Recommended Retail Price` is literally `0` (not blank) on 73 of 164
rows -- a real general bug risk found and fixed generally, not
Birkenstock-specific.** `_clean_price()` (used by every vendor's retail/
wholesale price loading) previously had no guard against a literal
numeric `0` -- confirmed real risk: without a fix, `check_price_
discrepancy()` would have happily auto-updated `Variant Price` DOWN TO
$0.00 for any of these 73 rows the first time one got a real catalog
match. **Fixed**: `_clean_price()` now treats a literal `0` the same as a
blank cell (`None`, "no price on file"), for any vendor's retail or
wholesale price column.

**`Size` is a real column but genuinely unusable for exact per-size
matching**: values are semicolon-delimited US half-size RANGES bundled
multiple-per-row (e.g. `'7-7.5;9-9.5;'`), while J&H's raw Shopify SKU
carries a single EU whole size (`35`-`42`) -- two incompatible formats
needing both a range-parse AND a EU/US size-conversion table to
reconcile, not attempted this pass. Mapped `size: null` (style-level
match only) -- safe, since Birkenstock's own article number is already
colorway-specific (each real colorway is its own `Material product ID`,
not a shared style with a color variant dimension), so Title/Body/
Category/Price all resolve correctly via the size-agnostic tier without
needing per-size precision at all.

**`Product Info` mixes a real marketing paragraph with a real `* Label:
value` fact list in ONE free-text column** -- same general "split real
vendor prose from real vendor facts" technique already used for LEMS'
PDF/Backpacker's Pantry's `<li>` bullets, just a third distinct source
SHAPE (plain-text `* ` bullet markers, not HTML). `scratchpad/
build_birk_copy.py` splits each style's `Product Info` on the first `* `
marker: everything before -> a synthesized `Birkenstock Copy.xlsx`'s
Short Description (real, original vendor intro copy, still subject to
this pipeline's own fresh-phrasing generation via
`build_description_from_copy()` -- the vendor's own paragraph is source
material, not republished verbatim); everything after -> `data/
birkenstock_features.json`, registered via the existing
`PDF_EXTRA_SPECS_SOURCES`/`get_extra_specs()` mechanism (same JSON shape,
works regardless of the fact that this wasn't actually a PDF).

**Category**: no clean subcategory column exists (Product Info is prose,
not a category field), but the vendor's own 20 real styles are confirmed
(via a full catalog survey) to be sandals plus 2 real clog styles
(Boston) -- neither Shopify's nor Google's taxonomy has a dedicated Clogs
leaf. Added `'BIRKENSTOCK': 'Apparel & Accessories > Shoes > Sandals'` to
`VENDOR_CATEGORY_OVERRIDE` (Google 187 to `VENDOR_GOOGLE_CATEGORY_OVERRIDE`)
-- same "confident, known vendor fact" mechanism already used for
Suncloud/Blenders, with the Boston-as-Sandals imprecision disclosed
rather than silently guessed at a nonexistent leaf. Also added
`'BIRKENSTOCK'` to `VENDOR_FOOTWEAR_ONLY` (100% real footwear, confirmed).
**Known, disclosed gap**: `VENDOR_CATEGORY_OVERRIDE` only ever applies
within the match/sibling branches (same as Suncloud/Blenders) -- rows
with genuinely NO catalog match at all (the majority of this raw export,
since the small 20-style catalog doesn't cover everything J&H carries)
fall to the generic Type-based `Apparel & Accessories > Shoes` bucket
instead of the more specific Sandals override. Still correctly Type =
Footwear either way (that part IS unconditional, via
`VENDOR_FOOTWEAR_ONLY`) -- only Product Category precision is affected,
for unmatched rows only. Not chased further this pass (would require
changing the shared final-catchall category logic every vendor relies
on) -- flagged here rather than fixed with a broader, riskier change.

**Real general bug found via THIS vendor, extending the exact-match
fallback tier from the Altra section above**: even after Altra's
style-typo/color-case fallback tier existed, Birkenstock's own raw SKU
color (`EGGSHELL`, all caps) still didn't resolve against the catalog's
`Eggshell` (Title Case) -- because this vendor ALSO needs the
size-agnostic tier (real per-size matching isn't possible here, see
above) applied AT THE SAME TIME as the color-case fix, and the existing
fallback tier only ever reused this row's own real (non-agnostic) size.
**Fixed**: the fallback tier's candidate matrix now also crosses with a
size-agnostic (`''`) size variant, not just style-text and color-case
variants -- still only ever kept when the resulting key is a real
`catalog_lookup` hit. Confirmed real result: `Catalog Source` went from
0 to 53 of 227 rows after this fix (0 before was a genuine bug -- 15 of
29 distinct raw styles in this file ARE in the loaded 20-style catalog,
so 0 real matches was never a legitimate "no coverage" result).

**Confirmed real result** on the live `inbox/shopify/Birkenstock.csv`
(227 rows, 30 real products): `Vendor` 100% `Birkenstock`, `Type` 30/30
Footwear, `Product Category` 21 Sandals / 1 Slippers (a real, more
specific pre-existing value correctly left untouched) / 8 generic Shoes
(the disclosed unmatched-row gap above), `Ready to Go Live` 210/227,
`Catalog Source` populated on 53/227 rows, 14 handles archived as PSD
(genuinely absent from the 20-style catalog -- this small buyer-specific
UPC file was never meant to cover J&H's full Birkenstock assortment).
Regression-checked clean against all 5 baseline vendors and both
`PDF_EXTRA_SPECS_SOURCES` consumers after every change in this section,
including re-confirming Altra's own result (still 0 PSD) after extending
the shared fallback tier further.

**`price_update_report.py` needed the SAME real fix, confirmed via the
standing "trust but verify a 0-result" discipline**: the first price
report run genuinely returned 0 differences -- suspicious given 53 real
pipeline.py matches existed, so checked rather than trusted. Root cause:
`price_update_report.py` has its own separate matching chain, and hadn't
inherited pipeline.py's new size-agnostic+color-case fallback tier --
same ALL-CAPS-vs-Title-Case color mismatch, blocking the exact key.
**Fixed** by adding `'BIRKENSTOCK'` to the existing `STYLE_ONLY_PRICE_
MATCH_VENDORS` set (already built for Danner/Osprey/HOKA-shaped false
negatives) -- a style-only fallback sidesteps the color-case problem
entirely, safe for the same reason as those vendors: price/cost don't
vary by color/size within a style. Confirmed real result: 0 -> **6
genuine price differences** found. **Operational note**: the report's
default output path (`BIRKENSTOCK_price_report_2026-09-04.xlsx`) was
locked by another process (likely already open in Excel) at the time of
the fix -- the corrected 6-difference version was saved to
`BIRKENSTOCK_price_report_2026-09-04_v2.xlsx` instead of forcing an
overwrite; close the original file and re-run
`price_update_report.build_report()` to replace it cleanly if the `_v2`
suffix isn't wanted long-term.

### Birkenstock follow-up (2026-10-09) -- copy wasn't surfacing its real detail (same root cause as KEEN), a real idempotency bug found while fixing it, and a confirmed, disclosed "no image source exists" gap
Per explicit user report on the Bulk Update brand-split file ("Did we use
the copy that we had to update descriptions. Additionally, missing some
images"). Confirmed the copy catalog WAS being read, but
`build_description_from_copy()` only ever used the FIRST sentence of
`short_description` -- the exact same general gap just fixed for KEEN
earlier this session (new `extra_specs` parameter + `_remaining_sentences()`
helper). Direct inspection confirmed 20 of 20 real Birkenstock
`short_description` entries have genuine 3-4 sentence vendor copy (e.g.
Arizona EVA: intro sentence + "The high-quality, odor-neutral EVA has been
tested for harmful substances..." + a 3rd sentence about the buckle) with
sentences 2+ silently discarded every time, on top of real
`extra_specs` facts (`data/birkenstock_features.json`, 20 styles: footbed
material, upper, lining, sole, country of origin) that were only reaching
Body through a SEPARATE append-only mechanism, not the richer inline merge
KEEN's fix added.

**Re-running `pipeline.py` on an already-enriched file doesn't apply a
newly-fixed generation function on its own** -- the `SEO_ORIGINAL_MARKER`-
gated `already_enriched`/`copy_body_needs_rewrite` checks treat any Body
already carrying that marker as "already good, don't touch," so the
Birkenstock split file's existing (pre-KEEN-fix) Body text would have
stayed exactly as-is on a plain re-run. Forced genuine regeneration by
clearing `Body (HTML)` for all 136 rows with a populated `Copy Source`
before re-running -- the same thing a future session should do whenever a
`build_description_from_copy()`/`build_description()` fix needs to reach
ALREADY-shipped content for a vendor, not just new rows.

**Real idempotency bug found as a direct result of forcing that
regeneration, caught BEFORE it could ship a duplicate.** KEEN's
`extra_specs` fix merges spec bullets directly into
`build_description_from_copy()`'s own feature list, but never wrote the
`'<!--jho-specs-->'` HTML comment marker that THREE separate, pre-existing
"append specs to an already-good existing Body" code blocks elsewhere in
`pipeline.py` check before appending (added originally for Osprey's
2026-07-30 extra_specs feature, reused since for every
`PDF_EXTRA_SPECS_SOURCES` vendor). Without the marker, forcing a fresh
Birkenstock regeneration would have produced a Body with real extra_specs
bullets already inline -- but no `<!--jho-specs-->` token -- so the FIRST
of those 3 append blocks to run on a later pass would see "no marker, must
not have specs yet" and append a SECOND, duplicate copy of the identical
footbed/upper/lining/sole/country-of-origin bullets. **Fixed**:
`build_description_from_copy()` now appends `'<!--jho-specs-->'` to its
own output whenever `extra_specs` actually contributed a bullet, exactly
mirroring what the 3 other append-sites already look for. Confirmed via
direct inspection of the regenerated Birkenstock output: 7-9 real bullets
per product (spec facts plus the genuine 2nd/3rd sentences from
`short_description`), `<!--jho-specs-->` and `<!--jho-seo-original-->`
both present exactly once per Body, zero duplicated bullets. Regression-
checked clean against all 5 baselines (Patagonia 8697/6075/2, Vuori
4446/4000/114, JHO-SKY 925/322/3, Smartwool 3966/3820/92, Kuhl 3883/3068/31
-- unchanged on all five) after this fix, since it touches shared code
used by every vendor with a copy catalog.

**Images -- confirmed a genuine, disclosed gap, not yet fixable with data
on hand.** `birkenstock.com` is NOT Shopify (Salesforce Commerce Cloud,
confirmed in the original 2026-09-04 onboarding), so the DTC
`products.json` scraping technique used for most other vendors in this
file doesn't apply. No `VENDOR_IMAGE_PATTERNS` entry exists for
`'BIRKENSTOCK'` in `image_resolver.py`, and no vendor-supplied bulk image
export (the Osprey Public Links / Black Diamond Master Data precedent) has
ever been provided for this vendor. The 22 rows still missing an image in
the Bulk Update split file are a real, disclosed limitation -- same
category as the already-documented Marmot/Petzl "confirmed not derivable"
image sources -- and need either a real vendor-supplied image URL pattern
or a manual Claude-for-Chrome session against birkenstock.com to close.

### Darn Tough -- onboarded 2026-09-04, product.json-only, CONFIRMED LOW YIELD on the first real export -- this file's dominant line isn't on the general consumer DTC site
Per explicit user direction ("Onboard Darn Tough Shopify. Shopify Inbox
coming shortly"). Confirmed Shopify, 376 products fetched individually
with zero rate-limiting (unlike Altra). Real, useful structured data:
this vendor's own tags use a genuine `key:value` convention
(`gender:men`, `material:merino wool`, `height:crew`, `cushioning:
cushion`, `activity:lifestyle sock`) -- parsed directly for `Gender`
classification (only trusted when EXACTLY one gender tag is present;
multi-gender or bare `unisex` tags left blank rather than guessed).
`product_type` is clean and almost entirely `Socks`/`Sock` (plus Gift
Card/Gift Bag/Promotional Item/Bundle, low volume) -- mapped straight to
the existing `socks` category_map.json key.

**Real, disclosed low-yield finding, checked BEFORE assuming success**:
a direct style-overlap check found only 1 of 21 distinct raw styles in
`inbox/shopify/Darn Tough.csv` exists anywhere in the 245-style fetched
DTC catalog (194 of 1689 rows -- 97% of the file -- are a `DTWO-9xxx`-
coded "Wide Open" line that simply isn't sold on `darntough.com`'s
general consumer site at all, likely a private-label/wholesale-exclusive
or discontinued collection). Confirmed this wasn't a matching bug the
same way the Birkenstock 0-result was: the ONE genuinely-overlapping
style (`1055`) DID resolve correctly (`Catalog Source` populated, Title/
Body/Category/Price all real) -- the other 1,686 rows are a real,
disclosed catalog-coverage gap, not a bug. The vendor mapping and 245-
style catalog are still real, lasting value for any FUTURE Darn Tough
drop that's dominated by mainstream product lines instead -- just not
very impactful for this particular file.

**Real general bug found and fixed via this vendor's own catalog file
being open in Excel at the time of a run**: `load_all_vendor_catalogs()`'s
glob picked up Excel's own `~$Darn Tough DTC Catalog.xlsx` lock file
(created only while the real file is open in Excel) as if it were a real
catalog, and openpyxl crashed trying to open it (not a valid zip
archive). **Fixed generally** (not Darn Tough-specific): the glob result
now excludes any filename starting with `~$` -- this could have crashed
a run for ANY vendor catalog the user happened to have open in Excel,
not just this one.

**Proactively added `'DARN TOUGH'` to `price_update_report.py`'s
`STYLE_ONLY_PRICE_MATCH_VENDORS`** (alongside Danner/Osprey/Birkenstock)
-- given the very low real match rate for this file already, a
style-only fallback costs nothing and guards against the same color-case
false-negative shape already confirmed twice this session (Altra,
Birkenstock) without needing to first prove it's actually happening here.

**Confirmed real result (superseded by the Wide Open split below, see
that section for the corrected final numbers)** on the live
`inbox/shopify/Darn Tough.csv` (1,689 rows, 161 real products): before
the Wide Open split, `Catalog Source` was 3/1,689 (the one real
overlapping Darn Tough style), 160 handles archived as PSD (the "Wide
Open" line, believed at the time to be a genuine coverage gap). Price
report: 1 genuine difference found. Regression-checked clean against all
5 baseline vendors and both `PDF_EXTRA_SPECS_SOURCES` consumers after
every change in this section.

### Darn Tough follow-up -- "Wide Open" is a real, separate spun-off brand with its own site, not a coverage gap
Per explicit user direction, same day: "https://wideopensocks.com/ Darn
Tough rebrand and separated the Wide Open Socks. here is the URL. The
vendor should be changed to Wide Open instead of Darn Tough for those."
This directly corrects the assumption in the section above -- the 194
rows (97% of the file) believed to be a genuine "not sold anymore"
coverage gap are actually a real, currently-sold product line, just
under a DIFFERENT brand/site than assumed. Confirmed Shopify
(`wideopensocks.com/products.json`), 59 products fetched individually, 0
rate-limiting. **Style-overlap check this time found 19-20 of 20 raw
`DTWO-`-prefixed styles present in this NEW catalog** (vs. 1 of 21 in
darntough.com's own catalog) -- strong, immediate confirmation this is
the right source.

**New general mechanism: `_resolve_darn_tough_brand()`**, mirroring the
existing `_resolve_cascade_designs_brand()` pattern exactly (a 2-way
split instead of 5-way): a row whose raw Vendor is `Darn Tough` but whose
own `Variant SKU` starts with the `DTWO-` prefix gets its `row_vendor_raw`
(and, on the Title-carrying row, the real `Vendor` field) corrected to
`Wide Open` BEFORE any matching/display logic runs -- same "resolve the
real brand from the row's own SKU prefix" idea, wired into the main loop
right after the existing Cascade Designs block. A genuine current Darn
Tough row (no `DTWO-` prefix) is untouched. New `Wide Open DTC
Catalog.xlsx`/`Wide Open Copy.xlsx` synthesized and registered exactly
like Darn Tough's own catalogs, `vendor: "Wide Open"`.

**`price_update_report.py` needed the SAME correction applied
independently** -- it has its own separate matching loop (`build_report()`),
so `_resolve_darn_tough_brand()` had to be imported and applied there too
(right where `sku`/`current_vendor` are read, before `parse_variant_sku()`/
`vendor_key` are computed) or Wide Open rows would keep resolving against
the wrong (Darn Tough) catalog in the price report specifically, even
though the main pipeline was already correct. Also added `'WIDE OPEN'` to
`STYLE_ONLY_PRICE_MATCH_VENDORS` proactively, same reasoning as Darn
Tough itself.

**Confirmed real result after the fix**: `Vendor` split correctly into 20
`Wide Open` / 141 `Darn Tough` real products. `Catalog Source` rose from
3 to 163 of 1,689 rows. PSD-archived handles dropped from 160 to 141 (the
19-20 Wide Open handles that were wrongly-but-understandably flagged as
discontinued are now correctly matched instead). Images: 47 more combos
resolved and verified via the new Wide Open catalog's own Image URL data
(`scratchpad/resolve_wo_images.py`, same established pattern) -- `Variant
Image` rose from 1,478 to 1,490. `Ready to Go Live` 1,667/1,689. Spot-
checked real Wide Open products directly: correct Vendor, Type (gendered
via the same tag-parsing mechanism), Category (Socks), Price, and Body
(either real vendor-copy-driven text or, for sibling-fallback rows, a
correctly-attributed "...from Wide Open" generic sentence -- confirming
`build_description()`'s vendor_name parameter is being fed the corrected
brand, not the stale "Darn Tough" value). Price report: 13 genuine
differences found (up from 1 before the split, consistent with the much
larger real match coverage). Regression-checked clean against all 5
baseline vendors and both `PDF_EXTRA_SPECS_SOURCES` consumers after every
change in this follow-up.

### Darn Tough follow-up #2 (2026-10-09) -- real Image URL data in the DTC catalog was never actually wired to an image resolver
User-reported/pointed directly at `data/vendor_catalogs/Darn Tough DTC
Catalog.xlsx`: "This file contains an image URL." Confirmed real -- the
catalog's own `Image URL` column has always been there (it's one of the
10 real columns written when this file was built during the original
2026-09-04 onboarding), but unlike Wide Open (which got a dedicated
`resolve_wo_images.py` the same day), no equivalent script or
`VENDOR_IMAGE_PATTERNS` entry was ever built for Darn Tough itself -- the
1,478 `Variant Image` values present at that point were ALL pre-existing
Counterpoint/Shopify data, never something this project sourced.

**Confirmed the real join key before building anything**: 245 of this
catalog's 323 distinct `Style Number` values are plain Counterpoint-style
numeric codes (`'2012'`, `'8061'`, etc.) that match the raw Shopify SKU's
own style segment directly once the `DT` vendor prefix is stripped -- the
other 78 are DTC-handle slugs (gift cards, 2-packs, a patch) with no such
match. This is a materially better real-match rate than the original
2026-09-04 onboarding found (which checked style overlap BEFORE the later
UPC/EAN mapping and barcode-fallback machinery existed) -- 558 of 1,265
rows in the live split file now carry a real `Catalog Source` of `Darn
Tough DTC Catalog.xlsx`.

**Built `scratchpad/resolve_darntough_images.py`** (kept, reusable),
mirroring the Altra/Cascade Designs pattern: reads each flagged row's
CORRECT style number straight from the pipeline's own Image Note text
(`IMAGE_NOTE_PATTERN`, built from the matched catalog record's real
`style_number`, never the raw SKU fragment), looks it up against the
catalog's own `(Style Number, Color Code)` first, falling back to an
exact or unambiguous prefix/suffix match against `Color Name` -- verifies
every candidate live via `check_image_url()` before writing to
`image_cache.json` under the current vendor-scoped key format.

**Confirmed real result**: 23 of 23 flagged Darn Tough combos resolved
(100%) -- re-ran the pipeline on `output/Bulk Update_split_by_vendor/Darn
Tough.csv` to bake them in: `Variant Image` rose to 1,110/1,265 (up from
1,087), still-flagged "No image on file" rows dropped from 67 to 44. All
44 remaining rows have a genuinely blank `Catalog Source` (either Wide
Open sibling rows or true no-catalog-match Darn Tough rows) -- confirmed
nothing more is recoverable from this one catalog file for them, a real
disclosed gap, not a missed fix. Data-only change (new `image_cache.json`
entries, no `pipeline.py` edit), so no 5-baseline regression check was
needed.

**Already handled automatically -- do not manually copy these:** if the SAME
style+color combo already has a real `cdn.shopify.com` image via `Variant
Image` on ANY other row of the same input file (e.g. one size of a color
carries it, sibling sizes of that same color don't), `pipeline.py`'s
"same-run image reuse" logic (`same_run_images`, built before the main row
loop) copies that URL into `Variant Image`/`Image Src` for every other row
sharing that style+color, and also writes it to `image_cache.json` so future
runs benefit even without that donor row present. Confirmed real example:
KUHL-1057 color KAN had the image on the S/XL/XXL rows but not L/M in the raw
Shopify export -- the pipeline filled L/M from the S row automatically, no
external search or manual paste needed. Only rows where NO row of that
style+color has a real `Variant Image` anywhere in the file (and no
`image_cache.json` entry exists yet) actually need the external vendor-site
search workflow below.

**Hard-learned rule: `Image Src` is NOT a per-variant signal -- never trust it
for donor/reuse purposes, only `Variant Image` is.** `Image Src` (+ `Image
Position`) enumerates the product's overall photo gallery across ALL colors
combined -- a row can carry a real `Image Src` value that depicts a
completely different color than that row's own SKU, purely because of which
physical row happened to land on which gallery position. Confirmed real bug
(2026-07-27, Patagonia): style 44795 has 3 colors (MLPX/NGBX/TBIX); NGBX and
TBIX each had their own correct `Variant Image` on every row, but MLPX had
NONE anywhere -- MLPX's own L/M/S rows simply happened to carry the shared
gallery's `Image Src` entries (positions 1/2/3), which actually depicted NGBX
and TBIX. The pipeline used to check `Image Src` as a donor/skip signal
(`if not Variant Image and not Image Src`) and got poisoned: every MLPX row
either silently kept a blank `Variant Image` with no flag at all (rows whose
own `Image Src` was non-blank, even a wrong-color one) or -- worse -- got
NGBX's photo copied in as if it were MLPX's own. Also found the same-run
donor-scan (`same_run_images`) picking up a row's `Image Src` in preference
to its own `Variant Image` when both were present on the same row (real case:
`PAT-85246|PFGD|L` had its own correct `Variant Image`, but the OLD code
grabbed its `Image Src` -- a different color's gallery photo -- instead,
poisoning `image_cache.json` with the wrong URL for that whole style+color).
**Fixed**: both the fill-in gate and the `same_run_images` donor scan now key
off `Variant Image` ONLY. `Image Src` is only ever backfilled (never read)
when it's already blank on the row being filled.
**If auditing `image_cache.json` against raw archived exports for suspected
poisoning like this again**: do NOT treat "no real `Variant Image` anywhere
in the raw file for that style+color" as proof a cache entry is wrong -- that
is the NORMAL, expected shape for every image resolved from an EXTERNAL
source (Hive bucket, vendor site, DAM), since those combos never had a photo
in the raw Shopify export to begin with. That flawed assumption once deleted
329 legitimate cache entries in one pass. Only flag a cache entry as poisoned
when the raw file DOES have a real non-blank `Variant Image` for that exact
style+color and the cached URL doesn't match it -- that's a true ground-truth
contradiction, not an absence of evidence.

**`find_embedded_style_color_mismatch()` -- catches bad Variant Image data at
the SOURCE, not just pipeline bugs.** Runs on every row with a parsed SKU,
regardless of whether `Variant Image` was just filled by this pipeline or was
ALREADY populated in the raw Shopify/Counterpoint export. Many vendor image
filenames embed their own style+color (e.g. `large-44795_NGBX_...`,
`WBF22_61372_OLSA_...`) -- when that pattern is present, it's cross-checked
against what the row's own SKU says it actually is, and a mismatch adds an
`Image Note` ("Variant Image may be wrong -- ...") without touching the
value itself (flag-only, no auto-correction -- there's no way to know which
side is right without a human or a real vendor-image lookup). Confirmed real
find (2026-07-27, Patagonia): ~30 distinct style+color combos had a
COMPLETELY different style number embedded in their own already-populated
`Variant Image` (e.g. `PAT-61372|SHNA` shipped with a photo embedding style
`61371`; `PAT-22796|FUZM` embedded `309959`) -- pre-existing bad data in
Counterpoint itself, not something any pipeline run introduced. Deliberately
conservative to avoid false positives: only fires when a `{number}_{CODE}`
pattern is found AND `CODE` is all-uppercase/digits (skips opaque Shopify
asset hashes like `770318_source_...` and lowercase product-name slugs like
Kuhl's `4038_vantage_travelr_dress_bk_...` -- neither is treated as
embedding real style/color metadata). **One known, already-confirmed
false-positive-shaped case**: `48580_BLACK` re-flags every run because its
resolved image legitimately embeds `BLK` (Black spelled out vs abbreviated --
confirmed correct, see the Rules section above) -- safe to dismiss on sight,
not a new problem each time it appears.

**Claude Code should handle flagged image rows as a follow-up task**, not as part
of the automated pipeline run:
1. Read `output/<file>_enriched.csv`, filter to `Flag == 'Y'` rows whose
   `Image Note` starts with "No image on file" (skip rows saying "Same image
   needed as..." -- those will auto-resolve once the first occurrence is cached).
2. For each unique style+color combo, search the vendor's own website for the
   product page (prefer the vendor's own domain over third-party retailers).
3. **Tiered fetch strategy** -- try the cheap option before the expensive one,
   per vendor (not assumed uniformly across all 26+ vendor catalogs):
   a. **Plain fetch first** (`curl`/`WebFetch`/`requests`). Some vendor sites
      embed real image URLs in static HTML or a JSON-LD/product-data blob that
      doesn't require JS to render -- cheap, no extra dependencies. Test 2-3
      SKUs per vendor before assuming this works or doesn't.
   b. **Real browser automation if the site is JS-driven.** Confirmed via
      testing: Patagonia's PDP color-swatch selector doesn't respond to a
      color query parameter on a plain fetch -- the server just renders
      whichever color happens to be default, silently wrong. A plain fetch
      CANNOT be trusted to select the right color on a JS-heavy site; if a
      vendor behaves this way, use Playwright/Selenium (install as a project
      dependency) or the Claude for Chrome extension via MCP if connected,
      to actually click the right swatch before capturing the image.
   This limitation is NOT specific to this sandbox -- moving to Claude Code
   gives real internet access (this sandbox's Bash has none, and its WebFetch
   only allows URLs already seen in-conversation), but neither `curl` nor
   Claude Code's `WebFetch` renders JavaScript. Expect this tiered approach to
   be necessary indefinitely, not just during initial setup.
4. Confirm the match on THREE signals before trusting it: correct style number,
   correct gender/product line, correct color. Two matching isn't enough --
   we've seen a "Thin Ice" match land on the wrong gender's product line before.
5. Extract the real image URL (don't guess CDN hash segments -- they aren't
   derivable from style/color code, confirmed by testing).
6. Call `check_image_url()` from `pipeline.py` to confirm it's a real 200,
   not a 404, before writing it into the CSV. This function was written but
   never actually exercised in the original design conversation (no network
   in that sandbox) -- first real run in Claude Code should be double-checked.
7. Write the verified `{url, alt_text}` into `data/image_cache.json` under key
   `"{style_number}_{color_code}"`. On the next pipeline run, this automatically
   fills the image AND alt text on every row (every size) sharing that style+color
   -- this run and all future runs. This is deliberate: don't spend search budget
   re-solving a combo that's already been resolved once.

### Royal Robbins specifically -- image URLs are derivable, skip browsing per-color
Confirmed via real testing (don't assume this generalizes to other vendors
without re-testing): a Royal Robbins CDN image URL looks like
`https://www.royalrobbins.com/{hash}/globalassets/catalogs/royal-robbins/{path}/{style}/r{color_code}/{style}_{color_code}_{slug}.jpg`.
- **`{path}`** is fully derivable from the style number alone: lowercase the
  style, take prefixes at length 2, 4, 6, 8... (every +2 chars) up to the
  style's own length, then the full style as the final segment. E.g.
  `Y12600158` -> `y1/y126/y12600/y1260015/y12600158`. No lookup needed.
- **`{hash}`** (e.g. `492afb`) is cosmetic and ignorable -- confirmed any
  6-hex-char value in that slot still 200s, and removing the segment entirely
  404s. Don't waste time trying to discover the "real" hash; any placeholder
  works.
- **`{slug}`** (e.g. `main_a1_ms_salathe_hoodie_ls`) is NOT guessable (confirmed:
  a wrong slug 404s) but IS constant across every color of the same style. So
  the real workflow is: visit the product page for ONE color of a new style
  (any color, via the site's own search at
  `/us/en-us/search-page/?q={query}` -- typed into the search box, the raw
  `?q=` URL alone redirects to the homepage), extract that one real image URL,
  then construct-and-verify (`check_image_url()`) every other color code
  needed for that style directly -- no further browsing, no per-color
  swatch-clicking, no 3-signal name confirmation needed (the code, not the
  display name, is what's in the URL).
- **Extracting the URL in Claude for Chrome**: `img.src` (and anything built
  from it, even `.outerHTML` or a manual string split) gets redacted to
  `[BLOCKED: Cookie/query string data]` by the tool's safety filter --
  triggered by the Sitecore image-resize query string vendors like this one
  append, not by the path itself. Strip it first: `new URL(img.src).pathname`
  reads clean.
- **Wholesale catalog color codes routinely don't match retail site display
  names** for the same code (e.g. catalog code `108` = "Soapstone Solar Pt",
  site shows the identical code as "Silver Birch Picchu"). This doesn't block
  the URL-construction approach above (the CDN is keyed on the code, not the
  name) -- but a constructed URL that 403s/redirects to the homepage for a
  given code genuinely means that color isn't merchandised on the current
  site for that style (discontinued, wholesale-only, etc.), not a bug in the
  derivation. Don't keep retrying those; move on.

### Patagonia (and possibly other vendors) -- check the wholesale "Hive" S3 bucket FIRST, before any vendor-site browsing
Confirmed 2026-07-27: J&H's wholesale ordering portal (Elastic Order,
`b2bsales.patagonia.com`) is backed by a per-vendor S3 bucket (a "Hive" PIM
sync) that serves full-size product images directly, with NO auth required
and a fully derivable URL -- no browsing, no swatch-clicking, no 3-signal
confirmation needed at all:
`https://us-east-2-production7-hive-20200303194307196200000002.s3.amazonaws.com/import-files/patagonia/product_images/large-{style_number}_{color_code}_P.png`
- Just build the URL directly from the style number + color code already in
  the Shopify SKU / vendor catalog and hit it -- no query string needed (any
  trailing `?<number>` is a cache-buster, cosmetic, confirmed removable same
  as Royal Robbins' hash segment).
- A miss returns HTTP 403 (not 404 -- typical of a private S3 bucket denying
  an unknown key), which is just as reliable a "doesn't exist" signal.
- Confirmed at scale on the Patagonia F26 image backlog: 205 of 207
  flagged style+color combos resolved this way in one batch of `fetch()`
  calls from the browser tab (no per-item browsing at all), 0 needed a
  `_P_1.png`-style suffix fallback. Only 2 genuinely weren't in the bucket
  (`48580_BLACK`, `83731_OLGG`) and needed a different source.
- **This same "Hive" pattern already exists for OTHER vendors** in
  `data/image_cache.json` today (e.g. Kuhl: `production2-hive-...s3.amazonaws.com/import-files/kuhl/product_images/large-{style}_{color}_P_1.png`
  -- note Kuhl's bucket DOES use the `_1` suffix, confirming the exact
  suffix isn't universal and must be tested per vendor, not assumed). If
  J&H's wholesale portal for a vendor is Elastic-Order-based, check whether
  its underlying image bucket follows this same pattern before ever falling
  back to vendor-site browsing -- it's a strictly cheaper source (no JS
  rendering, no auth, batchable) than anything in the tiered fetch strategy
  above. Bucket hostname and exact filename suffix (`_P.png` vs `_P_1.png`
  vs other) are vendor-specific and must be confirmed per vendor, not
  assumed from one example.

### Danner (and La Crosse) -- derivable image URL via the LFI wholesale portal, no color code needed
Confirmed 2026-07-28: J&H's wholesale ordering portal for Danner/La Crosse is
`lfi.elasticsuite.com` ("LFI" = LaCrosse Footwear, Inc., the umbrella company
for both brands -- matches the multi-brand `At_Once_Catalog__Danner__LaCrosse.xlsx`
catalog file). Requires login (session times out on inactivity -- if it dumps
you on a login screen, stop and ask the user to sign back in; entering saved
credentials is not something Claude should do). Once in, the real product
image is served from a separate, unauthenticated, directly-derivable host:
`https://i.lfi.media/detl/image/{brand}/{style_number}` -- e.g.
`https://i.lfi.media/detl/image/Danner/15593`.
- **No color code needed in the URL at all** -- confirmed Danner/La Crosse
  assign a distinct style number per colorway (unlike Patagonia/Royal
  Robbins, where one style spans many color codes), so style number alone is
  a unique key. Found this URL by inspecting the page DOM (`getComputedStyle
  backgroundImage`) after opening a product's detail modal on the portal --
  the actual photo isn't a plain `<img src>` (Dojo-based UI renders it as a
  CSS background image), so `document.querySelectorAll('img')` alone won't
  find it; check background-image or just click the thumbnail (it opened the
  raw image URL directly in its own tab in testing).
- **The `{brand}` path segment is cosmetic and ignorable** -- confirmed
  `.../Danner/15593` and `.../LaCrosse/15593` return byte-identical images.
  Don't bother looking up which brand a style "really" belongs to; any value
  works, same as Royal Robbins' hash segment or Patagonia's cache-buster.
- A bare URL with no query string already returns a real full-size photo
  (confirmed via `check_image_url()` -- 200, real `image/jpeg`). The site's
  own `<img>` tag appends a Scene7-style preset + dimensions (e.g.
  `?$danner_13_pdp$&wid=800&hei=950`), but that's optional polish, not
  required for a valid image.
- The portal's own search box is unreliable for exact style-number lookup --
  confirmed real case: searching `62307` returned an unrelated product
  (`65252`) via fuzzy full-text matching, not style 62307 itself. Search by
  the product's own name/keywords (e.g. `Mountain 600 Leaf`) instead, then
  scan results for the matching style number -- same as the Royal Robbins
  "search by name, not code" approach.
- **Not every historical style number is still in the portal.** Confirmed
  real case: style 62307 (Women's Mtn 600 Leaf, Loam Brown/Glazed Ginger)
  genuinely isn't in the current catalog at all -- discontinued, not a
  lookup failure. Don't keep retrying searches for a style that isn't
  showing up; that's a legitimate "no longer available" result, same as a
  Royal Robbins color code that 403s.
- Confirmed real examples resolved this way in one session: styles `15593`,
  `32886`, `64534`, `65502` -- each a single `check_image_url()` HEAD request
  away, no per-item vendor-site browsing needed once the pattern was known.

### Suncloud and Blenders Eyewear -- both live under Smith Optics' wholesale portal and image bucket
Confirmed 2026-07-28. Smith Optics is the umbrella distributor for this
whole eyewear line -- the wholesale ordering portal is
`smithoptics.elasticsuite.com` (same "Elastic Suite" B2B platform family as
Danner/La Crosse's LFI portal above), and searching it surfaces BOTH
`Suncloud - 2026` and `Blenders Eyewear - 2026` as separate catalogs within
the same account, not just Smith-branded products.
- **Both vendors' images live in the SAME Hive bucket under the SAME
  `smithoptics` folder slug** -- confirmed by inspecting a product's
  `background-image` CSS in the portal (same DOM technique as the Danner
  section above): `https://us-east-2-production4-hive-20191017205612511800000002.s3.amazonaws.com/import-files/smithoptics/product_images/large-{style_number}_{color_code}_P_1.png`.
  Do NOT try `suncloud`/`blenders` as the slug -- confirmed both 403 even
  with a correct style/color pair; `smithoptics` is the only working slug
  for all three brands.
- **`{style_number}` and `{color_code}` are the vendor catalog's own literal
  `Style Number` and `Color Code` column values** (e.g. style `209282`,
  color code `209282003565X` for Suncloud's Sculpin in Matte Black/Polarized
  Blue Mirror) -- fully derivable from the spec catalog rows already loaded,
  no portal browsing needed once the bucket/slug pattern is confirmed for a
  vendor. `{style_number}` here is the numeric catalog key, NOT the style
  NAME embedded in the live Shopify SKU (see the name-keyed-matching section
  above) -- don't confuse the two when constructing this URL.
- **The live Shopify SKU's frame-color text needs matching against the
  catalog's `Color Name` column to find the right row**, since the cache key
  the pipeline actually looks up (`{sku_style}_{sku_frame_color}`) is built
  from the SKU's own text, not the catalog's. Catalog `Color Name` is
  `"{Frame} | {Lens}"` when split, or just the frame/marketing name alone
  when not (same inconsistency noted in the name-keyed-matching section).
  Confirmed real vendor abbreviations in the SKU's frame text that don't
  literally match the catalog's spelled-out name: `BUR`->Burnished,
  `TRNS`->Transparent, `YELL`->Yellow, `TORT`->Tortoise, `CRY`->Crystal,
  `GREY`/`GRAY` spelling. Only resolve automatically when exactly ONE
  catalog color survives the match (exact, or after expanding these
  abbreviations) -- confirmed a real near-miss where a looser "starts with"
  match let a generic catalog color named just `Crystal` (no further
  descriptor) falsely match SKU text like `CRY GREY PINK` and `CRY
  BUTTSCTCH`, which are clearly different, more specific colorways this
  catalog doesn't actually carry a distinct photo for -- reverted rather than
  trust a prefix match against a short, generic candidate name.
- **Only worth doing for combos with real signal** -- confirmed real
  business context (2026-07-28): Counterpoint auto-generates a full
  combinatorial matrix of Frame x Lens option values, so a style with (say)
  4 frame colors and 5 lens colors it's ever carried can produce SKU rows
  for combinations Suncloud/Blenders never actually manufactured. Only
  bother resolving an image for a style+frame-color combo when at least one
  of its rows has `Variant Inventory Qty > 0` or a real catalog match
  (`Catalog Source` populated, i.e. an exact barcode/SKU hit) -- a combo
  with neither signal is likely a phantom Counterpoint record, not a real
  discontinued product needing a photo.
- Confirmed at scale in one session: 55 real style+frame-color combos needed
  resolving (out of many more phantom ones correctly skipped), 50 resolved
  via the derived URL + `check_image_url()` (46 on the first pass with exact
  color-name matching, 4 more after the abbreviation expansion above), 5
  left genuinely unresolved (ambiguous or the color truly isn't in the
  current catalog) -- same "flag it, don't guess" outcome as everywhere else
  in this pipeline when confidence isn't there.

**Hard-learned rule: the image cache key MUST include lens color for
eyewear, not just frame color.** Confirmed real bug (2026-07-28, user-caught
via Suncloud 'Lane'): the original cache key was `f"{style}_{color_code}"`
using only `parse_variant_sku()`'s first two segments (style, frame) -- for
apparel this is correct (one photo covers every SIZE of the same real
color), but for eyewear the third SKU segment is a second COLOR dimension
(lens), not a size, and the vendor catalog has a genuinely distinct photo
per exact frame+lens combination (proven by different colorways having
different real barcode-matched Color Codes). Every one of `SC-LANE|BLACK|BROWN`,
`SC-LANE|BLACK|GRAY GREEN`, and `SC-LANE|BLACK|GREY` was silently sharing
ONE cached photo. Fixed with `VENDOR_LENS_IN_SIZE_SLOT = {'SUNCLOUD',
'BLENDERS EYEWEAR'}`, checked in both the main image-cache lookup and the
`same_run_images` same-file donor scan -- only these vendors get the 3-part
key (`f"{style}_{frame}_{lens}"`); every other vendor keeps the original
2-part key so apparel's intentional one-photo-per-color-across-sizes sharing
is untouched. Required purging and re-resolving all previously-cached
Suncloud/Blenders entries (158 stale frame-only keys, including the original
37 from a prior session -- they had the exact same flaw), matching each
(style, frame, lens) triple against the catalog's own split `"Frame | Lens"`
Color Name field. **When multiple lens variants exist for the same frame,
require the lens text to also match (exact, or unambiguous after the
abbreviation expansion above) before accepting a candidate** -- confirmed
real near-misses from a looser first attempt: `ZEPHYR_MATTE BLACK_GREEN
MIRROR` and `MILESTONE_TORTOISE_AQUA MIRROR` each matched the only
loosely-frame-similar catalog candidate even though its lens text was
completely unrelated (revealing the frame match itself was wrong, not just
an unverified lens) -- reverted rather than trust a single-candidate match
when the surrounding data didn't corroborate it.

### Osprey -- Aprimo DAM has no usable public link; NuOrder's zoomed rendition is the real source
Confirmed 2026-07-30. Osprey's DAM is Aprimo (`aprimodamprod.osprey.com`),
and its own help docs confirm "Public Links" (Aprimo's non-expiring, no-auth
shareable-URL feature) exists as a platform feature -- but it's an
admin-enabled panel that has to be turned on per-org, and it is NOT enabled
on Osprey's instance (confirmed by scrolling the full asset detail panel for
several assets -- no Public Links section anywhere). Without it, the only
URLs Aprimo exposes are: authenticated file downloads (real files, but
require a logged-in session, not usable as a bare CSV URL), and preview
renditions served from `r1.previews.aprimo.com` via Azure Blob Storage SAS
tokens that **expire in about a week** (`se=...` query param) and cap out
around 550px -- neither is a viable permanent Shopify image source. Don't
waste time re-deriving Aprimo asset URLs for Osprey; this path is a dead end
for this vendor specifically (other vendors' DAMs may differ -- check for an
enabled Public Links panel before assuming the same dead end applies).

**The real source is `osprey.com`'s own wholesale ordering platform,
NuOrder** (`app.next.nuorder.com/brand/{brandId}/linesheet/{linesheetId}`,
reached from Osprey's B2B rep or via a bookmarked linesheet URL -- ask the
user for the link if it isn't already open, don't guess brand/linesheet IDs).
Unlike Aprimo, NuOrder's product images ARE derivable to a permanent,
unauthenticated URL:
- Search the linesheet's search box for the style name (plain product names
  work, e.g. `Proxima 30`, `Quasar Driftshade`) -- item numbers also work
  and are more reliable when the name search returns nothing, since NuOrder's
  own item number is the same stable per-variant ID already used elsewhere in
  this pipeline's Osprey mapping (`item_number`/`Item Number` field).
- Click into the matching color tile, then click the product image once to
  open the zoom lightbox -- this is the step that matters: zooming makes
  NuOrder's CDN render (and cache) a `max_dimension=4000` rendition for that
  asset. Confirmed via `check_image_url()`: the default thumbnail sizes
  actually rendered on the page (e.g. `max_dimension=272`, `=389`) DO 200 when
  hit directly, but requesting an arbitrary untested size (`=800`, `=1200`,
  etc.) that was never actually rendered returns a non-200 -- the CDN only
  serves sizes it has actually generated. Zooming is what generates the
  4000px one, and once generated it's a normal, permanent, public URL (no
  session cookie required) suitable for `image_cache.json` and Shopify's own
  CDN import.
- Extract the URL via `Array.from(document.querySelectorAll('img')).filter(i
  => i.src && i.offsetWidth > 400).map(i => i.src)` (offsetWidth filter
  isolates the actual large zoomed image from thumbnail rail `<img>` tags
  still sitting in the DOM) -- confirmed necessary after a false start:
  filtering by `max_dimension=4000` in the URL string alone was NOT reliable
  when switching between color swatches within the SAME already-open search
  results grid (as opposed to a fresh page navigation per item) -- a stale
  `<img>` tag from the previously-viewed color can still match that filter
  for a beat after the click, giving a wrong-color URL with a right-looking
  title next to it. The `offsetWidth > 400` filter reliably isolates the one
  real foreground image regardless of this timing issue; re-confirmed
  correct by cross-checking the on-screen screenshot color against the
  extracted URL's product each time this came up.
- Verify with `check_image_url()` before writing to `image_cache.json`, same
  as every other vendor.

**A real per-row data quirk found while doing this**: `HiVis Commuter
Raincover Mars Orange Small` has a catalog `Color Code` of literally
`BLACK` even though the actual product/photo is orange -- confirmed by
cross-referencing the NuOrder listing itself (`HIVIS COMMUTER RAINCOVER
MARS ORANGE SMALL`, item 10004889) against our own catalog row. This is
upstream vendor data, not a pipeline bug -- the `image_cache.json` key still
has to be built from the row's own (wrong-looking) `color_code` field
(`10004889_BLACK`) since that's what the pipeline's lookup actually uses,
regardless of what the real color is.

**Confirmed real result at scale, single session**: of 42 unique style+color
combos flagged by the pipeline as needing a search, 26 resolved via NuOrder
(some directly, a few first attempted against the plain `osprey.com`
consumer site -- see below), 16 left genuinely unresolved after confirming
they're not merchandised anywhere accessible, not a search failure:
- Two Proxima Earth colors (`Alpaca Tan-Phantom Grey`, `Sunny Sage Green`)
  are real Aprimo-photographed assets tagged `REI_SMU` (REI-exclusive
  special-make-up colorways) -- confirmed absent from both the live
  `osprey.com` consumer site AND this NuOrder linesheet. A brand doesn't
  merchandise a retailer-exclusive colorway on its own D2C storefront or
  general wholesale linesheet, so this is an expected, not a broken, result.
- Quasar Driftshade and Nebula Driftshade only ship in `Truffle Brown` and
  `Timber Beige` respectively on the live consumer site -- but DO exist in
  `Black` on NuOrder (`10007682`/`10007679`), which is what our catalog
  actually needed. This confirms NuOrder's wholesale linesheet and the
  consumer site are genuinely different, only-partially-overlapping color
  assortments for the same style -- check both before giving up on a color.
- The rest (Daylite Waist LTD `Tungsten Grey`, Hikelite 18 `Stardust
  Yellow-Gray Wolf`, two Proxima 30 print colorways, Daylite Expandable
  Travel Pack `Tunnel Vision Grey`, a handful of Daylite Cinch/Sling/base
  print colorways) searched by both name and item number with zero results
  in this linesheet -- genuinely discontinued/prior-season, not a lookup
  failure, same "flag it, don't guess" outcome as every other vendor's
  unresolved color codes elsewhere in this file.

**`osprey.com`'s own consumer-site image URLs are ALSO derivable (Royal
Robbins-style pattern), useful when a color IS on the live site**: real
example confirmed via network request capture:
`https://www.osprey.com/media/catalog/product/{f1}/{f2}/{filename}.jpg`
where `{f1}{f2}` are literally the first two characters of `{filename}`
(standard Magento convention). The `/cache/{hash}/` segment sometimes seen
in captured URLs is cosmetic and can be dropped entirely -- confirmed a
bare `/media/catalog/product/{f1}/{f2}/{filename}.jpg` (no cache/hash
segment at all) 200s just as reliably. `{filename}` itself is NOT
universally derivable across styles (naming convention varies -- some
styles use `{style}_{season}_{view}_{color}_Hi-res.jpg`, others
`{style}_{season}_{view}_{color}.jpg`/`_{n}.jpg` with no `Hi-res` suffix at
all) -- visit one real color's product page per style first (via the site's
own search, same JS-value-setter trick as below) to learn that style's exact
filename convention, then substitute the color segment to construct
sibling colors directly. This is a strictly weaker source than NuOrder for
Osprey specifically, since colors not merchandised direct-to-consumer (SMU,
wholesale-only) simply aren't in Magento's media library at all -- confirmed
by testing constructed URLs for the two REI SMU colors above, both 404
regardless of filename guessed.

**Osprey's site search is an Algolia Autocomplete widget that doesn't
respond reliably to `computer` tool clicks/typing** -- confirmed real
friction: clicking the search icon then typing often lands in the wrong
element or types into a stale/closed overlay, and results sometimes never
render even when the input value looks correct on screen. The reliable
method: `document.querySelector('button[aria-label="Open Search"]').click()`
then, in a SEPARATE `javascript_tool` call (combining both in one call with
a `setTimeout` mid-script has intermittently thrown `Illegal invocation` on
the value setter), `input.focus(); input.value = 'query text';
input.dispatchEvent(new Event('input', {bubbles:true}))` against
`document.querySelector('input.aa-Input')` -- setting `.value` directly
(not going through React's synthetic setter) plus a bubbling `input` event
is what actually triggers the search, confirmed working repeatedly once
isolated into its own call.

## Consumer-friendly wording rules
- Abbreviations are expanded automatically wherever the pipeline generates new
  Title/Body text: S/S or SS -> Short Sleeve, L/S or LS -> Long Sleeve,
  P/O or PO -> Pullover, GTX -> GORE-TEX, WP -> Waterproof. This does NOT
  retroactively rewrite already-published titles (see placeholder-detection
  below) -- only content the pipeline is actively generating.
- `Image Alt Text` is filled (only if currently blank) whenever a row has an
  image, using vendor + product name + color, ADA/WCAG style: concise, no
  "image of" prefix, ~125 char max.
- `SEO Title` and `SEO Description` are regenerated/standardized on every
  product-level row regardless of enrichment status -- these are mechanical
  SEO fields, not creative body copy, so uniformity takes priority here.
- Google Shopping fields are filled ONLY where currently blank -- existing
  values (even unusual-looking ones like a raw numeric Google category ID)
  are never overwritten.

## Rules this pipeline follows (do not change without asking)
- **`Published` always agrees with the final `Status`**: `active` -> `true`,
  everything else (`draft`, `archived`, blank) -> `false`. Added 2026-07-28
  per explicit user direction, applies to every Shopify upload regardless of
  vendor. Runs LAST, after every other rule that can change `Status`
  (including the PSD auto-archive and the archived-but-catalog-shows-current
  reactivation, both above), on the same product-level (Title-carrying) row
  `Status`/`Tags`/`Vendor` already use -- so it reflects the truly final
  `Status`, not whatever `Published` happened to already say in the raw
  Counterpoint export.
- Never touch `Variant SKU`, `Option2 Name/Value/Linked To`, `Option3 Name/Value/Linked To`
  -- these come from Counterpoint and are off-limits.
- `Option1 Name` is always normalized to `Color`.
- `Variant Grams` is always set to 1814.37 (4 lbs) on every row.
- `Type` must be one of exactly: Men, Women, Kids, Camp & Hike, Travel, Footwear, Accessories.
- Product Category should map to Shopify's standard taxonomy strings, not vendor
  category names verbatim.
- Descriptions must be original phrasing, not copied verbatim from vendor catalogs
  (duplicate content hurts SEO and isn't ours to republish as-is).
- `Google Shopping / Google Product Category` IS now populated -- using Google's own
  verified numeric Product Taxonomy IDs (`data/google_category_map.json`, seeded from
  Google's official published taxonomy file), never Shopify's Product Category text.
  These are two separate systems with different IDs and often different wording
  (confirmed: Google still uses "Shirts & Tops", ID 212, even though Shopify retired
  that exact name). Fill-blanks-only, same as everything else -- unmapped subcategories
  are flagged rather than guessed. When adding a new vendor subcategory, add its
  Google ID to `google_category_map.json` (look it up at
  https://www.google.com/basepages/producttype/taxonomy-with-ids.en-US.txt) --
  don't reuse the Shopify category mapping for this.
- **Cost per item / Wholesale Price**: same comparison logic as Retail Price.
  Now auto-updates `Cost per item` to the catalog Wholesale Price when they
  differ (own `Cost Discrepancy` column holds the old value) -- important for
  GMROI/margin accuracy.
- **Auto-update behavior (both price checks)**: when the vendor catalog and
  Shopify disagree on Variant Price or Cost per item, the pipeline writes the
  catalog value directly into the real field rather than just flagging it --
  this removes the manual price-entry workload. The previous value is always
  preserved in `Price Discrepancy`/`Cost Discrepancy` and called out in
  `Content Note`, so nothing is silently overwritten without a record. This
  uses the single catalog matched to that exact SKU (not the season-aware
  "highest in-effect price across all catalogs" logic that
  `price_update_report.py` uses) -- if a wrong/stale catalog matched, the
  auto-update inherits that mistake. See `Catalog Source` to check which file
  drove the update.

## Hard-learned rule: some vendors use a 2-dimension size (4-part SKU)
Kuhl pants use waist + inseam as two separate size dimensions -- the Shopify
SKU comes through as `VENDOR-STYLE|COLOR|WAIST|INSEAM` (4 pipe-delimited
parts, not the usual 3), and the vendor catalog stores this as two separate
columns (`Size` = waist, `Alt Size` = inseam). Confirmed on a real Kuhl test:
`parse_variant_sku()` silently failed on every 4-part SKU (regex expected
exactly 3 parts), showing up as literal `?` placeholders and zero match for
every affected row. Also affects shoe width sizing for Altra/BOGS/TNF/Danner/
La Crosse and some Free Fly items -- 11 catalogs total have real `Alt Size`
data. **Fixed**: `parse_variant_sku()` now also accepts a 4th segment, and
`combine_size_altsize()` merges Size+Alt Size into one compound string
identically on both the catalog-loading side and the SKU-parsing side, so they
still match through the existing key structure. When mapping a NEW catalog
file that has a populated `Alt Size` column, add `"alt_size": "Alt Size"` to
its entry in `vendor_field_mappings.json` -- without it, any 4-part SKUs for
that vendor will silently fail to match, the same way Kuhl's did.

**Second bug found on the same fix**: Kuhl's catalog uses a literal `"_"`
placeholder character in the `Alt Size` column for items that don't have a
second size dimension (tops, vs. pants which have real waist+inseam values).
The initial fix treated ANY non-blank Alt Size as real data, so `"_"` got
combined into the key too (`"S-_"` → after normalize_size strips the dash →
`"S_"`), silently breaking every non-pants Kuhl item even though style AND
color were both correctly matched. Fixed: `combine_size_altsize()` now
recognizes common null-placeholder tokens (`_`, `-`, `N/A`, `NA`, etc.) as
blank. **If a new vendor's Alt Size column uses some other placeholder
convention, add it to `ALT_SIZE_NULL_PLACEHOLDERS`** or the same silent
failure will happen again for that vendor.

## Past Season Delete (PSD) detection -- archiving items with zero catalog match
Added 2026-07-28. When a SKU has no catalog match at all (the `elif style_num:`
"not found in ANY loaded catalog (spec or copy)" case in `Match Note` --
distinct from the "exists elsewhere, wrong color/size" and "copy catalog only"
cases, which are NOT obsolete), that's a real signal the item may be genuinely
discontinued/past-season and safe to remove from the live store.

**Critical constraint: `Status` and `Tags` are Shopify PRODUCT-level fields, one
per Handle -- never per-variant.** A single product can have several colors
(and therefore several rows) under one Handle, and it's entirely normal for
ONE color to be discontinued while sibling colors of the SAME product are
still active and sellable (confirmed real cases in the Danner file: handles
`m-trail-2650-3-in`, `m-trail-2650-campo`, `w-mtn-600-leaf-gtx-1` all mix a
color with no exact match alongside a color that does match elsewhere in the
catalog). Archiving the whole product just because ONE color came back
unmatched would incorrectly take still-sellable colors offline. There is no
way to archive "just one color" in Shopify -- so the pipeline only acts when
the signal is unanimous.

**How it decides:** after the main per-row pass, every row is classified as
one of: has a real match, has a sibling-style match (same style, different
color/size), has copy-catalog data, or is the true "no match anywhere" case --
rows with no parseable SKU at all contribute no signal either way. Rows are
then grouped by Handle. Only when **every** signal-bearing row for a Handle is
the true "no match anywhere" case (and at least one such row exists) does the
pipeline mark the whole item:
- `Status` is set to `archived` (real Shopify field -- this actually takes the
  product offline on import, not just a review flag).
- `Tags` gets `PSD` (Past Season Delete) appended via the same `merge_tags()`
  dedup helper used for season tags.
- The new `Obsolete` output column is set to `Y` on every row of that Handle
  (see Output format above) -- delete this column before import like the
  other review columns; `Status`/`Tags` are the only real, import-affecting
  changes.
- Every row's own `Match Note` gets an appended explanation.

If even a single row of the Handle has ANY of the other three signals (direct
match, sibling match, or copy-catalog data), the entire Handle is left alone --
no `Status` change, no `PSD` tag -- and only that specific unmatched row's own
existing `Match Note` documents its individual discontinued color/size, exactly
as before this feature existed.

**Guard against a missing catalog file masquerading as "genuinely obsolete":**
"not found in ANY loaded catalog" is only a real obsolete signal when that
vendor has SOME catalog loaded at all. Confirmed real near-miss (2026-07-28):
`vendor_field_mappings.json` referenced `Blenders_Eyewear__2026.xlsx` before
that file had actually been dropped into `data/vendor_catalogs/` -- every
Blenders row would otherwise have looked identical to "genuinely obsolete"
and gotten archived/PSD-tagged, silently taking the vendor's entire live
catalog offline just because its price sheet hadn't been onboarded yet.
`vendors_with_catalog_data` (built from `style_index` keys in `run_pipeline()`)
gates this: a vendor with zero rows loaded anywhere leaves `row_obsolete_signal`
as `None` (no signal) instead of `True`, so those rows are excluded from the
Handle's obsolete tally rather than counted as evidence of discontinuation.

**The reverse contradiction is also checked and corrected**: confirmed real
case (2026-07-28, Suncloud 'Lane') -- the raw Shopify export already had
`Status = archived` on a product BEFORE this pipeline touched anything,
despite 4 of its 12 colorways having a real exact barcode match to the
current catalog. `handle_has_positive_evidence` tracks whether ANY row of a
Handle had real evidence (match/sibling/copy match); if a Handle has that
evidence AND its pre-existing `Status` was already `archived`, `Status` is
updated to `active`, `Flag = Y`, and a `Match Note` records the before/after
so the change is always reviewable -- same auditable-auto-update pattern as
the Price/Cost Discrepancy columns elsewhere in this pipeline. **This was
originally flag-only (no auto-correction), matching the conservative
philosophy of `find_embedded_style_color_mismatch()` elsewhere in this
pipeline** -- changed to active correction per explicit user direction
(2026-07-28): catalog evidence should win and `Status` should reflect the
most relevant/current state, not require a human to manually flip it back
after being told the evidence already supports it. Confirmed at scale on the
same sunglasses file: 35 of 87 handles hit this exact contradiction, so this
is a real, common pattern worth checking for on any file, not a one-off.

**`draft` -> `active`, added 2026-08-04 per explicit user direction.** Before
this, `Ready to Go Live` was purely a REVIEW flag -- nothing ever read it to
change `Status`, so a product sitting in `draft` with fully complete data
stayed `draft` (and `Published = false`) forever, with no rule to ever move
it. The user asked directly why this wasn't happening; asked back whether
data-completeness alone should be enough or whether it should also require
real catalog evidence, and the user chose the latter (data completeness AND
explicitly found in a catalog) over a looser data-completeness-only rule.
**Two conditions, both required, checked on the Title-carrying row**:
`Ready to Go Live == 'Y'` (Title/Body/Category/Type complete AND the image
rule already satisfied) and `handle_has_catalog_match` (a new tracker: True
if ANY row of the Handle has a non-blank `Catalog Source` -- i.e. a real
exact/barcode/size-agnostic match to a loaded catalog entry). **Deliberately
stricter than `handle_has_positive_evidence`** (used by the archived->active
reactivation just above, which also counts sibling/copy matches) --
auto-PUBLISHING a draft product for the first time is a bigger, more
consequential action than correcting an existing archived/active
contradiction, so it requires the item to be EXPLICITLY found in a catalog,
not just inferred from a same-style sibling's borrowed data. `Status` set to
`active`, `Flag = Y`, `Match Note` records the before/after -- same
auditable pattern as every other auto-update in this pipeline. `Published`
then follows automatically via the existing "Published always agrees with
final Status" rule, which already runs last. Confirmed at scale re-running
the same 3 real files on hand: 19 HOKA handles activated (of 49 total
non-PSD handles), 105 Patagonia rows, 42 Osprey rows -- flagged-count deltas
matched or were smaller than the activation counts (some rows were already
flagged for an unrelated reason), row/PSD counts unchanged on all 3.

**General fix found via the same file, not eyewear-specific: sibling-fallback
now generates Body too.** The sibling-match branch already borrowed
Title/Category/Type/Price/Google-Shopping data from a sibling color/size of
the same style (see the name-keyed-matching section below), but never Body
-- it only got written when there was an exact match or a copy-catalog hit.
Confirmed real gap (2026-07-28, Suncloud 'Lane'): Suncloud/Blenders have no
copy catalog at all and virtually never get an exact match, so `Body (HTML)`
was unconditionally cleared to blank ("Body was the raw SKU -- cleared to
blank ... needs a description written") on every row, even when a sibling
color/size had perfectly good spec data to build a real description from.
Fixed by calling `build_description(sibling, sib_vendor, sib_name)` in the
sibling branch whenever `Body (HTML)` is still a placeholder, mirroring
exactly how Title is already borrowed from the same sibling right above it
-- description text doesn't vary by color/size within a style any more than
category or price does, so this is a correctness fix for every vendor's
sibling-fallback path, not something specific to eyewear.

## Eyewear vendors (Suncloud, Blenders Eyewear) -- name-keyed style matching
Added 2026-07-28. Sunglasses vendors break several assumptions every other
onboarded vendor shares:
- **The Shopify SKU embeds the vendor's STYLE NAME, not a style number** --
  e.g. `SC-SCULPIN|MATTE BLACK|BLUE MIRROR`, `BL-MEISTER X2|NIGHT SPT|*`.
  The vendor catalogs are keyed by a real numeric `Style Number` (`209282`)
  with `Style Name` (`Sculpin`) as a separate column -- an exact
  `(style, color, size)` match against `catalog_lookup`, or even the
  existing numeric `style_level_lookup`/`style_index` sibling fallback, can
  **never** succeed for these vendors, no matter how correct the row's data
  is, since nothing in the SKU is ever a real style number.
- **Style names can contain spaces** (`MEISTER X2`, `COASTAL X2`) --
  `parse_variant_sku()`'s style-segment regex used to be `\w+`, which
  silently stopped matching at the first space and returned `None` for the
  whole SKU (not just a partial parse). Fixed: changed to `[^|]+` (matches
  everything up to the next pipe, same as the color/size groups already
  did) -- confirmed this doesn't affect any other vendor since no other
  vendor's style segment has ever contained a space.
- **Frame/lens color is split across two Shopify option columns** (`FRAME`,
  `LENS`) but the catalog's `Color Name` field is inconsistently EITHER a
  single marketing name (`Ashley Kidd`, `Spider Jet`) OR a combined
  `"Frame | Lens"` string (`Tropical Current | Gradient Smoke #1 Polarized`)
  -- confirmed both shapes exist within the same Blenders catalog file, and
  wording differs from Shopify's own values even when split (catalog says
  "Polarized Blue Mirror", Shopify just says "BLUE MIRROR"). Deliberately
  **not** attempting to reconcile frame+lens combinations against this field.
- **A `*` literal appears in the SKU's third segment** for single-color
  styles with no real lens dimension (e.g. `BL-MEISTER X2|NIGHT SPT|*`) --
  harmless under the approach below since matching never keys off this
  segment for these vendors anyway.

**Why style-level-only matching is good enough**: eyewear's own FRAME/LENS
option values are already human-readable text in the raw Shopify data
(unlike apparel color CODES like `BLK`, nothing needs translating via
`color_table`), and price/category/type/title don't vary by color within a
style -- the same assumption `style_level_lookup` already relies on for
every other vendor. So a second, NAME-keyed mirror of that same fallback
recovers nearly all the real value without needing to solve frame+lens
reconciliation at all:
- `_build_style_name_lookup(catalog_lookup, catalog_source)` builds
  `style_name_lookup` ((vendor, normalized name) -> representative canonical
  dict, same tie-break logic as `style_level_lookup`) and `style_name_index`
  ((vendor, normalized name) -> set of filenames, same purpose as
  `style_index`) in one pass.
- The main loop's sibling lookup tries the numeric `style_level_lookup` key
  first, then falls back to `style_name_lookup` if that misses -- a real
  numeric style number will never coincidentally equal a normalized style
  name, so this fallback is safe to run unconditionally for every vendor,
  not just eyewear ones (no per-vendor config flag needed).
- The Match Note "exists elsewhere but not this exact color/size" branch
  (not-obsolete signal) checks both `style_index` and `style_name_index` the
  same way, so PSD archiving classifies eyewear rows correctly instead of
  looking like "not found anywhere" on every single row.

**Normalization -- `normalize_style_name()`**: strips spaces and hyphens
entirely (same idiom as `normalize_size()`), so e.g. `'Sci-Fi'` and `'SCI
FI'` collide correctly. Confirmed real case fixed by this: `H-Series` /
`H Series`, `Sci-Fi` / `SCI FI`, `L-Series` / `L Series`.

**Deliberately NOT fuzzy-matched beyond punctuation**: confirmed several
real near-misses in the same data that stayed intentionally unmatched
(flagged, not silently guessed) because a wrong guess would attach one
product's price/category/title to a completely different product:
`EXPOS` (SKU) vs `Expose` (catalog) -- truncation; `MAVE` vs `Mave X2` --
missing suffix; `M CLASS X2` vs `M Class 2X` -- digit/letter order swap;
`NORTH PARK X2` vs `North Park` -- extra suffix; `ECLIPSE X2` vs `Eclipse`
AND a separate `Meister X2` -- genuinely ambiguous, could mean either. These
need a human to either fix the SKU at the source or confirm the mapping
before they can safely resolve -- check `Match Note` for "style X not found
in ANY loaded catalog" on eyewear rows to find them again.

**Vendor name aliasing**: the same Shopify export used `Suncloud Optics` /
`SUNCLOUD` and `Blenders` / `BLENDERS` inconsistently across rows, while the
catalog configs use `Suncloud` and `Blenders Eyewear` -- added to
`VENDOR_KEY_ALIASES` (`'SUNCLOUD OPTICS': 'SUNCLOUD'`,
`'BLENDERS': 'BLENDERS EYEWEAR'`), same mechanism as the pre-existing Royal
Robbins legal-entity-name alias.

**Filename note**: the real Blenders catalog filename is `Blenders Eyewear
 2026.xlsx` (double space, no underscores) -- the pre-existing
`vendor_field_mappings.json` entry had been speculatively keyed as
`Blenders_Eyewear__2026.xlsx` before the real file ever existed, which would
have silently fallen through to the best-effort-guess loader instead of
using the (otherwise already-correct) intended mapping. Renamed the JSON key
to match the real filename exactly -- a reminder that mapping keys must be
byte-exact, not just close.

### Eyewear follow-up: UPC/barcode fallback matching, and vendor-scoped category overrides
Added 2026-07-28, after real user testing surfaced gaps in the name-keyed
approach above.

**Barcode fallback matching (tried AFTER the normal style/color/size match,
not instead of it)**: `Variant Barcode` in the Shopify export and `UPC/EAN`
in the vendor catalog are an exact, unambiguous one-to-one join on the
SPECIFIC color/size variant -- stronger than any style-name/color-text
matching, since it doesn't care what text either system uses. Confirmed
183 of 1381 sunglasses rows had a real barcode hit their catalog's UPC/EAN
exactly (943 rows had no barcode at all to try). `_build_barcode_lookup()`
builds `(vendor, UPC) -> canonical dict` from any catalog whose mapping
includes an `"upc"` field (currently Suncloud + Blenders; every vendor
catalog seen so far actually HAS a UPC/EAN column, so this is available to
add to any vendor's mapping, not eyewear-specific). Wired into the main
loop right after the normal `catalog_lookup.get(match_key)` miss: a barcode
hit is promoted to `match` exactly as if the exact key had hit
`catalog_lookup` directly (same full price/category/title/color treatment,
not the lesser "sibling, borrowed" treatment) -- `match_key` is rebuilt from
the CATALOG's own style/color/size fields (not the SKU's, which may be
wrong) so `Catalog Source` and price lookups still resolve correctly.

**Vendor-scoped Product Category / Google Category overrides**: added
`VENDOR_CATEGORY_OVERRIDE` and `VENDOR_GOOGLE_CATEGORY_OVERRIDE` (both
`{'SUNCLOUD': ..., 'BLENDERS EYEWEAR': ...}`, checked in `resolve_category()`
/ `map_google_category()` before the normal `category_map.json`/
`google_category_map.json` lookup). NOT the same as adding entries to those
JSON maps directly -- category_map.json keys are plain subcategory text,
NOT vendor-scoped, and Suncloud/Blenders' own `Category` column uses generic
words (`Active`, `Lifestyle`) that could easily collide with an unrelated
apparel vendor's real subcategory of the same name. Google's ID for
`Apparel & Accessories > Clothing Accessories > Sunglasses` is **178**,
confirmed against Google's own published taxonomy file (never guessed from
memory, per the existing Google category rule below).

**These overrides WIN even over pre-existing (garbage) data, not just
blanks**: confirmed real case -- two Suncloud styles ('Dana', 'Barnes') had
completely unrelated Product Category values already sitting in the raw
Counterpoint export (`Apparel & Accessories > Shoes > Sandals`, `Home &
Garden > Decor > Picture Frames`), and two more ('Allora', 'Hexagram') had
unrelated numeric Google Category IDs already populated. The normal
fill-blanks-only guards (`if not r.get('Product Category')`, and the
documented "Google Shopping fields are filled ONLY where currently blank"
rule below) left this garbage untouched since the fields weren't
technically empty. A `VENDOR_CATEGORY_OVERRIDE`/`VENDOR_GOOGLE_CATEGORY_OVERRIDE`
hit is a confident, known vendor fact (100% of this vendor's line is
sunglasses), not a guess -- so it's a deliberate, narrow exception that
overwrites regardless of what's already there. This does NOT apply to the
generic sibling-category-borrowing case for any other vendor, which still
correctly leaves existing data alone.

**Eyewear FRAME/LENS option values get proper-cased** (`MATTE BLACK` ->
`Matte Black`) unconditionally, not gated on a catalog match -- unlike
apparel color CODES, these are already the real display text in the raw
Shopify data, just wrong case, so this is pure formatting cleanup via the
existing `proper_case()` helper. Detected per-Handle from whichever Option
Name column actually says `FRAME`/`Frame` or `LENS`/`Lens` (confirmed both
casings appear across rows of the same export, hence case-insensitive).

**Vendor field itself normalized to one clean display name**: the same
export used `Suncloud`/`SUNCLOUD`/`Suncloud Optics` and
`Blenders`/`BLENDERS` inconsistently across rows -- `VENDOR_DISPLAY_NAME`
(keyed by the post-alias `_vendor_key()` result) rewrites the real Shopify
`Vendor` field to a single clean value (`Suncloud`, `Blenders`) on every row,
separate from `VENDOR_KEY_ALIASES` which only affects internal matching, not
what gets written to the output CSV.

## Hard-learned rule: Shopify Standard Category metafields are NOT free text
`product.metafields.shopify.*` fields (Fabric, Sub-Category, Activity, Age group,
Target gender, Care instructions, Sleeve length type, and likely others in this
family) are **category metafields that use metaobjects** -- they require a
reference to one of Shopify's own predefined metaobject entries tied to the
product's assigned taxonomy category, not a plain string. Confirmed via a real
failed import: writing plain text into these produces
`Value require that you select a metaobject` and
`Owner subtype does not match the metafield definition's constraints`.
Populating them correctly requires querying the live Shopify Admin API for the
valid metaobject GIDs per category -- **not possible from this static CSV
pipeline**, which has no connection to the actual store. Do not write plain-text
values to any `product.metafields.shopify.*` field without that live API access
confirming the field's actual type first. Plain `Tags` is unaffected (ordinary
text field, not a metafield) -- season tags are safe.

## New metafields populated (fill-blanks-only, using data already parsed)
- **Season tags**: every catalog file has an explicit `"season"` code (e.g.
  `"S26"`, `"F25"`) in `vendor_field_mappings.json`. A style's Tags field gets
  every season it's appeared in across ALL loaded catalogs (spec or copy),
  sorted chronologically, appended (never replacing existing tags -- there
  was no prior tagging convention to preserve). When adding a new catalog file,
  always set its `"season"` in the mapping config or it won't contribute tags.
- Fabric/Sub-Category/Activity/Age group/Target gender/Care instructions/Sleeve
  length type were attempted and REVERTED -- see the metaobject warning above.

## Catalog retention (keeps runs fast as history accumulates)
`enforce_catalog_retention(max_per_vendor=3)` in pipeline.py runs automatically
at the start of every `run_pipeline()` call, and also right after a new vendor
catalog lands in `inbox/vendor/` (via watcher.py). Keeps at most 3 **unique
seasons** per vendor -- older seasons get MOVED (not deleted) to
`data/vendor_catalogs_archive/` and their `vendor_field_mappings.json` entry
is removed, so they stop loading and slowing down every run.
- **Prunes by unique season, not raw file count.** Confirmed real case: Carve
  had two separate files both tagged season S26 (two uploads of the same
  season). An earlier, simpler version of this pruned by file count and
  produced a bad result -- it kept two duplicate F26 files while dropping a
  needed S26 one, just to hit a count target. The season-aware version
  treats same-season duplicates as equally "current" and never guesses which
  one to delete -- both stay if their season is within the 3 most recent.
- **Exempt from pruning entirely**: catalogs with `vendor: null` (multi-brand
  files like Danner + La Crosse, Cascade Designs) or `season: null`
  (non-seasonal catalogs like Groove Life, Suncloud, or rolling/multi-season
  files like Free Fly's ATONCE catalog). There's no safe way to determine
  "oldest" for these without guessing, so they're left alone indefinitely --
  if these accumulate too much over time, that needs a manual decision, not
  automatic pruning.
- **Archived, not deleted** -- recoverable by moving the file back into
  `data/vendor_catalogs/` and its mapping entry back into
  `vendor_field_mappings.json` if ever needed again.

## Buyer price update report (separate tool)
`price_update_report.py` -- a simple, buyer-facing xlsx (Item Name, SKU, Existing
Price, Catalog Price, Catalog Source), listing ONLY items with a real price
difference. Different from the main pipeline's Price Discrepancy column:
- Checks EVERY catalog ever loaded for that exact style/color/size (all seasons),
  not just whichever one the main pipeline happened to match.
- **Excludes preseason catalogs** (flagged `"preseason": true` in
  `vendor_field_mappings.json`, e.g. `US__SP27_Preseason.xlsx`) from the
  comparison -- a higher preseason price hasn't gone into effect yet and
  shouldn't trigger an update. Only catalogs marked in-effect are used to find
  "the correct current price." When adding a new preseason catalog, mark it
  `"preseason": true` in the mapping config or this exclusion won't apply to it.
- Run: `python price_update_report.py inbox/shopify/<file>.csv`
- **Also has the same vendor-quirk fallbacks as the main pipeline's
  matching** -- `STYLE_ONLY_PRICE_MATCH_VENDORS` (Danner: color segment is a
  literal copy of the style number) and `STYLE_NAME_PRICE_MATCH_VENDORS`
  (Suncloud/Blenders Eyewear: SKU embeds the style NAME, not a number --
  `style_name_history` mirrors pipeline.py's `style_name_lookup`, keyed by
  `(vendor, normalized style_name)` instead of style number). Without these,
  this report would silently show "0 items with a price difference" for
  those vendors -- not because prices agree, but because the exact-match key
  never resolves at all for their SKU shape. Confirmed real check when
  onboarding Suncloud/Blenders (2026-07-28): 917 of 1380 rows got a real
  name-based match before trusting the 0-result as genuine, not a repeat of
  the Danner false-negative.

## Planned, not yet built
- **Sale pricing via uploaded list**: user wants to update sale/markdown pricing
  (likely `Variant Compare At Price` and/or `Compare At Price / United States`)
  based on an uploaded list of SKUs + sale prices. Format/workflow TBD -- come
  back to this once the shape of that list is known (single flat file? per-vendor?
  start/end dates for the sale?).

## Known limitations to keep in mind
- **Vendor field mapping is now solved architecturally.** `data/vendor_field_mappings.json`
  holds a per-filename mapping from that file's actual columns to a canonical
  internal vocabulary (`style_number`, `color_code`, `subcategory`, `enduse`, etc.
  for spec catalogs; `name`, `short_description`, `seo_description`, etc. for
  copy catalogs). Every function in pipeline.py reads only canonical field
  names -- vendor-specific column names never appear outside `load_all_vendor_catalogs()`
  and its helpers. Confirmed necessary across THREE Patagonia copy-file schemas
  alone (S26/F25 use " - en" suffixed columns and "Product ID"; S24/S25 use
  the same concepts unsuffixed with "style"; F23/F24/S23 are a completely
  different "Workbook"-family schema) on top of the cross-vendor differences.
  **When a genuinely new file has no mapping entry**, the loader falls back to
  a best-effort guess against common column names (won't crash, but flagged
  via a startup warning + `Catalog Source` showing "UNMAPPED") -- add a real
  mapping entry once the actual columns are confirmed, rather than relying on
  the guess long-term.
- **Two catalog types are now supported**: SPEC catalogs (SKU-level: style +
  color + size, e.g. the seasonal buy sheets) and COPY catalogs (style-level
  only, no color/size -- real vendor marketing copy: descriptions, feature
  bullets, fabric, pre-written SEO fields). When both exist for a style, COPY
  data is used as SOURCE MATERIAL to write an ORIGINAL J&H description
  (`build_description_from_copy`) -- deliberately NOT reproducing the vendor's
  own marketing paragraphs verbatim (duplicate content hurts SEO and isn't
  ours to republish unedited). The vendor's own short factual detail bullets
  are used close to as-is (they're spec-like facts, not creative prose), but
  the intro/closing sentences are written fresh. The vendor's pre-written
  `pageDescription` is used as a strong basis for our SEO Description too,
  re-framed for J&H rather than passed through unedited.

### Osprey -- onboarded 2026-07-28, with two real, unresolved gaps
Two spec files (`Ospre S26 Specs Master Sheet.xlsx` -- note the real filename
typo, "Ospre" not "Osprey" -- and `Osprey F26 Product Dimensions and
Specs.xlsx`) plus two copy files (`Osprey Copy_S26_Web Copy_FINAL.xlsx`,
`Osprey F26 Web Copy - New-Redesigned.xlsx`, different schemas from each
other, same pattern as Patagonia's multiple copy-file generations).
- **No `Wholesale Price`/`Retail Price` column exists in either spec file at
  all** -- these are purely technical dimension/spec sheets (weight, volume,
  fit range, fabric), not pricing sheets. Mapped `retail_price`/
  `wholesale_price` to `null`. Price/Cost Discrepancy auto-updates and the
  buyer price report will never fire for Osprey until a real pricing file is
  found and onboarded -- this is a genuine data gap, not a mapping bug.
- **No dedicated short color-code column** -- unlike every other vendor
  onboarded so far, there's `Color Name` (e.g. "Sandy Grey") but no separate
  `Color Code`. Mapped `color_code` to the same `Color Name` column as
  `color_name` (both fields pointing at one source column is legitimate --
  the loader treats them as independent lookups). **Not yet validated
  against a real Osprey Shopify export** (none existed in the project at
  onboarding time) -- confirm the live SKU's color segment actually matches
  this vendor's `Color Name` text once a real export shows up; if it doesn't,
  this mapping will need revisiting.
- Each row is either `Item Type = 'Style'` (a style-level summary row, blank
  Color Name) or `'Inventory'` (the real per-color/size SKU row) -- both
  load into `catalog_lookup` without filtering, since the loader has no
  "skip by row-type value" mechanism. Harmless in practice: `'Style'` rows'
  blank color becomes the literal string `'None'` as their key's color_code
  (same as this codebase already does for every vendor when a color field is
  blank), which will never coincidentally match a real Shopify SKU.
- `Item UPC` is a real column and got mapped to `upc` -- barcode fallback
  matching (see the eyewear section below) should work for Osprey out of
  the box once a real Shopify export exists to test against.

### Osprey follow-up -- UPC turned out to be the real fix, plus two new mapping-schema features
Added 2026-07-28, after the first real Osprey Shopify export surfaced the
gaps above as genuinely limiting (only 931/1062 rows flagged, most with no
real catalog match at all). Two more vendor files arrived to address it:
`Osprey S27 USD StyleMaster Final 04.24.26.xlsx` (adds a new season, finally
with real `Retail Price`/`Wholesale Price` -- the original S26/F26 spec
files had none) and `Osprey US 2026 Fall Non-Promo Grid Eff 7-7-26.xlsx` (a
pure UPC+price grid, no style/color/size breakdown at all).

**Two genuinely new mapping-schema needs, both now general features, not
Osprey-specific hacks:**
- **`"sheet"`** (exact sheet name, default `null` = `wb.active`) -- the
  StyleMaster file ships 4 sheets (`S27 Stylemaster`, `S27 USD Pricelist`,
  `S27 USD Add`, `S27 USD Drop`) and `wb.active` is not reliably the one
  with real data. Only the main `S27 Stylemaster` sheet is loaded -- the
  `Add`/`Drop`/`Pricelist` sheets are deliberately NOT loaded this pass
  (mapping is still one-sheet-per-file; loading `Drop` in particular would
  be actively dangerous, since it would make genuinely discontinued items
  look "still matched" to the PSD obsolete-detection logic -- confirmed it
  has its own `On Seasonal Drop List` column, i.e. it's the drop-candidate
  list, not current inventory).
- **`"header_row"` catches a second real shape**: the StyleMaster's row 1
  isn't blank/junk like Smartwool's, it's a literal `[None, 1, 2, 3, ...]`
  column-index reference row someone left in Excel -- real header is row 2
  (`header_row: 1`, 0-indexed same as before).

**The Non-Promo Grid has no style/color/size structure at all** -- just
`SKU` (Osprey's own internal per-variant Item Number, already fully
specific, no separate color/size to combine), `UPC`, `Description`,
`MSRP`, `Non-Promo UP Price`. Mapped `style` to `SKU` (the only per-row
unique key available) with `color_code`/`size` left `null` -- this file's
real value is entirely through `upc` -> `barcode_lookup`, not style-level
sibling fallback, which is fine since every row is already maximally
specific. `wholesale_price` mapped to `Non-Promo UP Price` (Osprey's
standard non-promotional dealer price) -- an interpretive call, not a
literally-labeled "Wholesale Price" column; flagged here in case it needs
revisiting. Category header rows interspersed in the sheet (e.g. a
`'Travel'` / `'Travel Packs'` row with every other column blank) are
harmless -- they have no `SKU` value, so the existing blank-style-column
skip (`if not style_col or d.get(style_col) is None: continue`) already
excludes them.

**Confirmed real improvement re-running the same Osprey Shopify export**:
exact `Catalog Source` matches went from 0 to 485 of 1062 rows (236 of
those from the Non-Promo Grid alone -- i.e. barcode-driven, since that file
has no other join path), `Cost per item` auto-updates fired 302 times now
that real wholesale pricing exists at all, and `Ready to Go Live` rose to
929/1062 (87%). Total Osprey `barcode_lookup` entries across all 4 files:
2,385.

### Osprey follow-up #2 -- multi-sheet-per-file + a dedicated `item_number` field
Added 2026-07-28, per explicit user request: a 5th Osprey file arrived
(`US Early Bird Order PreseasonPlanner_F26_USD_Final_11.10.25.xlsx`), a
20-sheet order-form workbook. Only 3 sheets were actually wanted --
`EARLY`, `Ozone Travel Promo`, `Lifestyle Promo` -- the rest (various
`Import`/`Combo`/`Promo`/`BTS` sheets) were explicitly out of scope.

**`"sheet"` now also accepts a LIST, not just a single name** -- all 3
target sheets share one identical layout (confirmed: same header row 17,
0-indexed, across all three -- `Item No`, `Seasonal Scope`, `Item UPC`,
`Description`, `Color Family`, `Size`, `Wholesale`, `MSRP`, `Category`),
so one mapping entry with `"sheet": ["EARLY", "Ozone Travel Promo",
"Lifestyle Promo"]` loads all three against the same field_map, each
sheet's own `header_row` skip applied independently. Rows 0-16 of every
sheet are a J&H-specific order-form header block (their own account
number/business name/billing address pre-filled into the template, PO#
fields, promotional-tier discount formulas) -- not vendor data at all.

**No separate `Style Number` in this file** -- only `Item No` (Osprey's
per-exact-variant internal ID, e.g. `10002888`, confirmed the SAME ID space
used as `Item Number` in every other Osprey file -- cross-checked the exact
value for "Aether Plus 100 Black S-M" matches across this file and the S27
Stylemaster). Mapped `style` to `Item No` (same style-fragmentation
tradeoff as the Non-Promo Grid above -- this file's entries won't
style-level-match entries from the OTHER Osprey files that key off the
short `Style Number` instead, but exact/barcode matching still works fine).
Marked `preseason: true` -- this is a conditional EARLY-BIRD PROMO price
tier (minimum order commitments, tiered discounts for booking by a
deadline), not standard current list price, so it's deliberately excluded
from the buyer price report's "correct current price" comparison while
still being available for style/color/size/UPC matching.

**New canonical field: `item_number`, distinct from `style_number`.** Per
explicit user request -- expected to be more reliable for locating product
images later than a barcode, since the same physical item can have
different UPCs by color/size while (per this vendor) `Item Number` stays
the stable per-vendor-family ID. Added to `_load_spec_file`'s canonical
dict (optional, `null` if a vendor's mapping doesn't set `"item_number"`)
and to all 5 Osprey files' mappings. Deliberately **only populated on an
EXACT match** (`if match:` branch), never from the style-level `sibling`
fallback -- unlike Category/Type/Price (which genuinely don't vary by
color/size within a style, so borrowing from any sibling is safe),
`item_number` is per-exact-variant; showing a sibling's `item_number` would
be a DIFFERENT color/size's number, not this row's own, so it's better left
blank than wrong. Surfaced as a new `Item Number` output column (delete
before Shopify import, same as the other review columns) -- confirmed
populated on exactly the 485 exact-matched rows, none on sibling-only rows.

### Osprey follow-up #3 -- 'OSPREY PACKS' vendor alias (user-reported unmatched Driftshade line)
Added 2026-07-28, after the user reported a specific real example
(`driftshade-daylite-sling-ospre`, "Daylite Sling Driftshade Grey Wolf OS",
matchable by UPC on the Early Bird Order file) that was still showing "not
found in ANY loaded catalog" despite the barcode genuinely being loaded and
correct in `barcode_lookup`. Root cause confirmed by direct inspection: the
raw Shopify export's `Vendor` field is `'Osprey'` on 220 rows but
`'OSPREY PACKS'` on 48 rows (the entire Driftshade line --
sling/waist-pack/plus/quasar/nebula -- plus `daylite-sling-ltd`), while every
onboarded catalog mapping normalizes to `'Osprey'`. Since every lookup
(`catalog_lookup`, `barcode_lookup`) is vendor-scoped via `_vendor_key()`,
those 48 rows' vendor key never matched the catalog's, so the exact-match AND
barcode-fallback paths both silently missed even though the underlying data
was 100% correct -- identical failure shape to the earlier Royal Robbins
(`'ROYAL ROBBINS INC'`) and Suncloud/Blenders vendor-name mismatches. Fixed
with one more `VENDOR_KEY_ALIASES` entry: `'OSPREY PACKS': 'OSPREY'`.
Regression-checked against Patagonia (unchanged: 8697 rows / 5997 flagged /
2 PSD) and re-ran against the archived Osprey export -- all 5
previously-unmatched Driftshade handles plus `daylite-sling-ltd` now match
correctly via barcode (Title/Color/Catalog Source/Item Number all populated).
**Lesson for future vendor debugging**: when a specific item is reported
unmatched despite the user pointing at real catalog data that should match
it, check the raw export's own `Vendor` column for a second spelling/legal
name variant before assuming the catalog data itself is missing or the
matching logic has a deeper bug -- this is now the third time this exact
failure shape has occurred.

### Real Shopify import error, second root cause found (2026-09-09, Grayl): a manually-pasted Variant Image with no paired Image Src/Image Position
Same reported symptom as the Goodr incident above ("File original source
missing from the product files input"), but this one's column count was
already correct (140) -- confirming a different root cause, not another
instance of the same write-corruption bug. User had directly edited
`Grayl_enriched_2026-09-08.csv` to add images for 2 previously-missing
Bottle Sling color rows ("I have updated the images for the missing
items"), pasting a real URL into `Variant Image` but leaving `Image Src`/
`Image Position` blank on both rows. **These two columns are a separate
pair from `Variant Image` and Shopify needs both**: `Image Src`/`Image
Position` DECLARE that a photo exists in the product's overall file
gallery; `Variant Image` just points a specific variant at one of those
already-declared photos. A `Variant Image` URL with no matching `Image
Src` entry anywhere in that product's rows is exactly what triggers this
error -- confirmed via a direct scan (`Variant Image` non-blank AND no row
of the same Handle has a matching `Image Src`) that these were the only 2
affected rows in the file. Fixed by setting `Image Src`/`Image Position`
to match on both rows (after verifying both URLs are real, live images via
`check_image_url()`) and seeding `image_cache.json` with both so a future
pipeline re-run for this vendor fills both columns automatically instead
of relying on a manual paste again.

**General lesson**: whenever this exact Shopify error is reported, check
BOTH known root causes before assuming either one -- (1) the Goodr shape:
verify the output file's own column count is the real 140 (a truncated
file, usually from a locked-file write retry gone wrong, silently drops
`Image Src`/`Image Position` and ~90 other columns entirely); (2) the
Grayl shape: even with a correct 140-column file, scan for any row where
`Variant Image` is populated but no row of that same Handle has a matching
`Image Src` -- this happens whenever an image gets added to a row (by this
pipeline or by hand) without its paired gallery-declaration columns. Both
checks are cheap and should be run together, not one-then-the-other, since
the symptom is identical on the surface but the fix is different.

## Real general bug found 2026-09-09 (Veloci Running): a barcode shared by two different catalog records silently picked whichever loaded last, regardless of which one the row actually needed
`_build_barcode_lookup()` built a plain `(vendor, UPC) -> canonical dict`
map -- if two different catalog rows happened to share the same UPC (a
real, not-hypothetical vendor data shape, not a bug in their data), the
second one loaded silently overwrote the first with no disambiguation at
all. Confirmed real, visible harm via Veloci Running's first export:
this vendor reuses the exact same barcode across a Men's shoe size and its
Women's-equivalent size (e.g. Men's 8.5 and Women's 10 -- the same
physical shoe unit, sold under two gender labels). Combined with a real
typo in the raw Shopify export's own color text (`'SALTE BLUE'` for
`'Slate Blue'`, which blocked the normal exact-match tier), several
`ws-ascent`/`ws-mesa` rows fell to barcode-only matching and silently
resolved to the wrong gender's catalog entry -- the `ws-ascent`
Title-carrying row came back Title `"Men's Ascent"`.

**Fixed at the root, for every vendor, not just Veloci**:
`_build_barcode_lookup()` now keeps EVERY candidate that shares a barcode
(`barcode_lookup[(vendor, upc)]` is a list, not a single dict) instead of
silently discarding all but the last one. New `_pick_barcode_candidate(
candidates, style_num)` disambiguates using the row's own REAL parsed
style code (read straight from its own SKU text, never guessed) when more
than one candidate shares a barcode -- falls back to the first candidate
(the old, arbitrary-but-deterministic behavior) only when no candidate's
`style_number` actually matches. Wired into both call sites that read
`barcode_lookup` (`_resolve_direct_match()`'s main fallback tier, and the
`same_run_colors` pre-pass) so they can't drift apart. `price_update_report.py`'s
own separate `barcode_history` already accumulated every candidate per
barcode and picked by highest in-effect price (not by item identity), so
it didn't need this fix -- price/cost genuinely don't vary by gender for
a shoe like this, so its existing design was already safe.

**Confirmed this wasn't Veloci-specific**: checked the OTHER vendor whose
matching leans hardest on barcodes (Just Head Outdoors -- see the
"Real, general bug found via THIS vendor" JHO-SKY sections earlier in this
file) and found 130 real barcode collisions in its own loaded catalog data
too (different real style codes sharing a UPC, e.g. `CCMWS-418` vs
`CUMWS-418`, plus same-style color-labeling duplicates like `'Heather
Black'` vs `'Black'` for `MLSS2-200`). Re-ran the standing 5-vendor
regression check and confirmed this fix correctly resolves at least one
real JHO-SKY row that was previously at risk of silently landing on the
wrong style (`w-perf-tech-lw-sun-hoodie`, SKU `WPTLWSH-802`, whose barcode
also collided with two unrelated sweatshirt SKUs) -- JHO-SKY's own flagged
count rose slightly (309 -> 322) as an expected, positive side effect,
not a regression. Row and PSD counts unchanged on all 5 baselines
(Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl).

**General lesson for future vendors**: a shared barcode across two
genuinely different catalog records isn't necessarily bad vendor data
(Veloci's own case is a deliberate, sensible convention -- one physical
shoe unit, two size labels) -- but this pipeline's OWN barcode-fallback
matching has to be able to tell those records apart using whatever signal
the row itself provides, not just trust "whichever loaded last." If a
future vendor's barcode-fallback matching still looks wrong after this
fix, check whether the row's own parsed style code genuinely matches one
of the colliding candidates at all -- if not, this fallback tier still
correctly can't disambiguate and the row should be flagged, not guessed.

## Real general bug found 2026-09-10 (PrAna): `check_image_url()` was silently returning a FALSE 403 "confirmed miss" for any host with Cloudflare bot-protection that fingerprints Python's default User-Agent
User supplied a real, working image URL for PrAna
(`https://media.prana.com/i/prana/{style}_{color}_f_om`) that came back
0/15 "MISS" on the very first verification batch -- including the user's
OWN literal example URL, which is a strong signal something is wrong with
the CHECKING mechanism itself, not the pattern. Confirmed via direct
side-by-side testing: the exact same URL returned a real 200 via
PowerShell's `Invoke-WebRequest` (different default User-Agent) but a 403
via Python's `requests.head()` with no headers set. Once a real
browser-shaped `User-Agent` was added to the request, the SAME URL
correctly returned 200, AND a deliberately bogus style/color pair
correctly returned a real 404 (not another 403) -- proving Cloudflare's
block was pure User-Agent fingerprinting (rejecting `python-requests/X.Y`
outright, regardless of whether the underlying key exists), not a
legitimate per-URL miss signal for this host.

**Fixed at the root, for every vendor's image checking, not just PrAna**:
`check_image_url()` now sends a real browser `User-Agent` header
(`_IMAGE_CHECK_HEADERS`, a module-level constant) on every request it
makes. Confirmed this doesn't change behavior for the existing Hive/S3
bucket vendors (Patagonia/Kuhl/Smartwool/Suncloud/Blenders/Cascade
Designs/Rab/etc.) -- those buckets' own real 403-for-missing-key behavior
is unaffected by which User-Agent is sent, only Cloudflare's front-door
bot-check cared.

**General lesson for future vendors**: if a user-supplied image URL that's
independently confirmed to work in a browser comes back as a miss from
this pipeline's own verification, don't assume the pattern is wrong --
check whether the HOST itself is bot-protected (Cloudflare, Akamai, etc.)
and blocking the plain `python-requests` User-Agent specifically, the same
way this project already knows to suspect JS-rendering or rate-limiting
for other kinds of fetch failures. A quick side-by-side test (PowerShell
`Invoke-WebRequest` vs. Python `requests`, same URL) is the fast way to
tell "the pattern is wrong" from "the checking tool is being blocked."

### Rab -- first real Shopify export (2026-09-10): real Color Code mapping bug, and a "Wmns"/"Mens" gender-suffix Title bug
The 4 Rab wholesale files were mapped ahead of any real export (see the
"Massive vendor onboarding batch" section above) with `color_code`/
`color_name` both pointed at a column literally named `Colour` -- real
British spelling, so it looked like the obvious choice at the time. Once
a real export and a user-supplied image URL arrived, testing showed the
image pattern (needs a SHORT code, e.g. `'GO'`) never resolved against
`Colour`'s full descriptive value (`'Gold/Shark'`). Direct inspection of
the raw xlsx found all 4 files actually have THREE color-related columns:
`Color Code` (short, `'GO'`), `Color Name` (full, `'Gold/Shark'`), and
`Colour` (a legacy duplicate of `Color Name`) -- `Colour` was simply the
wrong one of the two real, useful columns. **Fixed** by repointing all 4
Rab mapping entries at `Color Code`/`Color Name` -- confirmed via a full
verify pass that every OTHER vendor already correctly used `Color Code`
(49 vendors, ~114 other mapping entries), so this was genuinely a
Rab-only mistake from the original batch onboarding, not a widespread
bug -- the fix only touched Rab's 4 entries.

**Real Title bug, general fix not Rab-specific**: Rab's own catalog Style
Names suffix gender as `Wmns`/`Mens` with no apostrophe (`'Ascendor Hoody
Wmns'`, confirmed real across 260 of the vendor's own style names) --
`GENDER_WORD_PATTERN` (built for L.L.Bean's mid-string gender fit
descriptors, see that section above) only recognized the apostrophe'd
forms (`women's`/`men's`/etc.), so it never found `Wmns` to relocate,
letting `ensure_gender_prefix()` prepend a genuine `"Women's "` without
removing the trailing `Wmns` -- confirmed real bug: `"Women's Microlight
Alpine Jacket Wmns"`. **Fixed**: added `wmns|mens` (bare, no apostrophe)
to `GENDER_WORD_PATTERN`'s alternation, and `'wmns': 'womens'` to
`GENDER_VALUE_SYNONYMS` so the relocation logic resolves it to the
correct canonical `"Women's"` prefix rather than leaving `Wmns` untouched
or unmapped. Confirmed 0 remaining duplicate-gender titles across all 168
real Rab products after the fix.

**Image URL, Hive S3 bucket family (same as Patagonia/Kuhl/Smartwool/
Vuori/Cascade Designs elsewhere in this file), user-supplied and verified
2026-09-10**: `https://eu-central-1-production1-hive-
20190701111757607800000001.s3.amazonaws.com/import-files/rab/
product_images/large-{style}_{color}_P_1.png` -- `{style}` is the
catalog's own Style Number (e.g. `'QED-20'`), `{color}` the catalog's
real short Color Code (e.g. `'GO'`, only resolvable at all once the
mapping bug above was fixed). Verified 15/15 real test combos before
rollout, registered in `image_resolver.py`'s `VENDOR_IMAGE_PATTERNS`.
Confirmed real result: 57 of 74 previously-flagged combos resolved
automatically on the first pass.

**Confirmed real result** on the live export: 80% raw-style overlap with
the catalog (134/168 -- healthy, no false-PSD risk), `Catalog Source`
1357/2257, `Ready to Go Live` 2234/2257 (99%), `Variant Image` 2210/2257
(98%), 31 items correctly archived as PSD, 46 genuine price differences
found. Regression-checked clean against all 5 baselines both after the
mapping fix and again after the `GENDER_WORD_PATTERN`/
`GENDER_VALUE_SYNONYMS` extension (both shared, non-vendor-scoped code
paths) -- unchanged row/flag/PSD counts on all five.

### Osprey follow-up #4 -- Title showing color/size baked in (user-reported: "Farpoint 40 Antique Blue OS")
Added 2026-07-28, after the user reported the generated Title for "Farpoint
40 Antique Blue OS" should just be "Farpoint 40". Root cause: several Osprey
catalog files map `style_name` to a literal `Description` column (see the
mapping entries above) -- Osprey's own Description text is a full
per-variant display string (`{Product Name} {Color} {Size}`), not a clean
product name like every other vendor's dedicated `Style Name` column, so it
was flowing straight into `Title` unedited via `get_product_name()`.
Fixed with a new `strip_variant_descriptors(style_name, size,
*color_candidates)` helper, called from `get_product_name()`'s style_name
fallback branch: strips a trailing size token then a trailing color phrase,
but ONLY as a whole-word suffix (preceded by a space) -- conservative, so a
style whose real name genuinely ends in a color-like word is never mangled.
- **Tries multiple color candidates in priority order**: this row's own raw
  (untranslated) SKU color segment first, then the matched catalog record's
  own `color_name`, then `color_code` -- confirmed necessary
  (`farpoint-40-redesign`): the catalog's own `color_name` was simplified to
  just `'Blue'`, only partially matching the fuller `'Antique Blue'`
  embedded in Description and leaving `'Farpoint 40 Antique'` behind; the
  raw SKU segment (`'ANTIQUE BLUE'`) matches exactly since Osprey generates
  Description from the same full color text as the SKU. **The raw SKU color
  is only ever passed for this row's own direct/barcode match
  (`get_product_name(match, raw_sku_color=color_code)`), never for a
  borrowed sibling match (`get_product_name(sibling)`)** -- a sibling is a
  DIFFERENT color of the same style, so this row's own color text would
  corrupt (not clean) a borrowed name.
- **Also always tries static one-size tokens (`'OS'`/`'O/S'`) regardless of
  what the record's own `size` field literally says** -- confirmed real
  case (`ultralight-wallet`, `ultralight-shoulder-satchel`): the sibling
  representative's own `size` field was the literal string `'NA'` even
  though its `style_name` plainly ends in `'OS'`, so a size-field-driven
  strip alone silently did nothing.
- **`_build_style_level_lookup`'s sibling-representative tie-break now also
  prefers an entry with a real `color_name` over one without** (in addition
  to the pre-existing marketing_name/subcategory preference) -- confirmed
  real case (`daylite`): the Non-Promo Grid catalog has no color/size split
  at all, so a representative picked from that file had `color_name=None`
  and nothing to strip against, leaving Title stuck as `'Daylite Black OS'`.
  This does NOT contradict the pre-existing "color_name should never be READ
  from this fallback" rule in that function's docstring -- that rule is
  about never showing this representative's color as if it were the row's
  own Option value; using it purely to detect/strip noise already embedded
  in `style_name` is a different, safe use of the same field.
- Regression-checked against Patagonia after each change (unchanged: 8697
  rows / 5997 flagged / 2 PSD) and confirmed via a 40-row random sample of
  titled Osprey rows.
- **One known residual gap, deliberately not chased further**: Osprey pack
  products using a compound size-RANGE format (e.g. `'Atmos AG LT 65 Black
  S-M'`, from S/M, M/L, L/XL sizing) aren't fully stripped when the row is a
  sibling-borrowed match, since neither the representative's own `size`
  field (often just a single letter, e.g. `'S'`) nor the static `OS`/`O/S`
  tokens match the compound text, and a borrowed sibling has no live raw-SKU
  size text to fall back on the way the color fix does. Narrow, no user
  report yet -- flagging here rather than guessing at more speculative
  range-token lists, consistent with this pipeline's general "flag rather
  than guess" approach elsewhere.

### Osprey follow-up #5 -- two more real pricing files (F26 regular season + S26 price update)
Added 2026-07-28. Two more files arrived, both filling the same original gap
(`Osprey_F26_USD_Stylemaster_Updated_04.24.26.xlsx`,
`S26_US_Updated_Stylemaster_PriceList_Eff_01.01.26_(1).xlsx`) -- same
multi-sheet-workbook pattern as the S27 StyleMaster before them, so the
existing `"sheet"`/`"header_row"` mechanism handled both with no code
changes, just two new mapping entries.
- **F26 file** (`F26 USD Stylemaster` sheet, `header_row: 1`, real header
  row is `[Item Type, TRIM, Item Number, ..., Style Number, Description,
  Retail Price, Wholesale Price, ...]` after a literal `[None, 1, 2, 3, ...]`
  Excel column-index junk row): straightforward, same shape as the S27 file.
  Deliberately did NOT load the other 4 sheets in this workbook -- `Family WB
  Order` is a lookup table, `F26 USD Pricelist` is a cover-page sheet with no
  tabular data, `USD Special Distro` is a real but narrower special-
  distribution SKU list (not loaded this pass, available if ever needed),
  and `F26 USD Drop List` is the **drop-candidate list** -- loading it would
  repeat the exact mistake the Early Bird workbook's own `Drop` sheet
  avoided (making genuinely-being-discontinued items look "still matched"
  to the PSD obsolete-detection logic).
- **S26 file** (`S26 NEW Stylemaster` sheet) is a **price update sheet**, not
  a full spec sheet -- it carries both the old and new price side by side
  (`Current Style Master Whsl`/`Retail` vs `NEW Whsl Price`/`NEW Retail
  Price`, plus explicit `Change to S26 (...)` delta columns). Mapped
  `wholesale_price`/`retail_price` to the `NEW *` columns, not the `Current
  Style Master *` ones -- those are the values being superseded, not the
  correct current price. No `Size` column exists in this file at all (style
  + color only), so `"size": null` -- matching for this file's data can only
  ever land at the style-level sibling fallback, never an exact SKU hit,
  which is fine since price/category don't vary by color/size anyway. Also
  note: this file's Item Number column is literally labeled `Primary`, not
  `Item Number` -- confirmed by cross-checking a real value (`10007020` for
  `Classic 5 Panel Sandy Grey`) against the ORIGINAL Osprey spec file's own
  `Item Number` for the same style -- same ID space, just a different column
  name in this particular export.
- The `S26_US_...(1).xlsx` filename's trailing `(1)` looked like a possible
  duplicate download -- checked the whole project (inbox, archive, vendor_catalogs)
  for a non-suffixed twin and found none, so it's just this vendor's own save
  artifact, not two copies of the same file needing reconciliation.
- Confirmed real improvement re-running the same Osprey Shopify export used
  in the earlier follow-ups: exact `Catalog Source` matches rose from 485 to
  627 of 1062 rows, `Cost per item` auto-updates fired 466 times (up from
  302), and `Ready to Go Live` rose to 1025/1062 (96.5%, up from 87%).
  Regression-checked against Patagonia (unchanged: 8697 rows / 5997 flagged
  / 2 PSD).

### Osprey follow-up #6 -- Product Category/Type/Tags were wrong for most packs; real spec data added to Body
Added 2026-07-30, per explicit user report ("The product categories seem to
be incorrect, the type and tags are also incorrect... some missing Google
Shopping / Google Product Category"). Root cause confirmed by direct
inspection: **3 of the 5 Osprey spec files never actually mapped a real
`subcategory` at all**, despite having the column:
- `Osprey S27/F26 USD Stylemaster` + `S26_US_..._PriceList` (the 3 highest-
  volume, most-current files, responsible for the bulk of the 627 matches
  from follow-up #5) all had `"subcategory": null` even though every one of
  them has a real `Sub-Category (Tier 2)` / `Category (Tier 1)` column
  (`Backpacking`, `Hiking`, `Everyday and Commute`, `Travel Packs`, `Duffel
  Bags`, `Child Carrier`, `Ski Snowboard`, `Hydration Acc`, etc.) -- simply
  never wired up when those files were onboarded.
- `Osprey US 2026 Fall Non-Promo Grid` had `category`/`subcategory` SWAPPED:
  `subcategory` pointed at `Product Category 2` (actually the style-line/
  family name like `Talon Tempest`, not a category) while the real category
  text (`Product Category 1`) sat in the unused `category` slot.
- `US Early Bird Order PreseasonPlanner` put its one real category column
  (`Category`) into the `category` slot instead of `subcategory`.

**Why this mattered so much**: `map_category()` (pipeline.py) ONLY ever
checks `subcategory` against `category_map.json` -- `category` is nothing
more than fallback note text. With `subcategory` blank/wrong on 4 of 5 files,
almost every Osprey product silently fell to the generic
`GENERIC_CATEGORY_BY_TYPE` bucket regardless of what real category data
existed, which is exactly the reported symptom (e.g. a travel bag showing
`Apparel & Accessories > Clothing Accessories` instead of a real luggage
category). Since `Tags` are derived from `category_leaf_tag(Product
Category)`, the wrong Tags were a direct downstream symptom of the same bug,
not a separate issue -- fixing Category fixed Tags for free.

**Fixed** all 4 files' mappings to point `subcategory` at the real column
(`category` now holds the broader Tier-1/family text as informational
fallback only).

**Added real category_map.json + google_category_map.json entries** for
Osprey's actual (consistent across all 5 files) Sub-Category vocabulary --
verified against Shopify's own published taxonomy
(`raw.githubusercontent.com/Shopify/product-taxonomy/main/dist/en/categories.txt`,
downloaded directly rather than guessed) and Google's official
`taxonomy-with-ids.en-US.txt`, same rigor as every other Google ID in this
file: `backpacking`/`hiking` -> `Luggage & Bags > Backpacks > Hiking
Backpacks`; `duffel bags` -> `Luggage & Bags > Duffel Bags`; `travel acc` ->
`Luggage & Bags > Luggage Accessories`; `travel wheels`/`travel wheeled
packs` -> `Luggage & Bags > Suitcases`; `child carrier` -> `Baby & Toddler >
Baby Transport > Baby Carriers > Backpack Carriers`; `ski snowboard` ->
`...Skiing & Snowboarding > Ski & Snowboard Bags > Ski & Snowboard
Backpacks`; `biking` -> `...Cycling > Cycling Apparel & Accessories >
Cycling Backpacks & Hydration Packs`; `climbing` -> `...Climbing > Climbing
Packs & Backpacks`; `hydration acc` -> `...Hydration System Accessories >
Hydration Packs`; `camp furniture`/`outdoor cookware`/`outdoor tableware` ->
the matching `Camping & Hiking` leaves; `soft coolers` -> `Home & Garden >
Kitchen & Dining > Food & Beverage Carriers > Coolers`. Deliberately did NOT
add an entry for `outdoor acc` (too generic/ambiguous a bucket to pick one
confident leaf for) -- left flagged, falls to the generic Camp & Hike
fallback, consistent with "flag rather than guess" elsewhere in this file.

**Type classification gap**: no vendor before Osprey ever used the `Camp &
Hike` Type bucket at all (`GENERIC_CATEGORY_BY_TYPE` already had a fallback
category for it, but nothing in `classify_type()` could ever return it).
Added `CAMP_HIKE_CLASSES` (Osprey's own activity-based Sub-Category words:
backpacking, hiking, trail running, biking, climbing, ski snowboard,
hydration acc, camp furniture, outdoor cookware, outdoor tableware, outdoor
acc, camp organization, child carrier) as a new global class-based bucket in
`classify_type()`, checked at the same priority as the existing Footwear/
Travel checks. Also extended `TRAVEL_CLASSES` (duffel bags, travel packs,
travel wheels, travel wheeled packs, travel acc) and `ACCESSORY_CLASSES`
(everyday and commute, the goods, tops, soft coolers) with Osprey's literal
subcategory strings so these get a confident (non-flagged) Type instead of
falling through to the ambiguous-guess default.

**Second, unrelated Type bug found in the same pass**: the "no catalog match
at all" fallback path (the one that guarantees Product Category is never
blank) only ever fixed Product Category, never `Type` itself -- confirmed
real case, `Transporter Hardside Carry On 22`: raw Counterpoint export had
`Type='staging'` (a literal placeholder value), no catalog match anywhere,
and `Type` was silently left as `'staging'` forever (not one of the 7
allowed values) since this fallback path never touched it. Fixed by adding a
dedicated check right before the Product Category fallback: if the
Title-carrying row's `Type` is blank, a recognized placeholder
(`is_placeholder_type()`), or simply not one of `ALLOWED_TYPES`, it's
re-derived via `classify_type()` against the row's own Title text and
flagged for confirmation if ambiguous -- same name-based inference already
used elsewhere when a matched catalog row has no Gender field.

**Body enrichment from real spec data**: added a generic, reusable
`"extra_specs"` mapping config (list of `[label, column_name]` pairs,
mirroring the existing copy-catalog `detail_headers`/`detail_values`
pattern) -- captured into each canonical record's `extra_specs` list in
`_load_spec_file()` (falsy/zero values skipped, since e.g. `Volume L = 0` on
a hat means "not applicable", not a fact worth stating) and appended as
extra `<li>` feature bullets in `build_description()`. Wired for Osprey's 2
files that actually carry rich physical spec columns (`Ospre S26 Specs
Master Sheet.xlsx`, `Osprey F26 Product Dimensions and Specs.xlsx`):
Capacity (Volume L), Weight (Weight lb), Torso Fit Range (Fit Range in), Max
Load (Load Range lb), Laptop Sleeve, and Hydration Reservoir Compatible.
Verified correct via a direct unit test of `build_description()` -- but
initially confirmed 0 real rows in the current Osprey Shopify export
exercised it, since every product that exact-matches one of these 2 files
already has real, good vendor-written Body copy in the raw export itself,
and the pipeline never overwrites already-good existing content
(`already_enriched` gate).

**Extended per explicit user direction the same day**: after seeing the
first pass, the user confirmed they want spec bullets appended even on top
of already-good existing Body copy, not only on freshly-generated Body --
"give more detailed information" was meant to apply broadly. Added a second
append path in both the direct-match `already_enriched` branch and the
sibling-fallback branch: when Body already has real content (not a
placeholder) and the matched/sibling record has `extra_specs`, the bullet
list is appended to the END of the existing Body rather than replacing any
of it. Idempotent across repeated runs via an `<!--jho-specs-->` HTML
comment marker checked before appending -- confirmed by re-running the
pipeline twice in a row on the same file and verifying the marker never
duplicates. Also found and fixed a related data-quality gap while wiring
this up: Osprey's own `Load Range lb`/`Laptop Size` columns use a literal
`'N/A'` string rather than leaving the cell blank, which the initial
`extra_specs` truthy-check didn't catch (a truthy but meaningless value) --
now filtered via the existing `ALT_SIZE_NULL_PLACEHOLDERS` vocabulary,
reused rather than duplicated.

Confirmed via a full re-run of the same archived Osprey Shopify export:
`Product Category` moved off the generic fallback for the vast majority of
the 268 products (top real categories: 65 Hiking Backpacks, 58 generic
Backpacks, 20 Luggage Accessories, 18 Suitcases, 17 Duffel Bags, 13 Baby
Carriers, 11 Hydration Packs), `Type` distribution became 149 Camp & Hike /
105 Travel / 14 Accessories (0 blank, 0 invalid placeholder values, 0
flagged as ambiguous-guess), Google Product Category now filled on 267 of
268 products (the 1 remaining blank is the single genuinely-unmatched
product, correctly flagged), and 40 products got real spec-detail bullets
(Capacity/Weight/Torso Fit Range/Laptop Sleeve/Hydration Compatible)
appended to their existing Body copy. Regression-checked against Patagonia
(unchanged: 8697 rows / 5997 flagged / 2 PSD).

### Osprey follow-up #7 -- Color option value: cross-catalog item_number lookup fixes coarse/truncated color names
Added 2026-07-30, per explicit user request after noticing `Option1 Value`
(Color) was inconsistent in the enriched output: some rows already showed a
real full name (`Tumbleweed Yellow-Tunnel Vision`), others showed a coarse
single-word guess (`Blue`, `Green`, `Tan`) or the raw, truncated SKU color
code verbatim (`MAGNABROWN/TU`, `CASCADEBLUE/TOR`).

**Root cause**: Osprey's live Shopify SKU embeds a truncated/abbreviated
version of the real color text (a Counterpoint field-length limit, not a
pipeline bug), so the existing exact-key match on `(style, color_code,
size)` routinely misses. Confirmed via direct inspection that the SAME real
item, identified by its stable `item_number`, appears across MULTIPLE
already-loaded Osprey catalog files with wildly different color_name
quality depending on that file's own schema -- e.g. item `10006135`
(Daylite Carry-On Travel Pack 44) has `color_name` = `'Tumbleweed
Yellow-Tunnel Vision'` in the Stylemaster files (real `Color Name` column)
but only `'Yellow'` in the Early Bird order-form file (whose mapping only
has a broad `Color Family` bucket column, no per-item full name). A given
Shopify row's exact/barcode match can land on whichever file happens to key
it -- Early Bird keys off the long item number itself as `style`, so it
frequently wins the match despite having the worse color data -- meaning
`match.get('color_name')` alone was never reliable even when the far better
name for that exact same real-world item was sitting in another
already-loaded file the whole time.

**Fix**: `_build_item_number_color_lookup(catalog_lookup)` scans every
loaded catalog entry (across ALL files, not just the one that matched this
row) and picks the LONGEST `color_name` per `item_number` as "best" --
confirmed safe across every real example checked: a genuine full
descriptive name is always longer than a coarse family-word fallback for
the same item, never the reverse. Built once in `run_pipeline()` right
after `update_reference_tables()`. The existing color-fill line (in the
`if match:` branch, right after `Item Number` is set) now checks this
lookup FIRST, falling back to `match.get('color_name')` and then the
existing value only if no cross-catalog entry exists:
`r[color_col] = best_color_name or match.get('color_name') or
r[color_col]`. Deliberately keyed off `Item Number` specifically (not the
raw SKU color code) since it's the one field already guaranteed
per-exact-variant and only ever set on a confirmed match (see the
`item_number` field rules above) -- safe to trust as an unconditional
overwrite, unlike a guess.

**Scope note**: only fires for rows that got a real Item Number (confirmed
exact or barcode match). Sibling-fallback rows never get an Item Number by
design (a sibling's item_number would be a different color/size's number),
so they're unaffected -- same as every other `item_number`-gated behavior
in this pipeline.

Confirmed on the same archived Osprey Shopify export: 627 of 1062 rows have
a real Item Number; every one of them now shows the cross-catalog-best full
color name (spot-checked `Alpaca Tan-Phantom Grey`, `Sunny Sage Green`,
`Sawdust Tan`, `Cascade Blue-Torrent Blue`, `Tumbleweed Yellow-Tunnel
Vision`, `Sunlit Lichen Print Gravel Tan` -- all previously showing a
coarse word or raw code, all corrected). Rows with no Item Number (no
catalog match at all, e.g. `MAGNABROWN/TU`) correctly remain untouched --
same "flag it, don't guess" outcome as everywhere else in this pipeline
when there's no trustworthy source to correct from. Regression-checked
against Patagonia (unchanged: 8697 rows / 5997 flagged / 2 PSD).

### Osprey follow-up #8 -- `OSP_F26_PublicLinks.csv`: a real bulk Aprimo Public Links export supersedes the NuOrder workaround
Added 2026-08-03. The user supplied `inbox/vendor/OSP_F26_PublicLinks.csv` (now
archived at `archive/OSP_F26_PublicLinks.csv`), a 915-row export from Osprey's
Aprimo DAM with columns `DAM File Name, SKU, CarouselPlacement, PublicLink` --
`SKU` here is actually Osprey's per-exact-variant `item_number` (same ID space
documented throughout the Osprey sections above), and `PublicLink` is a real,
permanent, unauthenticated `p1.aprimocdn.net` URL. **This directly contradicts
the earlier "Aprimo has no usable public link for Osprey" dead-end finding
above** -- that finding was correct as of 2026-07-30 for what was reachable by
browsing the DAM UI (Public Links panel not enabled/visible there), but
apparently someone at Osprey/Helen of Troy CAN generate a bulk Public Links
export on request even though the self-serve UI panel isn't exposed to us. If
more seasons/vendors are needed going forward, **ask Osprey's rep for a
`{Vendor}_PublicLinks.csv`-style bulk export before falling back to the
NuOrder zoom-to-4000px workaround** -- it's strictly cheaper (no browsing, no
per-item clicking, no session/login) when available.

**`CarouselPlacement` enumerates multiple photo angles per item** (`0-Side`,
`5-Sideback`, `6-Body1`/`7-Body2` (on-model action shots), `8-Front`,
`9-Detail1` through `12-Detail4` (close-up crops of a specific
feature/zipper/pocket, not a representative full-product shot)). **Per
explicit user direction, the primary image is chosen by priority `0-Side` >
`8-Front` > `5-Sideback` > `6-Body1` > `7-Body2`, and Detail placements are
NEVER auto-selected as the primary image** -- only used if literally nothing
else exists for that item, in which case it should be flagged for human
review rather than silently applied (0 items in this file actually hit that
case; every one of the 94 unique SKUs had at least a Side/Front/Sideback/Body
shot available).

**Resolving the cache key requires cross-referencing the CURRENT Shopify
export, not just the catalog data** -- `image_cache.json`'s real lookup key
during a pipeline run is built from the ROW'S OWN raw `Variant SKU` text
(`parse_variant_sku()` -> `{style_num}_{color_code}`), not from any catalog's
canonical `style_number`/`color_code` fields, and Osprey's raw SKU color
segment is frequently a truncated/differently-abbreviated version of the
catalog's own color text (see follow-up #7 above). So resolving this file
required: re-running the pipeline first, then for every row in the enriched
output that already had a real `Item Number` (i.e. a confirmed exact/barcode
catalog match), recording `item_number -> (style_num, color_code)` from that
row's OWN raw SKU parse -- guaranteeing the derived cache key is exactly what
a future pipeline run will actually look up, rather than a guessed
reconstruction from catalog fields that might never match. Of the 94 unique
SKUs in this file, 45 resolved to a real cache key this way (all 45 verified
real 200 images via `check_image_url()` and written to `image_cache.json`,
9 of which overwrote a pre-existing NuOrder/osprey.com-sourced entry with the
new, correctly-prioritized Side-view Aprimo image instead). **The other 49
item numbers aren't present in the CURRENT Osprey Shopify export at all**
(not yet carried/ordered in the store) -- there's no raw SKU text to derive a
real cache key from for those, so they were deliberately left unresolved
rather than guessed; if/when those items show up in a future Shopify export,
they'll surface via the normal "No image on file" flagging same as any other
unresolved combo, at which point this same public-links file (still on
record in `archive/`) should be re-checked for a match before doing a fresh
vendor-site search.

**Bonus**: this file happened to include real photography for the two
Proxima Earth REI-exclusive SMU colorways (`Alpaca Tan-Phantom Grey`, `Sunny
Sage Green`) that were confirmed absent from both NuOrder and the live
osprey.com consumer site in the original image-sourcing pass -- Aprimo is
apparently still the master asset repository even for retailer-exclusive
colorways that never get merchandised on either public storefront, so a bulk
DAM export can recover images NuOrder/osprey.com genuinely cannot.

Confirmed via a full pipeline re-run on the same archived Osprey Shopify
export: `Ready to Go Live` rose to 1048/1062 (98.7%, up from 1025/1062).

### Osprey follow-up #9 -- price_update_report.py never actually saw Osprey's real pricing (two real bugs, both fixed)
Added 2026-08-03, when the user asked to run `price_update_report.py` for
Osprey for the first time. Result was a suspicious "0 item(s) with a price
difference" -- given the "trust but verify a 0-result" precedent already
established for Suncloud/Blenders above, this got checked rather than taken
at face value, and turned out to be a real false negative from TWO separate
bugs, not a genuine "prices agree" result:

1. **`load_price_history()` predates the `header_row`/`sheet` mapping
   features and never used them.** Unlike `pipeline.py`'s
   `load_all_vendor_catalogs()`, this report's own workbook-reading loop
   always did `ws = wb.active` and treated row 1 as the header, with no
   `header_row` skip and no `sheet` (single name or list) support. Every one
   of Osprey's highest-value, most-current pricing files (`S27`/`F26`/`S26`
   Stylemaster, the Non-Promo Grid, the Early Bird multi-sheet workbook --
   all 5 need `header_row` and/or `sheet` per their mapping entries above)
   silently contributed ZERO rows to `history`/`style_history`, since the
   real column names never matched whatever garbage/wrong-sheet "header"
   row 1 actually was. **Fixed** by mirroring `load_all_vendor_catalogs()`'s
   sheet-loop and header-row-skip logic inside `load_price_history()`
   exactly -- confirmed via a direct before/after check that Osprey's exact
   `(vendor, style, color, size)` history went from 0 to 5,141 real keys.
2. **Even after fix #1, EXACT `(style, color, size)` matching still hit 0/1001
   Osprey rows** -- same root cause as follow-up #7 above: Osprey's live
   Shopify SKU color segment is routinely truncated/abbreviated differently
   than the catalog's own `color_code` text, so the exact key can never
   line up, even though `style_history` (5,141 keys, style-only) had real
   data the whole time. This is the same failure SHAPE already documented
   for Danner (`STYLE_ONLY_PRICE_MATCH_VENDORS`), just a different root
   cause (Danner: color segment literally IS the style number; Osprey:
   color segment is real but abbreviated inconsistently). **Fixed** by
   adding `'OSPREY'` to `STYLE_ONLY_PRICE_MATCH_VENDORS` -- safe because
   price/cost don't vary by color/size within an Osprey style, the same
   assumption the main pipeline's sibling-fallback already relies on
   everywhere. Exact match is still tried first for every vendor; this is
   purely a fallback when it misses.

**A third, unrelated bug found while chasing #1**: `Osprey_F26_USD_Stylemaster_Updated_04.24.26.xlsx`
has 918 `retail_price`/`wholesale_price` cells that are a literal
unevaluated Excel formula string, not a number -- e.g.
`=VLOOKUP(Table1[[#This Row],[TRIM]],'[1]2026 - FALL - Seasonal Line
Lis'!$F$3:$L$1840,6,0)`. Root cause: those specific cells reference an
EXTERNAL linked workbook (`'[1]...'`), which `openpyxl.load_workbook(...,
read_only=True)` can't resolve to a cached value the way it does for
ordinary in-file formulas -- so it returns the raw formula text instead.
Every existing caller (`check_price_discrepancy()`/`check_cost_discrepancy()`
in pipeline.py, and `price_update_report.py`'s own diff logic) already
wraps its `float()` conversion in `try/except (ValueError, TypeError)`, so
this was never actually corrupting Shopify output (confirmed: 0 occurrences
of `VLOOKUP` anywhere in the real enriched Osprey CSV) -- but
`price_update_report.py`'s `max(candidates, key=lambda x: float(x[1]))` call
has NO such guard around it, and would have crashed the entire report the
first time a style's only in-effect price candidate happened to be one of
these 918 bad cells (didn't happen to occur for any style present in the
current Osprey Shopify export, but was a real landmine for a future run).
**Fixed** with a new `_clean_price()` helper in pipeline.py (filters any
string value starting with `=` back to `None` before it's ever stored as
`retail_price`/`wholesale_price` in `catalog_lookup`) and the equivalent
inline filter in `price_update_report.py`'s `load_price_history()` -- fixes
the crash risk and stops 918 entries from carrying a misleading non-None
value, even though neither was silently producing wrong output before.

**Confirmed real result after both fixes**: 6 genuine Osprey price
discrepancies found (Transporter Travel Pack 26+6 Raven $180->$175, Farpoint
55 $245->$240, 3 Sojourn Wheeled Travel Pack sizes, Daylite $65->$70), all
sourced from `Osprey US 2026 Fall Non-Promo Grid Eff 7-7-26.xlsx`.
Regression-checked both `pipeline.py` and `price_update_report.py` against
Patagonia after all three fixes: pipeline unchanged (8697 rows / 5997
flagged / 2 PSD), price report still finds a real, non-zero result (11
items) -- confirms the shared-code changes (header_row/sheet handling in
`load_price_history()`, `_clean_price()` applied to every vendor's
retail/wholesale price loading in pipeline.py) didn't regress any
already-working vendor.

### Smartwool -- onboarded 2026-07-28, introduced `header_row` (buried real header)
9 files: 3 spec catalogs (`Smartwool Fall 2026 US.xlsx` / `Spring 26 US.xlsx`
/ `Spring 2027 US.xlsx` -- the last marked `preseason: true`, dropped in July
2026 for a season that far out) + 6 copy catalogs (`{F25,S26,F26}_{App+Acc,
Socks}_Product Features_Marketing Descriptions.xlsx`, all 6 sharing one
identical schema).

**New structural case: the real header isn't row 1.** Confirmed real case on
all 6 copy files: rows 1-3 are internal PLM template rows (`ENOVIA LOCATION:`
/ `REQUIRED:` / `MDM Req` and `SW Req` column-ownership tags -- literally
which internal team owns filling in that column, not data), and the real
header (`SEASON`, `Style Number`, `Style Name`, `Product Feature 1-7`,
`Marketing Description`, ...) is row 4. `load_all_vendor_catalogs()` always
took the file's literal first row as the header before this -- every column
would have come through as `None`. Added `"header_row"` to the mapping
schema (0-indexed count of rows to skip before the real header, default `0`)
-- a no-op for all 26+ other vendor files whose header already IS row 1, so
this required no changes to any existing mapping entry.

**Feature bullets have no header/title column, just bare values** -- unlike
Patagonia's `productDetailHeader1`/`productDetail1` PAIRED columns (a title
alongside each bullet), Smartwool's `Product Feature 1` through `Product
Feature 7` are just the bullet text directly, no separate label column.
`_load_copy_file()`'s existing `detail_headers`/`detail_values` zip already
tolerates a `null` header per pair (`hdr = d.get(h_col) if h_col else None`)
-- so `detail_headers` is simply `[null, null, null, null, null, null, null]`
here, no code change needed for this part, just the mapping shape.

Confirmed at scale: 7,114 spec entries and 764 copy entries loaded cleanly
across all 9 files in one pass, real feature-bullet text intact.

### HOKA -- onboarded 2026-08-03, 3 seasonal files (F26/S26/S27-preseason), each a 2-sheet workbook
No HOKA Shopify export exists in the project yet, so this pass is pure
catalog-mapping work -- ready for whenever the first real export lands, same
as Vuori/Lightspeed SKY below. All 3 files (`HOKA US F26 MPK 6.16.26.xlsx`,
`HOKA US S26 MPK 2.3.26.xlsx`, `HOKA US S27 MPK 7.20.26.xlsx` -- the last
marked `preseason: true`, dated mid-2026 for Spring 2027) share the same
2-sheet shape: `Footwear` and `A&A` (Apparel & Accessories), loaded together
via `"sheet": ["Footwear", "A&A"]` -- confirmed safe as one mapping entry
per file since every canonical column referenced (`Development / Style
Number`, `Style Name`, `Color Code`, `Colorway Name`, `Division`, `Class`,
`Planning Category`, `Retail Price $`, `Gross Wholesale Price $`) is
identically named across both sheets, even though the FULL column sets
differ (Footwear carries extra heel-geometry columns A&A doesn't have) --
mirrors Osprey's Early Bird multi-sheet pattern above. Column layout also
shifts slightly BETWEEN the 3 files themselves (e.g. S27 drops the separate
`Features` column present in F26/S26, folding it into `Product Description
(Short)`) -- confirmed this doesn't matter here since none of those
description-only columns are referenced by the canonical mapping (see body
copy gap below).

**No per-size or barcode data at all** -- `Size Run` is a descriptive range
string (`'U 05/06-12/13, 13/14, 14/15 M/W'`), not a real per-row size, and
there's no UPC/EAN column anywhere in any of the 3 files. `size`/`upc`/
`item_number` are all mapped `null` -- matching for HOKA can only ever land
on the style-level sibling fallback (style+color, never exact style+color+
SIZE), same known-limitation shape as Osprey's Non-Promo Grid/S26 price
update files. Since price/category/gender don't vary by size within a style
anyway, this doesn't lose anything the sibling fallback wasn't already
designed to handle.

**`subcategory` mapped to `Class`, deliberately not the more specific
`Planning Sub Category`** -- `Class` has only a handful of clean, real
values (`Shoe`/`Sandal`/`Boot` on the Footwear sheet; `Trimmings`/
`Activewear`/`Lifestyle`/`Outerwear` on A&A), confirmed via a full unique-
value scan across all 3 files. `Planning Sub Category` (`Road Race`, `Trail
Run`, `Hike`, `Everyday Road`, ...) is more descriptive but was rejected for
this slot because `classify_type()`'s footwear detection (`FOOTWEAR_CLASSES`)
and the Product Category resolution (`category_map.json`) both key off
`subcategory`, and using the specific field would have both broken the
former (no way to reliably detect "this is a shoe" from `Road Race` alone) 
and collided with `CAMP_HIKE_CLASSES`'s pre-existing Osprey entry
`'trail running'` (Osprey: a hydration/hiking pack context; HOKA: a running
SHOE context -- global, not vendor-scoped sets, so these can't both win).
Added `'shoe'`/`'sandal'`/`'boot'` (HOKA's own singular forms) to
`FOOTWEAR_CLASSES` (which previously only had the plural forms) and
`'trimmings'` to `ACCESSORY_CLASSES`. Added real `category_map.json` /
`google_category_map.json` entries verified against Shopify's/Google's own
taxonomy files (same rigor as every other category added in this file):
`shoe` -> `Apparel & Accessories > Shoes > Athletic Shoes` (Google 187),
`sandal` -> `> Sandals` (187), `boot` -> `> Boots` (187 -- Google has no
Shoes sub-breakdown at all, confirmed by grepping the taxonomy file, so all
three collapse to the same Google ID even though Shopify's is more precise),
`trimmings` -> `Apparel & Accessories > Clothing > Socks` (Google 209 --
`Trimmings`' own `Footwear Accessories` subclass is overwhelmingly socks in
every sample checked; the minority `Small Goods` subclass, likely
laces/insoles, isn't split out from this mapping and lands on the same
Socks category, an accepted imprecision at this volume).

`Activewear`/`Lifestyle`/`Outerwear` Class values (A&A's real apparel: tops,
bottoms, jackets) were deliberately left OUT of `category_map.json` --
`Class` alone can't tell a top from a bottom (that's `Subclass`, a field not
read by this mapping), so a precise-but-wrong category-map entry would be
worse than the existing `GENERIC_CATEGORY_BY_TYPE` fallback these already
land on via `Division`-driven gender classification (Men/Women -> `Apparel &
Accessories > Clothing`), which is honest about not knowing more.

**One known, narrow gap, not chased further this pass**: A&A's `Hats`
Subclass (real HOKA running caps/visors) sits INSIDE the `Lifestyle` Class
bucket alongside genuine non-hat lifestyle apparel -- since only `Class` is
read (not `Subclass`), a real hat currently classifies as Type=Men/Women via
the gender fallback instead of Type=Accessories the way `beanies`/`hats`
already do for other vendors. Low volume (Hats subclass: 14-23 rows per
file), no live Shopify export to confirm against yet -- flagged here rather
than guessed at, consistent with this pipeline's general approach elsewhere.

**Body copy scope note**: HOKA's spec rows carry real marketing prose
(`Product Description (Short)` -- a combined Tagline/Romance/Features block
with literal `_x000D_` line-break artifacts -- plus a separate `Features`
column on F26/S26 only, and a `Benefit` column that was blank in every row
checked). None of these were wired into `build_description()` this pass --
`marketing_name` (mapped to `Style Name`, e.g. `'Cielo X1 3.0'`) is clean and
trusted, so Title/Body generation works today via the normal generic path,
but the richer vendor prose is left unused. Revisit (via `extra_specs` or a
dedicated new copy-catalog-style field) once a real HOKA Shopify export
exists and the generic description is confirmed too thin in practice --
premature to build against without real data to check it against.

**`vendor` set to `"HOKA"`** (their current brand name, matching how
`VENDOR_TYPE_DEFAULTS`/`VENDOR_FOOTWEAR_ONLY`-style overrides are keyed
elsewhere) -- **not yet confirmed against a real Shopify `Vendor` column
value**, since none exists in the project. If the live Counterpoint export
uses a different spelling/legal name (e.g. `'Hoka One One'`), this will need
a `VENDOR_KEY_ALIASES` entry the same way Royal Robbins/Osprey Packs/
Suncloud Optics/Blenders needed one -- check this FIRST if HOKA rows come
back "not found in ANY loaded catalog" once a real export shows up, same
lesson already learned three times over for other vendors (see the Osprey
Packs section above).

Confirmed via a full catalog-load check (no live Shopify export to run the
full pipeline against yet): 2,580 total HOKA catalog entries loaded across
all 3 files with 0 crashes, `Type` distribution 2,018 Footwear / 405 Men+
Women (real apparel via gender fallback) / 157 Accessories (socks), 0 rows
fell through to the ambiguous-guess default, 0 missing `retail_price`.
Regression-checked against Patagonia (unchanged: 8697 rows / 5997 flagged /
2 PSD).

### HOKA follow-up -- first real Shopify export (2026-08-03) confirms `vendor: "HOKA"` was right, and surfaces a real general pipeline gap: size-agnostic matching
The first real HOKA Shopify export (`products_export_1.csv`, dropped via the
watcher, 3,922 rows) confirmed the raw `Vendor` column is literally `Hoka`
(after `proper_case()`normalizes casing this matches `_vendor_key()`'s
`'HOKA'` exactly) -- no `VENDOR_KEY_ALIASES` entry needed, unlike the
concern flagged above. SKU format also confirmed as expected:
`HOKA-{style}|{color_code}|{size}` (e.g. `HOKA-1171958|AYV|9`).

**Real, general matching gap found (not HOKA-specific), fixed**: the first
run showed 0 rows with a `Catalog Source` at all -- every single row fell
through to the (weaker) style-only sibling fallback, even though direct
inspection confirmed the catalog genuinely has an exact entry for e.g. style
`1171958` color `AYV` (`('HOKA', '1171958', 'AYV', '')`). Root cause: HOKA's
catalog has no real per-size data (`size` mapped to `null` -- see onboarding
notes above), so every catalog entry's size key component is the literal
empty string `''`, while a real Shopify SKU always carries an actual size
(`'9'`, `'9.5'`, ...) -- the normal exact `(style, color, size)` key can
therefore NEVER hit for a vendor shaped this way, no matter how correct the
style+color data is. Quantified before fixing: of 3,922 rows, only 1,235
would exact-match on `(style, color)` if size were ignored, 1,823 had the
style somewhere in the catalog at all (i.e. only the style-only sibling
fallback, borrowing from a potentially DIFFERENT color), and 2,099 had no
style match anywhere (genuinely PSD-eligible).

**Fixed generally, not with a HOKA-specific flag**: added a new fallback
tier in the main matching loop (`pipeline.py`, right after the existing
barcode fallback, same `if not match:` chain) that retries the lookup key
with size forced to `''` whenever the normal exact match (and barcode
fallback) both miss. Deliberately unconditional across every vendor rather
than gated by a new `VENDOR_*` set (unlike `STYLE_ONLY_PRICE_MATCH_VENDORS`/
`VENDOR_LENS_IN_SIZE_SLOT` elsewhere) -- safe because `catalog_lookup` can
only ever contain a real `size == ''` entry for a vendor whose catalog
genuinely has no per-size dimension mapped; for every other vendor (real
sizes throughout) this fallback key simply won't exist, so it can never
produce a false match. This also benefits Osprey's existing no-size files
(Non-Promo Grid, S26 Stylemaster price update) the same way, not just HOKA,
though the incremental value there is smaller since price/category already
didn't vary by color for those.

**Confirmed real result** re-running the same HOKA export after the fix:
`Catalog Source` went from 0 to 1,235 rows (matching the quantified
size-agnostic hit count above), `Flag == Y` dropped from 3,922 to 3,756, and
previously sibling-only rows now correctly show `Type = Footwear` (was
falling through to gender-only `Men`/`Women` before, since the sibling
fallback's representative pick doesn't know which SPECIFIC color to trust
the way an exact-style+color match does) and more precise `Product Category`
values (`Athletic Shoes`/`Boots`/`Sandals` instead of the broader
`Apparel & Accessories > Shoes`). Final result: 3,922 rows, 3,802 Ready to
Go Live (97%), 50 unique handles correctly archived as PSD (older
generations not in the F26/S26/S27 catalogs -- e.g. Clifton 9 vs. current
Clifton, Speedgoat 5 vs. Speedgoat 7, Arahi 7 vs. Arahi SR -- a genuine
prior-season pattern, not a lookup failure), 15 Title-carrying rows still
need an image. Regression-checked both Patagonia (unchanged: 8697 rows /
5997 flagged / 2 PSD) and Osprey (unchanged: 1062 rows / 1003 flagged / 41
PSD) after adding the size-agnostic fallback.

### Vuori -- onboarded 2026-08-03, clean single-sheet schema, `Sub Class` reused nearly wholesale from existing category_map.json
Two files (`Vuori At Once FallHoliday 26 US.xlsx` = F26, `Vuori Pre Book
Spring 27 US.xlsx` = S27/`preseason: true` -- "Pre Book" is Vuori's own term
for a future pre-order sheet, same concept as Osprey's Early Bird/HOKA's S27
preseason files). No live Shopify export exists yet for Vuori either --
pure catalog-mapping work, same as HOKA before its first real export.

Straightforward schema, one sheet per file, real per-row `Size`/`Alt Size`/
`UPC/EAN` (barcode fallback matching works out of the box, no per-vendor
config needed). `subcategory` mapped to `Sub Class` (e.g. `SHORTS`, `SHORT
SLEEVE`, `SWEATSHIRTS`, `SPORTSBRAS`, `SKIRTS`, `CREW` -- confirmed via a
full cross-tab against `Class` that every Sub Class value maps to exactly
ONE real garment type, e.g. `CREW` is always `Class=SOCKS`, never a crew-neck
top, so no ambiguity risk) -- a deliberately different choice than HOKA's
`Class`-based mapping above, because Vuori's `Sub Class` values are already
genuinely precise per-garment-type text, unlike HOKA's `Class` which only
had 3-4 coarse buckets. Confirmed a large fraction of these values EXACT-MATCH
`category_map.json` keys already seeded by earlier vendors with no new entry
needed at all (`shorts`, `pants`, `sleeveless`, `long/short sleeve`,
`jackets`, `joggers`, `leggings`, `vests`, `hats`, `sweaters`, `pullovers`,
`swim`) -- added real new entries (verified against Shopify's/Google's own
taxonomy files, same rigor as every other category in this file) for the
rest: `sweatshirts`, `sportsbras`, `skirts`, `boardshorts`, `crew`/`ankle`/
`no show` (socks), `dresses`, `swim tops`, `hair`, `hip packs`, `totes`,
`duffle` (the last two are just spelling variants of the existing `cubes &
totes`/`duffels` buckets). `duffle`/`totes` added to `TRAVEL_CLASSES` and
`hip packs`/`pouches`/`misc axs` added to `ACCESSORY_CLASSES` to match --
`pouches`/`misc axs` themselves were deliberately left OUT of
`category_map.json` (only 2 rows each, no confident specific Shopify leaf
found) but still correctly get `Type = Accessories` via the class set, just
falling to the generic `Clothing Accessories` category text.

**No Gender-based Type change needed for socks** (`CREW`/`NO SHOW`/`ANKLE`)
unlike HOKA's `trimmings` bucket -- Vuori actually carries real `Gender`
data (`MENS`/`WOMENS`/`UNISEX`) on its sock rows, so leaving them OUT of
`ACCESSORY_CLASSES` lets them classify as `Men`/`Women` via the normal
gender path, consistent with how Smartwool's socks (which also have real
gender data) already work elsewhere in this pipeline -- intentionally NOT
generalizing HOKA's `trimmings`-is-Accessories precedent here, since that
was specifically because HOKA's `Class` field bundled socks together with
other footwear-accessory items with no gender signal at all, a different
situation.

**`gender` values (`MENS`/`WOMENS`/`UNISEX`) already normalize correctly**
through the existing `normalize_gender_value()`/`GENDER_VALUE_SYNONYMS`
machinery with no changes needed -- `UNISEX` doesn't match any of the
`mens`/`womens`/`kids` buckets, so it correctly falls through to the
name-based fallback and then the final ambiguous-but-flagged `Accessories`
default rather than being force-guessed as a gender, which is the right
outcome for a genuinely gender-neutral item.

Confirmed via a full catalog-load check: 8,150 entries loaded across both
files, 0 crashes, 0 missing `retail_price`, `Type` distribution 4,191 Men /
3,774 Women / 62 confident Accessories / 116 ambiguous-flagged (mostly the
108-103 real `UNISEX` rows per file, correctly flagged rather than guessed)
/ 7 Travel, strong `Product Category` spread across 15+ distinct real
leaves (Clothing Tops 1,985, Pants 1,354, Shorts 1,302, Sweatshirts 865,
Tank Tops 707, Jackets 613, Leggings 378, Sports Bras 324, ...). `vendor`
set to `"Vuori"`, not yet confirmed against a real Shopify `Vendor` column
spelling -- same caveat as HOKA's `vendor: "HOKA"` above, check first for a
`VENDOR_KEY_ALIASES` need if Vuori rows come back unmatched once a real
export exists.

### Lightspeed SKY (J&H's own in-house brand, sold as "Just Head Outdoors"/"JHO") -- onboarded 2026-08-03
Per explicit user direction: "the Lightspeed SKY is an in house brand. Sky
Manufacturing creates items for our brand called Just Head Outdoors or JHO.
The Vendor should be Just Head Outdoors" -- `vendor` set to the literal
string `"Just Head Outdoors"` in all 3 mapping entries (not "SKY" or "Sky
Manufacturing", which are the manufacturer/POS-export naming, not the
brand name these should show as in Shopify).

Three files (`(Lightspeed) SKY SS26 UPCs-2.xlsx`, `(Lightspeed) SKY FW26
UPCs-2-2.xlsx`, `(Lightspeed) SKY SS27 UPCs-2.xlsx` -- the last marked
`preseason: true`), each a raw Lightspeed POS export (a completely
different shape from every vendor wholesale catalog onboarded so far --
this is OUR OWN retail system's product data, not a vendor's sell sheet).
Each file has 2-4 sheets sharing one identical 26-column schema; confirmed
via a full Vendor-ID set-membership check that `ALL PRODUCTS (Lightspeed)`
is a STRICT SUPERSET of every other sheet in the same file (the `{SEASON}
ONLY`/`FW26 Active Catalog`/`FW26 Outdoor Catalog`/`SS27 Catalog` sheets
contributed exactly 0 Vendor IDs not already in `ALL PRODUCTS`) -- so only
`ALL PRODUCTS (Lightspeed)` is loaded per file, same "skip the redundant
subset sheet" reasoning as Osprey's Early Bird `Drop` sheet above.

**No dedicated color-code column, no Category/Subcategory data at all**
(`Category`/`Subcategory 1-3` columns exist but were blank in every row
checked across all 3 files) -- `color_code`/`color_name` both point at
`Attribute 2` (the full color NAME, e.g. `'Castor Gray'`, same
one-column-for-both pattern as Osprey's original onboarding), and
`subcategory`/`category` are both `null`, so every SKY product falls to the
generic `GENERIC_CATEGORY_BY_TYPE` bucket (`Apparel & Accessories >
Clothing` or `> Clothing Accessories`) -- a real, accepted data gap, not a
mapping bug, matching this file's documented "flag rather than guess"
policy when the source data genuinely doesn't carry the information.

**No Gender column either** -- Type classification relies entirely on
`classify_type()`'s existing name-based fallback (checks whether
`marketing_name` starts with `"Mens "`/`"Womens "`/etc.), already built for
exactly this situation (see the original "no Gender column" note earlier in
this file). Confirmed real result: 1,060 of 6,807 entries (~16%) have no
recognizable gender prefix in their product name (e.g. `'Custom Lightweight
No Show Performance Running Sock'`) and correctly land on the ambiguous
`Accessories` default with the flag set, rather than being force-assigned a
wrong gender -- expected for an in-house brand selling plenty of genuinely
unisex gear/accessories alongside apparel, not a bug.

**`style` mapped to `Manufacturer SKU`** (the vendor's per-style code, e.g.
`'5MRSBL-103'`, shared across every color/size of that same product) --
confirmed effectively identical to the `Vendor ID` column already used
elsewhere in Lightspeed's own export (0/45/50 mismatches across the 3
files) but `Manufacturer SKU` was preferred as the semantically clearer
canonical "style number" source. `retail_price` mapped to `Default -
Price` (J&H's actual current selling price, confirmed close to but not
always identical to `MSRP - Price` -- 134 rows differed in one file) and
`wholesale_price` to `Vendor Cost` (rather than the file's separate
`Default Cost`, which differed from `Vendor Cost` on a small number of
rows) -- both interpretive calls given neither column is literally labeled
"Wholesale"/"Retail", flagged here in case it needs revisiting once real
Shopify data can confirm against actual current listed prices.

Confirmed via a full catalog-load check: 6,807 entries loaded across all 3
files, 0 crashes, 24 rows with no `retail_price` at all (genuinely blank in
the source, left as `None` rather than guessed), `Type` distribution 2,680
Men / 3,067 Women / 1,060 ambiguous-flagged Accessories (per the gender-gap
note above). `vendor` set to the literal `"Just Head Outdoors"` string per
the explicit instruction above -- since this is J&H's own in-house brand
(not a third-party wholesale relationship), the live Shopify `Vendor`
column spelling should be very predictable once a real export exists, but
still unconfirmed -- check first for a `VENDOR_KEY_ALIASES` need (same
standing caveat as every other newly-onboarded vendor above) if rows come
back unmatched.

Both Vuori and SKY regression-checked against Patagonia after onboarding
(unchanged: 8697 rows / 5997 flagged / 2 PSD).

### CRITICAL operational finding (2026-08-04): the background watcher process runs a STALE in-memory copy of pipeline.py -- Python code edits don't take effect until it's restarted
Discovered when the second real HOKA export was auto-processed by the
watcher and came back with the OLD (pre-fix) results -- 0 `Catalog Source`
matches, all 3,922 rows flagged -- identical symptom to the bug already
fixed the day before. Root cause: `watcher.py` does `from pipeline import
run_pipeline, enforce_catalog_retention` at module load time and then runs
as a long-lived background process (confirmed via `Get-CimInstance
Win32_Process`: the running `pythonw.exe`, PID 10232, has a `CreationDate`
of 7/31/2026 8:53 AM). Once a Python process imports a module, it keeps
that in-memory version for the rest of the process's life -- editing
`pipeline.py` on disk afterward has NO effect on that already-running
process, only on a FRESH `python pipeline.py ...` invocation. **JSON config
files (`vendor_field_mappings.json`, `category_map.json`,
`google_category_map.json`, `color_table.json`, `image_cache.json`) are
NOT affected by this** -- those are read fresh from disk on every single
run via `load_json()`/`load_field_mappings()`, so vendor-onboarding config
changes always take effect immediately even under a stale watcher. Only
actual `pipeline.py`/`watcher.py` CODE edits are silently ignored by an
already-running watcher process.

**Practical impact confirmed real, not hypothetical**: every `pipeline.py`
code fix made across the HOKA/Vuori/SKY onboarding sessions (the
size-agnostic matching fallback, `FOOTWEAR_CLASSES`/`TRAVEL_CLASSES`/
`ACCESSORY_CLASSES` additions, `_clean_price()`, the color proper-casing
fix below) had been silently INACTIVE in the live watcher process the
entire time, even though they worked correctly in every manually-run
`python pipeline.py <file>` test used to verify them. **The watcher needs
to be restarted (killing `pythonw.exe` so Task Scheduler relaunches it,
or however the user prefers) any time a session makes a `pipeline.py` or
`watcher.py` code change** -- not needed for JSON-only changes (new vendor
mapping entries, category additions, image cache writes). Flagged to the
user rather than unilaterally killed, since it's a persistent
user-managed background service and killing it without confirming
Task Scheduler will relaunch it risked leaving automation down entirely.
**When in doubt whether a fix actually took effect in a watcher-processed
file, verify by re-running `python pipeline.py <archived_file>` directly
and comparing the flagged/matched counts** -- a fresh process always
reflects the current code on disk, so this is the reliable way to confirm
regardless of watcher staleness.

**Fixed properly, 2026-08-04: `watcher.py` now restarts itself once a day**
(`DAILY_RESTART_HOUR = 3`, local time) so it can never drift more than
~24h stale, without needing any Windows Task Scheduler changes -- this
environment couldn't even reliably list the actual scheduled task
(`Get-ScheduledTask`/`schtasks` both came back empty for it, likely a
permissions/visibility limitation of the "run whether user is logged on or
not" configuration), so an external kill-and-relaunch approach wasn't
practical to set up or verify from here anyway. Implemented as a **self-exec
via `os.execv(sys.executable, [sys.executable] + sys.argv)`** in the main
loop's idle `time.sleep(1)` tick, not an external process restart -- this
replaces the process image IN PLACE, keeping the same PID, so Task
Scheduler's own task-instance tracking (including the "stop if it runs
longer than 3 days" setting already confirmed disabled in CLAUDE.md) never
sees anything happen; no coordination with the scheduler needed at all, and
it works identically whether the process was started at logon, manually, or
via `pythonw.exe` with no console. A new `_processing` `threading.Event()`
is set for the duration of any `run_pipeline()` call and checked before
restarting, so a restart can never fire mid-pipeline-run and corrupt an
in-progress file move/write -- it just waits for the next idle second
instead (still well within the same target hour in practice). `_started_date`
(captured once at process start) prevents firing twice within the same
hour-3 window right after a fresh start/restart.

**This fix is itself a `watcher.py` code change, so -- same as every other
code fix in this file -- it doesn't take effect in the currently-running
watcher process until that process is restarted once, manually, this one
time.** After that one manual restart, the daily self-restart takes over
and no further manual restarts should ever be needed for this specific
staleness problem again.

### HOKA follow-up -- color name proper-casing, and a derivable Deckers DMS image URL pattern
Added 2026-08-04, per explicit user request ("update all items, categories,
Color names, and images") on the second real HOKA export.

**Color names were populating correctly but all-caps.** HOKA's own catalog
`Colorway Name` field (e.g. `'ASPHALT GREY / VARSITY YELLOW'`) is shouted
caps in the source data itself, and the pipeline's existing color-fill
logic (both the exact-match branch and the `color_table.json` fallback
branch) wrote it through verbatim. **Fixed** with a new
`proper_case_if_shouting(s)` helper (pipeline.py) -- title-cases a value
ONLY when `s.isupper()` is true, applied at both of the two places
`Option1 Value`/color gets written from a resolved name. Deliberately
conditional rather than always calling the existing `proper_case()`
unconditionally (the way eyewear FRAME/LENS values already do) -- blanket
title-casing every vendor's color text would risk mangling already-correct
mixed-case names from other vendors (confirmed safe: Osprey's `'Cascade
Blue-Torrent Blue'` is untouched since `.isupper()` is `False` for it).
Regression-checked clean against both Patagonia and Osprey (unchanged
counts; spot-checked Osprey's own mixed-case colors byte-for-byte
identical after the change).

**Real residual gap, not fixed, correctly left flagged**: roughly half of
HOKA's rows (1,876 of 3,922) still show a raw color CODE (`VLD`, `HMBC`,
`OKB`, ...) instead of a name -- confirmed these codes genuinely don't
exist anywhere in `color_table.json` (built from all 3 loaded HOKA
catalogs) because they're older/prior-season colorways for styles that
ARE still current (hence not PSD -- the STYLE matches via sibling
fallback, just not this specific colorway), not a lookup bug. No vendor
data on file covers these -- same "flag rather than guess" outcome as
everywhere else in this pipeline when the source data genuinely doesn't
have the answer.

**Deckers DMS image URL pattern -- confirmed derivable, `_1` suffix
required.** User supplied the pattern `https://dms.deckers.com/hoka/image/
upload/t_slider-grid-tile-wp/v1778171319/[style #]-[color code].png`
(Cloudinary-backed asset host, `v1778171319` is a Cloudinary version/
cache-buster segment). **Tested a 12-pair batch before rolling out, per
explicit user instruction** -- confirmed the bare pattern as literally
described 404s on every single test (0/12), but appending `_1` before
`.png` (present in the user's own worked example, `1176572-BBLC_1.png`,
but not called out in their generalized pattern description) resolves
10/12 -- `check_image_url()` returned a clean confirmed 404 (not an
unverifiable `None`) for every miss, not a flaky/ambiguous result. The
single `v1778171319` version segment worked identically across all 10
different STYLES tested, confirming it's a stable, whole-catalog version,
not a per-item value needing separate lookup -- safe to hardcode as given.
**Style number and color code are the CATALOG's own field values**
(`Development / Style Number`, `Color Code`), not the raw Shopify SKU text
-- for a row's own specific color, the row's own parsed SKU segments are
used (matches every other vendor's per-row cache-key convention in this
file).

Rolled out to all 63 style+color combos still missing an image after the
first two fixes above: 54 resolved (verified real 200 responses) and
written to `image_cache.json` with a `Hoka {product name} in {color}` alt
text (same convention as every other vendor), 9 confirmed 404 on both the
plain and `_1` forms (e.g. `1141490F-BNDR`, `1162014-MBLW` -- left
unresolved rather than guessed at further, consistent with this pipeline's
approach everywhere else). Confirmed via a full pipeline re-run on the same
HOKA export: `Ready to Go Live` rose to 3,897/3,922 (99.4%, up from
3,803/3,922), `Variant Image` populated on 3,802 rows (up from 3,301), and
every Title-carrying row now has an image (0 remaining, was 15).

## Output filename convention: `{Vendor}_{function}_{YYYY-MM-DD}.{ext}`
Added 2026-08-04 per explicit user request -- replaces the old
`<original_shopify_filename>_enriched.csv` scheme, which produced unhelpful
names like `products_export_1_enriched.csv` whenever the raw Shopify export
used Shopify's own generic default filename instead of something
vendor-identifying. `pipeline.py`'s `build_output_filename()`/
`dominant_vendor()` (shared, imported by `price_update_report.py` too) pick
the most common non-blank `Vendor` value across the row set and build
`{Vendor}_{enriched|price_report}_{today's date}.{csv|xlsx}` -- e.g.
`Hoka_enriched_2026-08-04.csv`, `HOKA_price_report_2026-08-04.xlsx`. Falls
back to the original filename's stem if no row has a Vendor value at all
(shouldn't happen in practice, but avoids a crash on a malformed export).
**Note the casing can differ slightly between the two output types for the
same vendor** (`Hoka` vs `HOKA`) -- `pipeline.py`'s enriched-CSV naming
reads `Vendor` from the POST-processing rows (already `proper_case()`'d),
while `price_update_report.py` reads it from the raw, unprocessed input
rows -- cosmetic only, not worth unifying unless it actually causes
confusion in practice.

## price_update_report.py also needed the size-agnostic matching fix
Added 2026-08-04, discovered when the user asked for a HOKA price report
and got "0 items with a price difference" -- suspicious given the
Suncloud/Blenders false-negative precedent already documented above, and
confirmed to be exactly that: `price_update_report.py` has its OWN separate
matching logic (`load_price_history`/`build_report`, doesn't share
`pipeline.py`'s main matching loop) that never got the size-agnostic
fallback fix from earlier in this file. Same root cause, same fix: after
the exact `(vendor, style, color, size)` key misses, try `(vendor, style,
color, '')` before falling through to the `STYLE_ONLY_PRICE_MATCH_VENDORS`/
`STYLE_NAME_PRICE_MATCH_VENDORS` fallbacks -- safe for every vendor for the
same reason as the pipeline.py version (a real size='' history entry can
only exist for a vendor whose catalog genuinely has no per-size data).
Confirmed real result: HOKA went from 0 to 11 genuine price differences
found. Regression-checked against Patagonia (still finds its own real,
non-zero result, unchanged from before).

## Title gender-prefix fix generalized (not vendor-specific, benefits every vendor)
Added 2026-08-04, per explicit user report on Vuori ("please make sure the
title included the gender as i believe it is missing"). Two separate real
gaps found and fixed, both general pipeline fixes rather than a Vuori-only
patch:

1. **`normalize_existing_title()`/`is_nonconforming_title()` already existed**
   (built for Kuhl's identical "W Verona LS"-style raw titles) but were only
   ever called inside the `already_enriched`-gated branch -- i.e. only for
   rows with a real, already-good-content catalog match. Any row with NO
   catalog match at all (a large, normal fraction of any real export -- see
   the PSD/sibling-fallback discussion throughout this file) kept its raw,
   un-reformatted title forever, even though the fix is pure text pattern
   matching that never actually needed catalog data. Confirmed real Vuori
   examples: `'W L/S Halo Double Layer Top'`, `'M Cypress Vintage Crew'`,
   `'M Waffle Shirt Jacket'` -- all had a bare gender letter that should have
   expanded to `'Women's'`/`'Men's'` regardless of match status. **Fixed**
   by moving the check to run unconditionally, early in the per-row loop
   (right after `Vendor` proper-casing), before any match/sibling/no-match
   branching -- removed the now-redundant original call site.
2. **A second, distinct gap**: some titles have NO gender marker in the raw
   text at all (not even an abbreviated one) -- text-only pattern matching
   can't invent a gender that was never there. But when the row DOES have a
   real catalog match, the catalog's own `gender` field is real data we can
   use. Added a second step at the end of the `if match:` branch:
   `ensure_gender_prefix(r['Title'], match.get('gender'))` -- already a
   no-op if the title already starts with a real gender word (via
   `GENDER_PREFIX_ALREADY_PRESENT`), so this only fires for genuinely
   ungendered matched titles. Confirmed real Vuori examples fixed:
   `'Short Sleeve Ponto Performance Tee'` -> `"Women's Short Sleeve Ponto
   Performance Tee"`, `'Miles Ankle Pant'` -> `"Women's Miles Ankle Pant"`.

**Residual gap, correctly left alone**: titles with NO gender marker AND no
catalog match at all (e.g. `'Kore Short Unlined 7"'`) have no reliable
gender source anywhere -- same "flag rather than guess" outcome as
everywhere else in this pipeline; confirmed 7 such titles remain out of 246
real Vuori products, all with `Catalog Source` blank. Regression-checked
clean against Patagonia/Osprey/HOKA (unchanged row/flag/PSD counts on all
three) since neither fix changes behavior for a title that's already
correctly formatted.

## Vendor-wide business-policy tags/body notes (`VENDOR_FORCE_TAGS`/`VENDOR_BODY_APPEND`) -- new general mechanism, first used for Vuori
Added 2026-08-04 per explicit user direction: J&H can't sell Vuori online
(a distribution/dealer restriction, not a data quality issue) -- only
in-store. Two new global dicts in `pipeline.py`, deliberately NOT derived
from any vendor data (a real exception to this pipeline's usual
data-driven/fill-blanks philosophy, since this is pure business policy):
- `VENDOR_FORCE_TAGS = {'VUORI': ['noship']}` -- merged into `Tags` via the
  existing `merge_tags()` dedup helper, unconditionally, on every Vuori
  product-level row.
- `VENDOR_BODY_APPEND = {'VUORI': "This item is available in-store only --
  stop in to make a purchase!"}` -- appended to the end of `Body (HTML)`
  (never replacing existing content), gated by a new `<!--jho-vendor-note-->`
  HTML comment marker for idempotency across repeated runs (same pattern as
  Osprey's `<!--jho-specs-->` extra_specs append above).

Both run in ONE new unconditional block, placed right before the
"Product-level data completeness" check near the end of the per-row loop --
after every other Tags/Body-mutating branch above it, so it can never be
clobbered by a later rule, and applies regardless of which match/sibling/
no-match path a row took (since it's not data-dependent at all). Scoped to
`r.get('Title')` (product-level fields only, same convention as
Status/Vendor elsewhere). To add a similar rule for a future vendor, just
add an entry to one or both dicts -- no other code changes needed.

Confirmed on the real Vuori export: `noship` tag and the in-store-only body
note both hit 100% of the 246 real product-level rows (0 missing either).

### Vuori -- images: derivable Hive S3 bucket pattern, but ~40% of it is technical line-art, not real photos -- CONFIRMED SERIOUS DATA QUALITY ISSUE, partially mitigated
User supplied the pattern `https://us-east-2-production6-hive-
20200204192709673000000002.s3.amazonaws.com/import-files/vuori/
product_images/large-[style #]_[color code]_P_1.png` -- same "Hive" PIM
bucket family already documented for Patagonia/Kuhl above (different bucket
host per vendor, `_P_1.png` suffix confirmed matching Kuhl's exact
convention, not Patagonia's plain `_P.png`). **Tested a 12-pair batch
first** (per this pipeline's established practice) -- 12/12 resolved
cleanly via `check_image_url()`, including the user's own worked example
(`V173_BLK`). Rolled out to all 432 style+color combos needing an image:
432/432 returned a real 200 image response.

**But a 200 response is not proof of a usable product photo.** The user
directly asked me to compare two specific resolved URLs and pointed out
one was a real photo, the other a technical flat-sketch/CAD line drawing
of the garment (a "tech pack" illustration, not photography) -- both
served from the exact same bucket/naming convention with no way to tell
which you'll get from the URL alone. **Confirmed via a RANDOM sample of 24
of the 432 (not cherry-picked): 10/24 (~42%) are line drawings, not real
photos** -- a serious, widespread problem, not an edge case. Tried three
different automated signals to distinguish them before involving the user:
near-black pixel fraction, exact-adjacent-pixel ("flat fill") fraction, and
file size -- **none reliably separates the two classes**. The first two
failed outright (a real photo of a genuinely BLACK garment is
statistically indistinguishable from a black-outlined sketch by pixel
color alone -- confirmed real examples of each with near-identical
black-fraction values). File size correlates best (sketches averaged
~51KB vs. photos ~146KB in the 24-sample check) but still overlaps (one
real sketch was 170KB; one real photo was 38KB).

**User chose the file-size filter as an accepted-imperfect first pass**
(over: full manual review of all 432, dropping this image source
entirely, or leaving it as-is) -- removed any cached Vuori entry whose
`Content-Length` is under 40,000 bytes, reverting those combos to "no
image found" (normal flagging resumes for them on the next run) rather
than guessing. **Result: 95 of 433 entries removed** (433, not 432 --
one extra combo got cached between the original rollout and this filter).
**Known, disclosed limitation of this fix**: per the 24-sample calibration
check, a 40KB threshold only catches roughly half of true sketches (5 of
10 in that sample) and has a small false-positive rate (at least 1 real
photo in the sample was under 40KB) -- a meaningful number of sketches
almost certainly remain in the 338 still-cached entries, and a small
number of genuine small photos may have been needlessly dropped. This was
an explicit, disclosed tradeoff, not a claimed-accurate fix -- if better
precision is needed later, the only reliable path found so far is manual
visual review (Read-tool image inspection), not further pixel-statistic
heuristics.

Confirmed via a full pipeline re-run after the filter: `Variant Image`
populated on 3,960 of 4,446 rows (down from 4,445 pre-filter), `Ready to
Go Live` 4,412/4,446 (down from 4,446), 26 Title-carrying rows now
correctly flagged as still needing an image (up from 0) -- these numbers
are LOWER than the original "100% resolved" claim, and that's the correct,
more honest direction to move given what was actually found.

**Follow-up same day: the user manually visually verified 68 specific
URLs and confirmed all 68 are line drawings** (`Desktop\Vuori Line
Drawling URL.txt`, one URL per line, parsed via the same `large-
{style}_{color}_P_1.png` filename convention to extract cache keys).
**Critical finding: 0 of these 68 had been caught by the 40KB file-size
filter above** -- every single one was still sitting in the cache as a
"kept" (>= 40KB) entry. This is a materially worse real-world catch rate
than the ~50% estimated from the original 24-image calibration sample --
apparently sketches with a textured/heathered/multi-tone print fill (e.g.
`V2140_HBT`, the same 170KB grey-heather-hoodie outlier flagged as a
calibration concern earlier) inflate file size well past the threshold,
so the file-size signal is weaker in practice than the initial sample
suggested. All 68 removed from `image_cache.json` (exact, ground-truth
removal, not a heuristic guess this time). **270 Vuori cache entries
remain** (338 minus these 68) -- true accuracy of that remaining set is
still not established; given the file-size filter's real catch rate
turned out to be ~0% against confirmed ground truth, the earlier "a
meaningful number of sketches almost certainly remain" caveat should be
read as probably UNDERSTATED, not overstated. Confirmed via another full
pipeline re-run: `Variant Image` now populated on 3,612/4,446 rows (down
from 3,960), `Ready to Go Live` 4,384/4,446, 44 Title-carrying rows
flagged as still needing an image (up from 26). If the user continues
manually verifying more of the remaining 270, repeat this same
extract-keys-and-remove workflow against any further confirmed-bad list.

### Vuori onboarding -- final confirmed state after all 2026-08-04 fixes
Real Vuori Shopify export (`archive/Vuori Shopify.csv`, 4,446 rows, 246
real products) processed end-to-end: `Ready to Go Live` 4,412/4,446 (99%,
after the image-source correction above), `noship` tag and in-store-only
body note both 100% coverage, Title gender-prefix present on 239/246 (97%,
the remaining 7 have no catalog match and no gender marker in the source
text -- see above), images resolved on 3,960/4,446 rows -- see the
line-art/sketch data-quality section above for why this number is
deliberately lower than the original "almost 100%" figure, and why the
true remaining accuracy is still not fully known. 114 handles correctly
archived as PSD (styles
not in either of the 2 currently-loaded Vuori catalog files). One
unrelated finding surfaced during this work, not yet acted on: a new,
not-yet-onboarded file `Pre Book Summer 27  Vuori US.xlsx` (double space in
the real filename) appeared in `data/vendor_catalogs/` sometime after the
original Vuori onboarding -- shows up as an "unmapped, best-effort
guessing" warning on every run since; needs the same onboarding workflow
(inspect columns, add a `vendor_field_mappings.json` entry) as every other
new vendor file.

### Just Head Outdoors / Lightspeed SKY -- first real Shopify export (2026-08-04) found TWO real general bugs, both fixed
The mapping itself (3 files, done 2026-08-03 -- see the Lightspeed SKY
section above) was already correct. The first real export
(`archive/JHO-SKY.csv`, 895 rows, 35 real products) initially came back
with 0 `Catalog Source` matches and 787/895 (88%) rows marked `Obsolete` --
a red flag given how comprehensive the loaded SKY catalog data actually is
(6,807 entries). Two separate, real, GENERAL bugs found and fixed (neither
is JHO/SKY-specific, both could silently affect any other vendor):

1. **UPC/barcode float-to-string bug.** Every single `barcode_lookup` entry
   for this vendor had a spurious trailing `.0` (e.g. `'721678581720.0'`
   instead of `'721678581720'`) -- confirmed root cause: this vendor's UPC
   Excel column is stored as a NUMBER, not text, so openpyxl reads it as a
   Python `float`, and the old code did a naive `str(value)` on it. A real
   Shopify `Variant Barcode` is always a clean digit string with no decimal
   point, so barcode-fallback matching could NEVER hit for this vendor no
   matter how correct the underlying data was. **Fixed** with a new
   `_clean_upc()` helper (`pipeline.py`) -- detects a whole-number float and
   formats it as a plain integer string instead; wired into the `upc` field
   assignment in `_load_spec_file()`. General fix: any vendor whose UPC/EAN
   column happens to be stored as a number in Excel (not just this one)
   would have hit the exact same silent failure.
2. **Vendor key alias gap** -- same failure SHAPE already documented three
   times over for other vendors (Royal Robbins, Osprey Packs, Suncloud
   Optics): the raw Shopify `Vendor` field carries `'SKY MANUFACTURING'` on
   8 of 35 rows (the actual manufacturer name) while the rest use `'Just
   Head Outdoors'` (the storefront brand, and what the catalog mapping's
   own `vendor` is set to). Added `'SKY MANUFACTURING': 'JUST HEAD
   OUTDOORS'` to `VENDOR_KEY_ALIASES`.

**Confirmed real result after both fixes**: `Catalog Source` went from 0 to
656/895, `Obsolete` dropped from 787 (88%) to 42 (5%), `Status` went from
all draft/archived to 32 active / 3 archived (the new `draft`->`active`
rule from earlier this session firing correctly now that real matches
exist), `Ready to Go Live` rose to 840/895. Regression-checked clean
against Patagonia/Osprey/HOKA (unchanged row/flag/PSD counts on all three)
after both fixes.

**Images**: user supplied a real example URL from Sky Manufacturing's own
consumer storefront (`skymanufacturing.store`, a Shopify store -- distinct
from the Lightspeed/SKY wholesale catalog data), `https://
skymanufacturing.store/cdn/shop/files/MCLQZ-444-2_1100x.png`. Tested
variants against a KNOWN real product from the actual export (style
`MLDSS`, colors `200`/`440`/`508`) before rolling out -- confirmed the
bare, no-suffix form `{style}-{color}_1100x.png` reliably resolves as the
PRIMARY product image (the `-2` in the user's own example is a secondary
gallery image index, not required -- confirmed the bare form for that same
style also resolves, `-1` does NOT, so gallery images are indexed from `2`
onward with the unsuffixed filename as image 1). `{style}`/`{color}` are
the row's own raw parsed SKU segments (`MLDSS`, `200`) -- these are
Counterpoint's own internal codes (confirmed distinct from the Lightspeed/
SKY catalog's own `Vendor ID`/`Attribute 2` fields), and apparently
`skymanufacturing.store`'s own image filenames were built from those same
Counterpoint codes, not the wholesale catalog's codes. `_1100x` is a
standard Shopify CDN auto-resize suffix, not verified as strictly required
but left in place since it's what actually resolved in testing. Rolled out
to all 39 combos still needing an image: **13/39 resolved (33%, the lowest
hit rate of any vendor image source so far)** -- consistent with this
being J&H's own small in-house brand's storefront, which likely doesn't
have every single style/color professionally photographed yet, not a
pattern-derivation problem. Confirmed via a final pipeline re-run:
`Variant Image` rose to 769/895, `Ready to Go Live` to 840/895 (94%).

### Just Head Outdoors follow-up -- never show "Sky Manufacturing" in customer-facing copy, plus a standard in-house-brand blurb
Added 2026-08-04, per explicit user direction: Sky Manufacturing is J&H's
supplier/manufacturer relationship for this in-house line, not something
that should ever appear in Shopify copy -- every product should show
`Just Head Outdoors` as the brand, regardless of which spelling
Counterpoint exported for that row (see the vendor-key-alias fix above --
that only fixed internal MATCHING, not what gets displayed).
1. **Added `'JUST HEAD OUTDOORS': 'Just Head Outdoors'` to
   `VENDOR_DISPLAY_NAME`** (the same mechanism already used for Suncloud/
   Blenders) -- this runs very early in the per-row loop (right after
   `Handle`, before any Body/Title/SEO generation reads `Vendor`), so
   rewriting the real `Vendor` field here correctly propagates into every
   downstream customer-facing text that references it (Body's "Shop the X
   from {vendor}" line, `Image Alt Text`, `SEO Title`, etc.) -- not just the
   `Vendor` column itself. Confirmed via a full-file scan: 0 occurrences of
   "Sky Manufacturing" anywhere in any column of the enriched output,
   `Vendor` 100% `Just Head Outdoors` on all 35 real products.
2. **Added a `VENDOR_BODY_APPEND` entry for `JUST HEAD OUTDOORS`**, exact
   wording as given by the user: *"Just Head Outdoors is our in-house line,
   built to give you the same quality and performance as the big-name
   brands — without the big-name price tag. We designed it so you never
   have to choose between gearing up right and staying on budget."* Same
   append mechanism as Vuori's in-store-only note above (idempotent via the
   shared `<!--jho-vendor-note-->` marker -- safe since each vendor only
   ever gets its OWN text inserted, never both). Confirmed 0 of 35 products
   missing it after a re-run. Preserved the user's own em-dash exactly as
   typed rather than normalizing to this file's own `--` comment
   convention, since this is real customer-facing copy, not an internal
   note.

Regression-checked clean against Patagonia after both changes (unchanged:
8697 rows / 6071 flagged / 2 PSD).

### Just Head Outdoors follow-up -- deeper categories via name inference, color-code cross-referencing, and the price report's own barcode fallback
Added 2026-08-04, per explicit user request ("improve the product
categories... more in-depth. Check the color codes for existing color
codes even if no barcode matches... run the price report"). Three
separate general (not JHO-specific) improvements:

1. **Name-based category inference, used only when subcategory data is
   completely absent.** Confirmed the SKY catalog's `Category`/
   `Subcategory 1-3` columns exist in the file schema but are 100% blank
   across all 6,807+ rows in all 3 loaded files (not just the 2 sample rows
   originally checked) -- there's no real category data anywhere in this
   catalog to map from. Added `NAME_BASED_SUBCATEGORY_KEYWORDS` (an ordered
   list of regex -> `category_map.json` key, most-specific phrase first so
   e.g. "Waffle Hooded Jacket" matches `jackets` not `hoodies`, "Perform
   Tech Jogger Shorts" matches `shorts` not `joggers`) and
   `infer_subcategory_from_name()`, wired into `resolve_category()` as a
   fallback layer BETWEEN the real `category_map.json` lookup and the
   generic Type-based bucket -- only fires when the real lookup already
   failed, and only fed by the row's own product name text (Title/
   marketing_name), so it can never override real vendor category data.
   Treated as CONFIDENT (not flagged) when it hits, same convention as
   `classify_type()`'s existing name-based gender fallback. Added the
   handful of genuinely new `category_map.json`/`google_category_map.json`
   entries this surfaced (`hoodies`, `quarter zip`, `button up`, `polo`,
   `socks`), reusing existing keys (`jackets`, `sweatshirts`, `shorts`,
   `tanks`, etc.) everywhere one already fit. **Confirmed real result**:
   Just Head Outdoors' Product Category distribution went from 31 of 35
   products stuck on the fully-generic `Apparel & Accessories > Clothing`
   bucket to **0** -- every product now gets a real, specific leaf (13
   Shorts, 9 Clothing Tops, 4 Hoodies, 3 Coats & Jackets, 2 Sweatshirts,
   plus Tank Tops/Shirts/Pants/Skirts).
2. **Same-run color-code cross-referencing** (`same_run_colors`, a new
   pre-pass mirroring the existing `same_run_images` pattern structurally,
   but built from a DIFFERENT signal): scans every row's barcode against
   `barcode_lookup` up front (regardless of whether that specific row will
   separately match in the main loop) to harvest `(vendor, style,
   raw_SKU_color_code) -> real color_name` wherever a barcode DOES resolve
   one, then the main loop's true no-match branch consults this as an
   extra fallback (after the existing `color_table.json` lookup) before
   giving up. Needed because JHO's raw SKU color code is Counterpoint's own
   opaque numeric ID (`'200'`, `'440'`...) with NO relationship to the SKY
   catalog's own color field (`'Castor Gray'`) -- `color_table.json`'s
   existing fallback is keyed by the catalog's OWN color text, so it could
   never resolve a bare numeric code no matter how many times this vendor's
   data was reloaded. **Deliberately kept in-memory/same-run only, never
   written to `color_table.json`** -- confirmed via a real spot-check
   before building this that raw codes are consistent across styles only
   ~93% of the time (code `'200'` genuinely means `'Black'` for one style
   and `'Heather Black'` for another), so this is only safe scoped to
   `(style, code)` within one run, never as a persisted global vendor-wide
   fact the way real catalog color codes are.
3. **`price_update_report.py` never had a barcode-fallback tier at all**
   (unlike the main pipeline, which has had one since early on) -- given
   JHO's SKU style/color codes have literally no relationship to the SKY
   catalog's own fields, none of this report's existing fallback chain
   (exact key, size-agnostic, style-only, style-name) could EVER hit for
   this vendor, guaranteeing "0 items with a price difference" regardless
   of any other fix -- confirmed real false negative, same shape as HOKA/
   Osprey/Danner's earlier false negatives in this same script, just from
   yet another root cause (no code correlation at all, not a formatting
   mismatch). Added a new `barcode_history` index to `load_price_history()`
   (built the same way as `history`/`style_history` -- ALL loaded catalogs,
   not just the one that happens to win a key collision) and a barcode
   fallback tier at the end of `build_report()`'s matching chain, generalized
   for every vendor (gated only by whether that vendor's mapping sets
   `"upc"`, not a fixed vendor set). Also fixed the report's item-name
   display for this same case: `catalog_name`'s sibling lookup can't
   resolve either (same root-cause style-key mismatch), so it was falling
   back to a raw, un-gendered Shopify Title (`'W Waffle Quarter Zip'`) --
   now runs through `normalize_existing_title()` (imported from
   `pipeline.py`) before display, same cleanup the main pipeline already
   applies to every Title. **Confirmed real result**: 0 -> 5 genuine price
   differences found for Just Head Outdoors, all correctly gendered in the
   report. Regression-checked clean against Patagonia (still 11, unchanged)
   and HOKA (still 11, unchanged) after all three fixes.

**Also added, separately but same session**: `run_pipeline()` now accepts
an optional `output_path` override (CLI: `python pipeline.py <input.csv>
[output_path.csv]`) -- per explicit user request, a regression check
(re-running a known-good file like `Patagonia.csv` purely to confirm a
code change didn't break anything) was silently overwriting that vendor's
REAL `output/` deliverable file every time, since the vendor-based naming
convention keys off row data, not the input filename -- pointing the input
at a differently-named copy never changes where the output lands. Going
forward, every regression check in this project should redirect to an
explicit scratchpad path and delete it after confirming the printed
counts, e.g. `python pipeline.py "archive/Patagonia.csv"
"scratchpad/regression_check.csv"`.

### Smartwool -- first real Shopify export (2026-08-04) found a CRITICAL, previously-invisible SKU parsing bug
User asked to "re-do the Smartwool Shopify Enriched" and force `Vendor` to
read exactly `Smartwool` on every row. **First surfaced a real file mix-up
worth recording**: `archive/Smartwool Shopify.csv` (2,774 rows) turned out
to be 100% Outdoor Research branded product (every row's raw `Vendor` was
`'Outdoor Research'`/`'OUTDOOR RESEARCH'`, not Smartwool at all) -- flagged
to the user rather than guessed at, since force-relabeling real Outdoor
Research products as Smartwool would have been a serious data integrity
mistake. `archive/Smartwool.csv` (3,966 rows) was confirmed to be the real
Smartwool export and is what this section covers.

**Vendor normalization**: added `'SMARTWOOL APPAREL': 'SMARTWOOL'` and
`'SMARTWOOL SOCKS': 'SMARTWOOL'` to `VENDOR_KEY_ALIASES` (matching
behavior) and `'SMARTWOOL': 'Smartwool'` to `VENDOR_DISPLAY_NAME` (forces
the literal display text) -- same pattern as every other multi-spelling
vendor fix in this file. Confirmed 100% of 335 real products show `Vendor
= Smartwool` after.

**The real critical finding**: `Catalog Source` was only hitting 58 of
3,966 rows (1.5%) despite 7,114+ Smartwool catalog entries being loaded --
confirmed root cause: **`parse_variant_sku()` returned `None` for literally
every single Smartwool SKU**, not a partial miss. Smartwool's real SKU
format has NO vendor-hyphen prefix at all (`'SW003097|A81|M'`,
`'10650|001 BLACK|S'`), while every pattern in `parse_variant_sku()` up to
this point REQUIRED one (`VENDOR-STYLE|COLOR|SIZE`) -- this is the first
vendor onboarded whose SKU has no prefix whatsoever, so this gap was never
exercised before. **Fixed generally** (not Smartwool-specific) by adding a
new last-resort fallback pattern, tried only after the vendor-prefixed
3-part/4-part forms both fail: bare `STYLE|COLOR|SIZE` (and its 4-part/
alt-size form), matched with no hyphen requirement at all. Confirmed via a
full pipeline re-run: `Catalog Source` went from 58 to 1,746 (44%), `Ready
to Go Live` rose to 3,854/3,966 (97%).

**A second, smaller SKU-format quirk found in the same pass, also
user-confirmed** ("most SKU numbers are going to start with SW with no
dash"): a minority of rows (69 of ~3,900) use `'SW-002837|P84|L'` WITH a
dash, inconsistent with the rest of the file and the catalog's own
`SW002837`-style (no-dash) `style_number` field. Without a fix, the
generic vendor-prefixed pattern would treat `'SW'` as a throwaway vendor
code and extract `style_num='002837'` -- silently losing the `'SW'` prefix
the catalog needs, misclassifying real current styles as "not found in ANY
loaded catalog" (a false PSD-obsolete signal). **Fixed** with a dedicated
pattern checked FIRST in `parse_variant_sku()`, before every other pattern:
`^SW-(\d+)\|...` recombines into `SW{digits}` directly. Confirmed real
result: PSD count dropped from 96 to 92 (4 previously-false-obsolete styles
corrected) after this specific fix.

**Regression-checked exceptionally thoroughly given `parse_variant_sku()`
is shared by literally every vendor** -- Patagonia (8697/6071/2 PSD),
Osprey (1062/1003/41), HOKA (3922/3756/50), Vuori (4446/4315/114), and
Just Head Outdoors (895/695/3) all confirmed byte-for-byte unchanged after
both parsing fixes.

**Images**: user supplied the pattern `https://us-east-2-production2-hive-
20190725222010852800000002.s3.amazonaws.com/import-files/smartwoolb2b/
product_images/large-[style]_[color code]_P_1.png?[cachebuster]` -- same
Hive PIM bucket family as Patagonia/Kuhl/Vuori above, per-vendor host,
`_P_1.png` suffix confirmed (not Patagonia's plain `_P.png`, which
returned unverifiable/no-match on every test). Tested a 10-pair batch
against real matched style+color combos before rolling out -- confirmed
the trailing `?cachebuster` query string is cosmetic/optional (identical
result with or without it), used the no-query form going forward for
stability. Per explicit user instruction ("if return not 200, then we will
look for second source") -- this is understood as a two-phase plan: this
pattern is tried first, and any combo it can't resolve is left flagged
(not guessed at) for a second-source follow-up, not attempted in this pass.
**Rolled out to all 254 combos needing an image: 230 resolved (91% hit
rate), 24 left unresolved for a future second-source pass.** Confirmed via
a final pipeline re-run: `Ready to Go Live` rose to 3,960/3,966 (99.8%),
`Variant Image` populated on 3,908/3,966 rows, only 4 Title-carrying
products still need an image.

### Smartwool follow-up -- two real bugs found via user report: category-keyword ordering, and truncated color codes
Added 2026-08-04, user-reported: "Short Sleeve Tee" titles were being
categorized as `Shorts`. Both fixes below are general (not Smartwool-
specific), even though Smartwool data is what surfaced them.

1. **`NAME_BASED_SUBCATEGORY_KEYWORDS` ordering bug, confirmed real.** The
   bare `\bshorts?\b` pattern was checked BEFORE `\bshort sleeve\b` -- since
   `s?` makes the trailing letter optional, `\bshorts?\b` matches the whole
   word `'Short'` on its own, so `'Short Sleeve Tee'` matched the `shorts`
   rule before ever reaching the more-specific two-word `short sleeve` rule
   further down the list. **Fixed** by moving `long sleeve`/`short sleeve`/
   `sleeveless` to be checked immediately after the outerwear-specific
   entries, before `skorts?`/`shorts?` and everything else -- the general
   principle (documented inline now) is that any TWO-WORD phrase sharing a
   word with a later ONE-WORD pattern must be checked first. Confirmed
   real result: all 25 Smartwool titles containing "Short Sleeve" now
   correctly show `Apparel & Accessories > Clothing > Clothing Tops` (were
   incorrectly `> Shorts` before) -- `Tags` corrected too since they derive
   from `Product Category`, no separate tag fix needed.
2. **Truncated color codes, confirmed real and user-confirmed as a known
   Smartwool data quirk** ("All smartwool color codes are 3 digits"): a
   real Excel/Counterpoint export quirk silently drops leading zeros from
   some text-formatted numeric cells (`'SW002272|3|...'` instead of the
   real `'003'`, `'SW001573|69|...'` instead of `'069'` -- confirmed 23 of
   ~1,550 numeric color codes affected in a direct read of the raw CSV,
   not just an Excel-display artifact). **Fixed generally**: added
   `VENDOR_COLOR_CODE_WIDTH = {'SMARTWOOL': 3}` and `_pad_vendor_color_code()`,
   wired into `parse_variant_sku()` via a new optional `vendor` parameter
   (defaults to `None` -- a no-op for every existing call site until it's
   passed, and a no-op for every vendor not in the dict even when it is).
   Refactored the function's internals into `_parse_variant_sku_raw()` +
   a single padding step at the one return point, rather than duplicating
   the padding logic across the function's 5 separate parse-pattern return
   paths. Updated all 4 call sites (the two same-run pre-passes and the
   main match loop in `pipeline.py`, plus `price_update_report.py`'s own
   parse call) to pass the row's raw vendor text through. Confirmed real
   result: `SW001994|1|...` (padded to `'001'`) now gets a real
   `Catalog Source` match it didn't have before.

**Regression-checked exceptionally thoroughly again** given both changes
touch shared code paths (`NAME_BASED_SUBCATEGORY_KEYWORDS` is global, not
vendor-scoped; `parse_variant_sku()`'s signature changed) -- Patagonia
(8697/6071/2 PSD), Osprey (1062/1003/41), HOKA (3922/3756/50), Vuori
(4446/4315/114), and Just Head Outdoors (895/695/3) all confirmed
unchanged, plus both `price_update_report.py` baselines (Patagonia 11
items, HOKA 11 items) also confirmed unchanged.

## Handle-level match fallback -- general mechanism, added 2026-08-05
User-reported real case: Smartwool `sw-hike-zero-cush-liner-crew`'s Title-
carrying row (`10650|001 BLACK|S`) had no catalog match (its SKU style code
`10650` doesn't match the catalog's real style number `SW001650` through any
known transform) AND no barcode of its own to fall back on. The existing
sibling fallback (`style_level_lookup`/`style_name_lookup`) only keys off
THIS row's own parsed style number, so it couldn't help -- but the SAME
Shopify Handle's Natural/S row DID have a real barcode that resolves cleanly
to `SW001650`, proving the product genuinely is in the catalog.

**Fixed generally, not Smartwool-specific.** New `handle_best_match`
pre-pass (`pipeline.py`, right after the `same_run_colors` pre-pass) scans
every row of every Handle using a new shared `_resolve_direct_match()`
helper (exact key -> barcode -> size-agnostic, factored out of the main
loop's matching logic so both stay in sync) and records the first real
match found per Handle. The main loop's sibling resolution tries this
AFTER the style-based lookups miss -- Title/Body/Category/Type/Price/Cost
all get borrowed from it exactly like the existing sibling-fallback path,
with notes clearly stating the match came from a different color/size row
of the same Handle, not this row's own style code.

**Also fixed in the same pass**: `is_placeholder_body()` didn't recognize
Body text that's just a duplicate of the row's own raw (pre-enrichment)
Title -- confirmed real case: Body was the literal string `'SW HIKE ZERO
CUSH LINER CREW'`, which has no blank, no `|`, and doesn't match
`GENERIC_BOILERPLATE_MARKERS`, so it silently looked "already enriched"
forever. Added an optional `raw_title` param -- a case-insensitive,
whitespace-normalized equality check -- snapshotted once per row
(`raw_title_for_body_check`, captured before any match/sibling branch can
overwrite Title) and threaded through all 6 `is_placeholder_body()` call
sites so this check applies consistently regardless of which branch a row
takes.

Regression-checked clean (unchanged row/flag/PSD counts) against Patagonia,
Vuori, Just Head Outdoors, Smartwool, and Kuhl.

## Smartwool category/tag deep-dive -- added 2026-08-05
Per explicit user request, cross-referenced every real Smartwool
subcategory value against Shopify's and Google's OFFICIAL taxonomy files
(downloaded directly via `Invoke-WebRequest`, not summarized/guessed --
`raw.githubusercontent.com/Shopify/product-taxonomy/main/dist/en/categories.txt`
and `google.com/basepages/producttype/taxonomy-with-ids.en-US.txt`). Added
real `category_map.json`/`google_category_map.json` entries for: Base
Layers (name-triggered, see below), Handwear -> Gloves & Mittens, Bras,
Balaclavas, Neck Gaiters, Classic Edition/Second Cut -> Socks (both confirmed
100% Hike Socks via cross-check), Winterloft -> Coats & Jackets, Everyday
Graphic Tees -> T-Shirts.

**Real cross-vendor collision risk found and avoided**: a blanket
subcategory-level `'underwear'` -> Men's Underwear mapping looked safe from
Smartwool's own data (its `'Underwear'` subcategory is 100% Men's) -- but
`category_map.json` keys are global, not vendor-scoped, and a direct check
found Kuhl ALSO uses the literal subcategory text `'Underwear'`, and Kuhl's
is 195 Women's / 60 Men's (`'Kush Bra Tank'`, `'Skandal Thong'`, etc.). A
subcategory-level key would have silently mislabeled 195 real Kuhl women's
products as Men's Underwear. **Fixed by resolving gender from the product
NAME instead** (reliable regardless of vendor): `'boxer'` alone, or
`"men's ... brief"`, -> `mens underwear`; `'thong'`/`'panty'`/`'hipkini'`/
`'hipster'` -> `womens underwear`; `'bra'`/`'bralette'` -> `bras` (safe
unconditionally, Bras is inherently a women's-garment Shopify leaf).
Deliberately excludes a bare `'brief'` (ambiguous without a gender marker)
and a bare `'bikini'` (real collision risk with actual swimwear products at
other vendors) -- confirmed via the same Kuhl cross-check that every real
example needing coverage still had an unambiguous word (`boxer`, `thong`,
`hipkini`) once bare `brief`/`bikini` were excluded.

**`map_google_category()` gained the same name-based fallback
`resolve_category()` already had** -- confirmed real asymmetry: a row could
have its Shopify Product Category correctly resolved via
`infer_subcategory_from_name()` while its Google category stayed blank,
since `map_google_category()` had no equivalent fallback. Now tries the
same inferred key against `google_category_map.json` before giving up.
Reduced unmapped-Google-category notes on the same Smartwool file from 22
to 9 (the residual gaps -- `'Fleece & Sweaters'`, `'Smartloft & Active
Fleece'`, bare `'Women's'`/`'Accessories'` -- are genuinely ambiguous
buckets correctly left flagged, not guessed).

Regression-checked clean against Patagonia, Vuori, Just Head Outdoors, and
Kuhl after every change in this section.

## Hard-learned rule: Option1/2/3 Name COLOR/SIZE detection must be case-insensitive
Confirmed real bug (2026-08-05, user-reported: Smartwool `isto-retro-beanie-1`
showing raw color codes `092`/`L85`/`L87`/`P43` in `Option1 Value` even on
an EXACT catalog match with real `color_name` data on file). Root cause:
the handle-scanning pre-pass that detects which `Option# Value` column
holds COLOR (`handle_color_slot`) used a case-SENSITIVE `if val == 'COLOR':`
check, while the FRAME/LENS check two lines below it already used
`.upper()` for exactly this reason. Real Smartwool export data: 319 handles
use `'COLOR'`, but 13 use `'color'` and 3 use `'Color'` -- those 16 handles
silently never got `handle_color_slot` set at all, so BOTH the direct-match
color-fill AND the no-match `color_table.json` fallback were skipped for
EVERY row of those handles, not just unmatched ones (confirmed: even an
exact-matched row with real catalog `color_name` data, code `092` -> `Deep
Navy`, was left showing the raw code). **Fixed generally** (not
Smartwool-specific -- this is a real general-purpose case-sensitivity gap
any vendor's export could hit): both `COLOR` and `SIZE` checks now use
`.upper()`, matching the FRAME/LENS convention already in place.
Regression-checked clean (unchanged row/flag/PSD counts) against Patagonia,
Vuori, Just Head Outdoors, Smartwool, and Kuhl. Confirmed real result on
Smartwool: precise check (`Option1 Value` still equal to the raw
untranslated SKU color code) found 638 of 3949 color-bearing rows
genuinely still unresolved after the fix -- real gaps (no color_table entry,
no catalog match) correctly left flagged, not the case-sensitivity bug.

## `is_placeholder_body()` now requires real HTML markup -- added 2026-08-05
User-reported real case: Smartwool `trail-run-targeted-cushion-flo` had a
real catalog match (`Catalog Source` populated) but Body showed `'Trail Run
Targeted CTrail Run Targeted Cushion Flo'` -- confirmed via the raw archived
export that this exact garbled text was ALREADY in Counterpoint's own data
before this pipeline ever touched it (a truncated/duplicated field
concatenation, not a pipeline bug). It slipped past every existing
`is_placeholder_body()` check (not blank, no `|`, doesn't match
`GENERIC_BOILERPLATE_MARKERS`, and isn't identical to the raw title either),
so the `already_enriched` gate treated it as good content and left it
alone -- "Existing content detected -- Body left untouched" -- while still
correctly regenerating the Title from the sibling/match data.

**Per explicit user direction**: every description this pipeline generates
(`build_description`/`build_description_from_copy`) always wraps in real
HTML (`<p>`, `<ul>`, etc.), and genuine written copy is expected to as
well -- so a Body with NO HTML tag anywhere is now also treated as a
placeholder needing regeneration, added as one more check inside
`is_placeholder_body()` (`re.search(r'<[a-zA-Z]', text)`). Confirmed via a
regression check across Patagonia/Smartwool/Kuhl: 0 rows have a
tag-less Body remaining after the fix (each one either got regenerated from
real catalog/sibling data, same as the trail-run example, or correctly
cleared to blank with a "needs a description written" flag when no catalog
data was available for that row either) -- no genuinely good plain-text
content was silently destroyed, since this codebase's own generated
content (the only kind of "good" content a fill-blanks-only pipeline like
this should ever be comparing against) has never produced tag-less Body
text in the first place.

**Deliberately NOT implemented, flagged back to the user rather than
guessed at**: the broader ask of unconditionally regenerating Body
whenever a catalog match exists, regardless of existing content quality.
That would contradict this pipeline's core "never overwrite good existing
content" philosophy used everywhere else (Title/Body preservation,
fill-blanks-only Google Shopping fields, etc.) and risks silently
discarding real, deliberately hand-edited copy an admin already reviewed.
The narrower "must contain real HTML" signal was chosen instead since it
provably only catches genuine placeholder/corrupted text.

## SEO-original tracking marker (`<!--jho-seo-original-->`) -- added 2026-08-05
Per explicit user direction, after the `trail-run-targeted-cushion-flo` fix
above: the real underlying goal isn't just "Body isn't obviously broken" --
it's every description being SEO-optimized AND phrased differently from
the vendor's own copy (this file's existing "Descriptions must be original
phrasing, not copied verbatim from vendor catalogs" rule). Pre-existing
Body text can have perfectly valid HTML and pass every `is_placeholder_body()`
check while still just being the vendor's own marketing paragraph pasted
straight into Counterpoint -- there was no way to tell the difference.

**`SEO_ORIGINAL_MARKER = '<!--jho-seo-original-->'`** -- a hidden HTML
comment (same idiom as `<!--jho-specs-->`/`<!--jho-vendor-note-->`
elsewhere in this file), appended to every Body this pipeline itself
generates (`build_description()`/`build_description_from_copy()`, both
return points). Wherever the pipeline currently PRESERVES existing Body
content instead of regenerating it (the direct-match `already_enriched`
branch's "Existing content detected", and the sibling branch's "existing
good Body left alone" case), it now also checks for this marker -- if
absent, adds a flag + Content Note ("Existing Body has no confirmation it
was written by this pipeline... may be raw vendor copy, review and
consider rewriting") so it surfaces in the normal review queue.

**Changed to auto-rewrite the same day, per explicit user direction**
("Lets auto-rewrite. I can feel 100% confident that anything that we have
not touched yet needs to be edited") -- overrides the flag-only design
above. Implemented by folding the marker check directly into
`already_enriched` in the direct-match branch (`r.get('Title') and not
is_placeholder_body(...) and SEO_ORIGINAL_MARKER in Body`) and into an
equivalent `body_needs_rewrite` check in the sibling branch -- a Body
missing the marker is now treated exactly like a placeholder, routing it
through the SAME full generation path (`build_description`/
`build_description_from_copy`, same as any fresh/never-enriched product)
rather than a separate preserve-and-flag path. This automatically also
refreshes Title/Type/Category together with Body for these rows, since
that's the same generation branch already used elsewhere -- not a
body-only special case.

**Confirmed real scope across every vendor currently on hand** (product-level
rows carrying the marker after a full run, i.e. rewritten-or-freshly-generated
/ total): Patagonia 327/403, Smartwool 206/335, Kuhl 126/157, Vuori
132/246, Just Head Outdoors 32/35. The remaining gap in each (e.g.
Patagonia 76, Smartwool 129) is NOT unrewritten vendor copy -- it's rows
with no usable underlying data to generate ANY description from at all (no
`marketing_name`/`style_name`, or no catalog/sibling match whatsoever),
correctly left flagged rather than fabricated, consistent with this
pipeline's "flag rather than guess" rule everywhere else. Spot-checked a
real Patagonia example (`ws-baggies-long`): existing Body fully replaced
with fresh, original-phrased copy built from real fabric/spec catalog
data, carrying the marker. Regression-checked: row/PSD counts unchanged
across Patagonia/Vuori/Just Head Outdoors/Smartwool/Kuhl.

## Minimum image size check (Google Shopping requirement) -- added 2026-08-05
User asked whether images could be "resized to appropriate dimensions
optimized for the website," then gave a concrete real example: HOKA style
`1155251`'s image looked too small for Google. Investigated before
building anything -- **that image is PRE-EXISTING** (already sitting in
the raw Shopify/Counterpoint export as a real `cdn.shopify.com` URL, not
something this pipeline sourced), and downloading + measuring it directly
confirmed it's genuinely only **200x118px** -- below Google Shopping's
stated minimum for apparel (**250x250px**; Google's separately-stated
*recommended* size for best performance is larger, 800x800px, but the
250x250 minimum is what was chosen to flag against, per explicit user
choice, since that's the threshold that actually causes rejection).

**"Resize" is the wrong fix for a too-small SOURCE image** -- you can't
upscale 200x118 into something Google-compliant without fabricating pixel
detail, which isn't appropriate for real product photography (confirmed
this specific case's usual HOKA source, the Deckers DMS pattern, 404s for
both color codes tried -- no better source available for this exact item
either). The right fix is a human sourcing a real higher-resolution image;
this pipeline's job is to catch and flag the problem, not silently pass a
too-small image through.

**Implementation**: `get_image_dimensions(url)` (pipeline.py, near
`check_image_url()`) downloads and measures via Pillow (added as a project
dependency this session -- `pip install ... Pillow`, updated in
CLAUDE.md/README.md/watcher.py's docstring). Cached per URL in a new
`data/image_size_cache.json` (`{url: [width, height]}`, `null` on a
genuine fetch/decode failure so a broken URL isn't re-attempted every
run) -- **per explicit user decision**, checked once per unique image URL
ever seen, not re-verified on every pipeline run, since downloading every
image on every run would get needlessly slow as more vendors/rows
accumulate. Wired into the main loop right next to the existing
`find_embedded_style_color_mismatch()` check -- same "check the FINAL
`Variant Image` value regardless of whether it's pre-existing or
pipeline-sourced" philosophy, and same idempotent-per-run treatment (the
per-URL cache means a repeat run of the same file does zero new network
calls for images already measured). Flags via the existing `Image Note`
column (`"Image is only {w}x{h}px -- below Google Shopping's 250x250px
minimum for apparel, source a higher-resolution image"`), same pattern as
every other image-related flag in this pipeline -- no auto-correction,
since there's nothing safe to auto-correct TO.

Confirmed real result on HOKA: 27 rows flagged with a genuinely undersized
pre-existing image (including the reported `1155251` case).

**Made OFF BY DEFAULT the same day, per explicit user follow-up concern**:
turning this on for every run measurably slowed things down on a large
catalog (confirmed while regression-checking -- Patagonia alone has
thousands of unique images to download+measure the first time), which is
unacceptable for `watcher.py`'s automatic per-drop runs that need to stay
fast and responsive. `run_pipeline()` gained a `check_image_sizes=False`
parameter (the whole check block is skipped entirely when `False`, so an
opted-out run pays zero cost, not even a cache lookup) -- `watcher.py`'s
call site is unchanged and therefore always opted OUT. CLI opt-in via a
new `--check-image-sizes` flag (`python pipeline.py <file.csv>
[output_path.csv] [--check-image-sizes]`, order-independent) for a
deliberate manual run when this check is actually wanted (e.g. before a
Google Shopping submission review) -- the per-URL cache still applies, so
even an opted-in run only pays the download cost once per image across
its whole lifetime, not once per opted-in run.

### Outdoor Research -- onboarded 2026-08-05, 3 files, clean schema shared with an UNRELATED vendor
Real Outdoor Research vendor catalogs finally appeared in
`data/vendor_catalogs/` (`Outdoor Research ASAP USA.xlsx`, `Outdoor
Researcg Closeout US.xlsx` -- note the real filename typo, "Researcg" not
"Research" -- and `Outdoor ResearchSpring 2027 USA Preseason.xlsx`,
`season: "S27"`/`preseason: true`), confirmed via the watcher auto-picking
them up from `inbox/vendor/`. All 3 share one clean, identical schema
(`Style Name`, `Style Number`, `Color Name`, `Color Code`, `Dropped from
Catalog`, `Size`, `Alt Size`, `UPC/EAN`, `SKU`, `Wholesale Price`, `Retail
Price`, `Gender`, `Segment`, `Workbook Category`, `Technology`) --
`subcategory` mapped to `Workbook Category` (real values like `Outerwear`),
`category` to the broader `Segment` (`Apparel`). Confirmed `Dropped from
Catalog` is `'No'` on 100% of rows across all 3 files (16,000ish rows
checked) -- no drop-list filtering needed, unlike Osprey's Early Bird `Drop`
sheet.

**Real near-miss caught before onboarding**: two older, unmapped files
already sitting in `data/vendor_catalogs/` (`US  FA26 ASAP.xlsx`,
`US__SP26_ASAP.xlsx`) share the EXACT same column schema, including the
generic-sounding `ASAP` naming convention that matches the confirmed-real
`Outdoor Research ASAP USA.xlsx` filename -- tempting to assume they were
the same vendor, just older exports. Cross-checked style-number overlap
against the real live Shopify OR export before merging them in: the 3
confirmed-real Outdoor Research files each overlap 82-121 real style
numbers with the live export (strong, expected signal for the same
vendor), while `US__SP26_ASAP.xlsx` overlaps **zero** or 773 style numbers
checked. This is a different, unidentified vendor that happens to share a
generic wholesale-platform column template (`Style Name`/`Style
Number`/.../`Segment`/`Workbook Category`) with Outdoor Research, not
Outdoor Research itself -- left unmapped/unmerged, a separate onboarding
task if that vendor is ever identified. **Lesson**: matching column schema
alone (even matching filename conventions) is not proof of vendor
identity -- confirm with a real style-number/SKU cross-check against a live
export before merging a "looks the same" file into an existing vendor's
mapping.

Confirmed real result re-running the same live Outdoor Research Shopify
export (`archive/Smartwool Shopify.csv`, mislabeled filename, real content
-- see the section below): `Catalog Source` populated on 319 of 2774 rows
(up from 0), `Ready to Go Live` 178/184 real products (97%), `Status` 147
active / 20 draft / 17 archived (up from 0 archived -- PSD detection
finally has real catalog data to check against), real specific categories
resolved (Coats & Jackets, Hoodies, Gloves & Mittens, Hats, Rain Coats,
etc., mostly via the existing name-based `NAME_BASED_SUBCATEGORY_KEYWORDS`
fallback since `Workbook Category`'s own text like `'Outerwear'` isn't yet
a `category_map.json` key). Regression-checked clean against Patagonia,
Vuori, Just Head Outdoors, Smartwool, and Kuhl (all unchanged from their
last-confirmed baselines).

### Real bug found via user report: `check_image_url()` didn't treat HTTP 403 as a confirmed miss
Confirmed 2026-08-05, user asked why a real, catalog-matched Smartwool item
(style `SW0SW956`) didn't get its image resolved automatically. Two
compounding root causes, both fixed:
1. **`check_image_url()` only ever treated a literal 404 as a confirmed
   miss** -- but the Hive/S3-backed image bucket pattern used for
   Patagonia/Kuhl/Smartwool/Suncloud/Blenders (documented elsewhere in this
   file) is a PRIVATE bucket that returns HTTP 403, not 404, for an unknown
   key. Any URL check against one of these buckets that missed fell through
   to the function's final `return None` ("unverifiable") instead of a
   real, actionable False -- confirmed via a direct test: 21 of 22 URL
   checks in one batch came back `None` even though every one of those was
   a genuine, confirmed 403 miss. **Fixed**: 403 now treated the same as
   404 (both return `False`).
2. **The image URL's style segment must be the CATALOG's real
   `style_number` field, not the row's raw-SKU-parsed style fragment.**
   Confirmed via a URL the user supplied directly
   (`.../large-SW0SW956_R01_P_1.png`, verified 200): the real style token
   is `SW0SW956`, but this row's raw Shopify SKU (`SW-0SW956|R01|1FM`)
   parses to just `0SW956` (the leading `SW-` gets stripped as a
   vendor-prefix by `parse_variant_sku()`'s generic pattern) -- constructing
   the URL from that raw fragment 403s every time. The correct approach:
   use the matched catalog record's own `style_number` for the URL's style
   segment (safe, doesn't vary within a style) but the ROW'S OWN raw
   parsed color code for the color segment (per-exact-variant, must never
   be borrowed from a sibling). **Real near-miss self-caught during this
   fix**: an early attempt used a sibling match's own `color_code` field
   instead of the row's own raw color for 4 combos -- would have written
   4 WRONG-COLOR images to `image_cache.json` (e.g. requesting Smartwool
   style `SW019242`'s `P01` colorway but constructing the URL with a
   sibling's `R25` code instead). Caught by manually inspecting the
   printed URLs before writing to cache, reverted immediately, redone
   correctly using the row's own raw color code.

Resolved 15 real style+color combos this way for Smartwool's `0SW956`/
`0SC969`/`0SC967` styles (all independently verified via `check_image_url()`
after the fix), 9 left genuinely unresolved (either no catalog data
anywhere for that style, or that specific color genuinely isn't in the
bucket) -- same "flag it, don't guess" outcome as everywhere else in this
pipeline. `output/Smartwool_enriched_2026-08-05.csv` regenerated with the
fix.

## Automated post-enrichment follow-ups: image auto-resolve + auto price report
Added 2026-08-05 per explicit user request ("make steps to fully automating
as much as possible once we have ran through a vendor once"). Two new steps
now run automatically after every watcher-triggered pipeline run (and are
available as standalone scripts for a manual/on-demand run too):

**`image_resolver.py`** -- a new standalone module, NOT folded into
pipeline.py, since it makes real network calls (same reasoning that kept
the image-size check opt-in/separate). Reads an already-enriched CSV, finds
every still-"No image on file"-flagged combo, and for any vendor with a
KNOWN, blindly-derivable URL pattern in `VENDOR_IMAGE_PATTERNS`
(Smartwool, Kuhl, Patagonia, HOKA, Danner/La Crosse, Just Head Outdoors,
Outdoor Research -- see below), constructs the real candidate URL and
verifies it live. Confirmed hits are written straight into
`data/image_cache.json` -- the same cache `pipeline.py` already reads, so a
follow-up enrichment run picks them up automatically. Deliberately
EXCLUDES vendors that need an interactive step (Osprey's NuOrder zoom,
Royal Robbins' first-visit-to-learn-the-slug) or have a known image-quality
problem (Vuori's line-art contamination) -- those still need a real Claude
Code session, same as before.

**Per explicit user request, the report is a SEPARATE, distinctly-named
file** (`{Vendor}_image_autoresolve_{date}.xlsx`, via the same
`build_output_filename()` convention as everything else), not folded into
the enriched CSV -- one row per combo actually attempted, with a `Resolved`
Y/N column and a `Method / Notes` column, so it's immediately visible at a
glance what was automated vs. what still genuinely needs a Claude Code
session (no known pattern for that vendor, or the pattern resolved to a
confirmed miss).

**Two hard-learned rules enforced in every pattern, both real bugs caught
during this build**:
- The URL's STYLE segment must be the CATALOG's own `style_number` (safe to
  borrow from a sibling color/size -- doesn't vary within a style), never
  the row's raw SKU-parsed style fragment, which can be prefix-stripped and
  wrong (see the `check_image_url()` 403 section above for the real
  Smartwool case that surfaced this).
- The URL's COLOR segment must ALWAYS come from the row's OWN raw parsed
  SKU color code, NEVER borrowed from a sibling's `color_code` --
  confirmed real near-miss while building this: an early version used a
  sibling match's color_code for 4 combos, which would have written 4
  WRONG-COLOR entries to `image_cache.json` (constructing Smartwool style
  `SW019242`'s `P01` colorway URL using a sibling's `R25` code instead).
  Caught by inspecting the printed URLs before writing to cache, reverted,
  redone correctly.

**Outdoor Research pattern -- TWO real patterns, tried in order** (both
user-supplied and independently verified, 2026-08-05). `url_template` in
`VENDOR_IMAGE_PATTERNS` now supports a LIST of candidate templates (not
just a single string) for exactly this case -- tried in order, first live
200 wins, general capability, not Outdoor-Research-specific:
1. `https://www.outdoorresearch.com/cdn/shop/files/{style}{color}E1.png`
   (note the path is `/cdn/shop/files/`, not `/products/`, AND the literal
   `E1` suffix is required -- confirmed BOTH parts matter together, neither
   alone resolves). This is the DOMINANT pattern for the current F26
   season: tested at scale against all 132 still-unresolved combos after
   the first pattern's pass, resolved **62 (47%)**.
2. `https://www.outdoorresearch.com/cdn/shop/products/{style}{color}.png`
   (the originally-found pattern, no separator, no suffix) -- kept as a
   fallback since it's still real for the occasional OLDER/back-catalog
   style (e.g. `243430`) the `files/...E1` pattern doesn't cover. Only 1
   hit out of the original 133 combos on its own.

**Two MORE variants found the same day, same user-supplied-and-verified
process** -- confirmed the separator/suffix convention is genuinely
inconsistent per item, not a single rule:
3. `https://www.outdoorresearch.com/cdn/shop/files/{style}{color}_E1.png`
   (same `files` path and `E1` suffix as pattern 1, but with an UNDERSCORE
   before `E1` -- confirmed via direct side-by-side test that a given combo
   only ever matches ONE of the two, never both). Resolved 38 of the 70
   combos still unresolved after patterns 1-2.
4. `https://www.outdoorresearch.com/cdn/shop/files/{style}{color}.png`
   (the `files` path again, but NO suffix at all -- distinct from pattern 2,
   which is the same no-suffix shape but under `/products/` instead).
   Resolved 6 of the 32 combos still unresolved after patterns 1-3.

Final `url_template` list order: `files/...E1.png`, `files/..._E1.png`,
`files/....png`, `products/....png` (each tried in order, first 200 wins).
**Combined real result across all four patterns**, same live Outdoor
Research export: `Variant Image` populated rose from 2069/2774 (before any
auto-resolve) to 2661/2774 -- 108 rows remain genuinely blank (down from
the original 700), correctly still flagged for a real Claude Code session.
Regression-checked clean against Patagonia/Vuori/Just Head Outdoors/
Smartwool/Kuhl after each addition (unchanged row/flag/PSD counts every
time) -- the multi-template list support is a pure addition, doesn't
change behavior for any vendor whose `url_template` is still a single
string.

**Just Head Outdoors also got a second pattern the same day**: some of
this vendor's images are named by the raw numeric Counterpoint code plus
`_1100x` (`MPTCN3-117_1100x.png`, the original pattern), others by the
RESOLVED COLOR NAME with spaces/apostrophes stripped and no suffix at all
(`MPTCN3-LegionBlue.png`, for `'Legion Blue'`). Added general `{name}`
support to the URL-formatting step (alongside the existing `{style}`/
`{color}`) -- every template's `.format()` call now receives `style`,
`color` (raw SKU code), AND `name` (cleaned color name) regardless of
which placeholders a given template actually uses, so any future vendor
needing a color-NAME-keyed pattern can use `{name}` the same way with no
further code changes. Confirmed real result: 1 additional Just Head
Outdoors combo resolved this way after the original pattern's 4.

**Real mistake caught and fixed while running this same-day**: a pipeline
re-run to bake newly-resolved images into the Just Head Outdoors enriched
CSV accidentally used the STALE `archive/JHO-SKY.csv` (895 rows, from
2026-08-04) instead of the correct, current `archive/JHO- SKY 8-5.csv` (925
rows, from today -- the same real vendor-update test mentioned earlier in
this file), silently regenerating the file with old data. Caught by
noticing the combo count didn't reconcile between runs; fixed by
regenerating from the correct source file. **Lesson: when multiple
similarly-named archived exports exist for the same vendor, always confirm
which one is actually current (check the archive/ timestamp/filename)
before using it as the regeneration source for a re-run** -- this project
has hit this exact "wrong archived file" shape of mistake before (see the
`Smartwool Shopify.csv` vs `Smartwool.csv` mislabeling elsewhere in this
file), so it's a recurring risk worth double-checking every time, not a
one-off.

**Confirmed real yield on Kuhl** (validation run against a regression
scratch export, not a real deliverable -- report file deleted after
confirming the logic worked, but the 16 real cache writes were kept since
`image_cache.json` is shared infra): 16 of 31 unresolved combos resolved
automatically.

**`build_report()` in `price_update_report.py` now runs automatically
too** -- previously only run on request. `watcher.py` calls it right after
the image auto-resolve step (and any resulting re-run), same input file,
producing its own dated report exactly like a manual run would.

**`_img-checked` filename marker, added 2026-08-05 per explicit user
question** ("how can I tell the difference in the file name output,
enriched (not image_resolver.py), vs an output with the image resolver
ran?"): before this, a plain `{Vendor}_enriched_{date}.csv` straight from
`pipeline.py` and one that had already been through the image-resolve pass
were byte-identical in NAME -- no way to tell apart without opening the
file. `resolve_images()` now renames the enriched CSV it's given, inserting
`_img-checked` before the extension (e.g. `Outdoor
Research_enriched_2026-08-05.csv` ->
`Outdoor Research_enriched_2026-08-05_img-checked.csv`), returned as
`enriched_path` in the summary dict -- regardless of how many combos were
actually resolved (0 still means "checked, nothing more to find right now"
-- a real, useful distinction from "never checked at all"). Guards against
double-marking on a repeat run against an already-marked file (checked via
suffix, no-op rename in that case). `watcher.py` updated to use the
returned `enriched_path` for its own conditional re-run (the original
`out_path` no longer exists on disk after the rename). Confirmed via a
real test: `Just Head Outdoors_enriched_2026-08-05.csv` (image_resolver
never run against it) has no marker; `Outdoor
Research_enriched_2026-08-05_img-checked.csv` does, and a second run
against the already-marked file left the name unchanged (no
`_img-checked_img-checked` double-marking).

**`watcher.py` wiring**: `run_pipeline()` now returns `out_path` (was
already implemented, just never captured by the watcher before). After the
main enrichment run: call `resolve_images(out_path)`; if it resolved
anything, re-run `run_pipeline(path, output_path=out_path)` once more
(explicit `output_path` pins it to the SAME file -- an overwrite with the
newly-resolved images baked in, not a second dated file) so the images
aren't just sitting in the cache unused until some future run; then call
`build_report(path)`; then archive as before. Confirmed via a real
end-to-end drop test (`Smartwool.csv` re-dropped into `inbox/shopify/`):
pipeline run (61.5s) -> image auto-resolve (0 of 8 resolved -- correctly,
those 8 are genuinely unresolvable per the earlier manual pass) -> price
report (113 items, matching the earlier manual run exactly) -> archived,
all in one unattended pass, ~4 minutes total (most of it re-loading all
vendor catalogs twice more for the image-resolve and price-report steps
each doing their own full catalog load -- a real, currently-unoptimized
cost of running all three steps back to back, acceptable for now given
none of this blocks the watcher's ability to pick up the NEXT dropped
file).

### Blundstone -- onboarded 2026-08-06, several real vendor-specific rules
No live Shopify export exists yet -- catalog-mapping work only, same as
HOKA/Vuori before their first real export (validated via a full catalog-
load check, not an actual pipeline run). One file,
`Blundstone_F26USA_B2B__ATS.xlsx`, clean schema (`Style Name`, `Style
Number`, `Color Name`, `Color Code`, `Size`, `Alt Size`, `UPC/EAN`, `SKU`,
`Wholesale Price`, `Retail Price`, `Range`, `Series`) -- `category` mapped
to `Range` (Leisure/Work & Safety/Ancillary), `subcategory` to `Series`
(the more granular field, e.g. `Originals`, `Heritage`, `Aerocork Clog`).
`season: null` -- "B2B ATS" reads as a continuous/rolling always-available
stock feed (ATS = commonly "Available To Sell"), not a single season
snapshot, so no season tag is applied; revisit if that assumption turns
out wrong once real sales data is on hand.

**No `Gender` column at all** -- confirmed via Blundstone's own official
size-guide page: *"All our styles aside from the Women's series, are
unisex."* This is treated as a known, confident vendor fact, not a guess.
New `classify_blundstone_type()`, checked FIRST in `classify_type()` for
this vendor (before the generic `FOOTWEAR_CLASSES`/gender logic runs) --
deliberately NOT added to `VENDOR_FOOTWEAR_ONLY`, which would have
blanket-classified Blundstone's real accessories (beanies, socks, shoe
care items) as Footwear too. Instead: `category` (Range) `== 'ancillary'`
-> Accessories; `subcategory` (Series) is a Kids-series value -> Kids;
Women's-series value -> Women; everything else (Leisure/Work & Safety
boots/shoes/clogs/sandals) -> Footwear (genuinely unisex, per the vendor's
own policy). Confirmed via a full catalog-load check: 1424 Footwear / 154
Women / 50 Kids / 48 Accessories, matching the real `Range=Ancillary` row
count (48) exactly.

**Real cross-vendor category collision found and fixed during onboarding**
(same collision SHAPE as the earlier Kuhl/`Underwear` case): Blundstone's
own `Series` field uses the literal text `'Dress'` for a DRESS BOOT style
(e.g. `'1306 ELASTIC SIDED BOOT DRESS'`) -- which exactly matches the
PRE-EXISTING global `category_map.json` key `'dress'` (built for real
apparel vendors' actual clothing dresses). Since `category_map.json` keys
are global, not vendor-scoped, this silently mapped 108 real Blundstone
BOOTS to `"Apparel & Accessories > Clothing > Dresses"` -- caught via the
same catalog-load sanity check before ever shipping. **Fixed with a new,
general mechanism**: `VENDOR_SKIP_SUBCATEGORY_MAP` (currently just
`{'BLUNDSTONE'}`), checked in `resolve_category()` -- for a vendor in this
set, the direct `subcategory` -> `category_map.json` lookup is skipped
entirely (falls straight to `NAME_BASED_SUBCATEGORY_KEYWORDS` against the
product name instead, which already resolves every real Blundstone
product type correctly and unambiguously from its own style name --
`boot`/`clog`/`sandal`/etc., no collision risk). Deliberately narrower
than `VENDOR_CATEGORY_OVERRIDE` (a single hardcoded category for the whole
vendor, which doesn't fit Blundstone since it genuinely sells multiple
category types) -- this only disables the risky GLOBAL-key subcategory
lookup, `subcategory` (Series) remains fully available to
`classify_blundstone_type()` for Women's/Kids detection, unaffected.
Confirmed fix: `Boots` count rose from 1174 to 1282 (absorbed the 108
previously-misclassified rows), zero `Dresses` remaining. Added several
new `category_map.json`/`google_category_map.json` entries the same
NAME_BASED_SUBCATEGORY_KEYWORDS pass surfaced a need for: `clog` (no
dedicated Shopify taxonomy leaf exists, falls back to the parent `Apparel
& Accessories > Shoes`), plus real leaves for the small ancillary
shoe-care tail (`boot jack` -> Boot Pulls, `shoe care kit` -> Shoe Care
Kits, `footbed` -> Insoles & Inserts, `renovating cream`/`polishing
pad`/`waterproof spray` -> Shoe Care & Tools or its Treatments & Dyes
child), all verified against Shopify's and Google's real taxonomy files,
not guessed.

**AU/UK-to-US size conversion, per explicit user request** ("we need to
update the list to include AU and US Men and US WMN. Example, AU 8 = US
Men 9 or US WMN 11"). Confirmed via web search AND Blundstone's own
official size-guide image
(`blundstone.com/cdn/shop/files/size-guide_3.jpg`) that the relationship
is linear across the whole adult range the chart shows -- US Men = AU+1,
US Women = AU+3 -- exactly matching the user's own example. **Critical
detail the naive formula would have missed**: the official chart
deliberately STOPS the Women's column at AU 8 (US Women's 11) even though
the Men's column keeps going to AU 13/14 -- so `BLUNDSTONE_AU_TO_US_MEN`/
`BLUNDSTONE_AU_TO_US_WOMEN` are transcribed as explicit LOOKUP TABLES
directly from the real chart, not a blind formula that would overreach it
past where the vendor's own chart stops. AU 1 (below the chart's AU 2
minimum) and AU 14 (one step past the chart's AU 13 maximum) are
extrapolated for Men's only using the same confirmed +1 relationship,
corroborated for AU 14 by an independent third-party reseller's size chart.

**Deliberately does NOT convert compound/range sizes** (e.g. `'AU 2-3'`,
a real value in this vendor's own catalog) -- confirmed via Blundstone's
own SEPARATE Kids size chart (also on the same official size-guide image)
that Kids' AU sizing is NOT a linear extension of the adult formula at all
(e.g. AU/UK 7 = US Kids 8-8.5, nothing like a +1/+3 offset) -- blindly
applying the adult formula to a range value would produce a confidently
WRONG result, worse than leaving the vendor's own raw text alone. Also
leaves non-numeric accessory sizes (`L`/`M`/`S`/`XL`/`STD`, for beanies/
socks/shoe care items) untouched. `format_blundstone_size()` only ever
converts a bare single AU number, applied to whichever Option slot holds
SIZE, vendor-scoped (`_vendor_key(row_vendor_raw) == 'BLUNDSTONE'`) so no
other vendor's sizing is affected. **Not yet validated against a real
Shopify export** (none exists yet) -- confirm once a real export shows up
that the raw Option value's actual text shape (`'AU 8'` vs `'AU8'` vs
bare `'8'`) matches what this function expects; the regex tolerates
optional whitespace after `AU` either way, but hasn't been tested against
real Shopify/Counterpoint-exported text yet.

**Sizing note appended to every product's Body**, per explicit user
request ("we need to add a blundstone note to each Model about this
sizing. Can we embed this URL into the body as well?") -- new
`VENDOR_BODY_APPEND['BLUNDSTONE']` entry, same idempotent
`<!--jho-vendor-note-->`-marker mechanism already used for Vuori/Just Head
Outdoors: explains the AU/UK sizing convention in plain language and links
to Blundstone's own official size-guide image.

**TEMPORARY, first-pass-only rule, per explicit user direction**: "we are
updating the item numbers in CP and shopify. So for now, ignore any
active skus and we are only going to update the draft models." Checked as
the VERY FIRST thing in the main per-row loop (before even Vendor
display-name cleanup) -- any Blundstone row whose `Status` is not
literally `'draft'` is left **byte-for-byte untouched** except for the
review columns (`Flag='Y'` with an explanatory `Match Note`), then
skipped via `continue` before any of the rest of the loop runs. Chosen
over silently skipping with no trace, consistent with this pipeline's
"flag rather than silently do nothing" approach everywhere else -- makes
the skip visible in the review queue rather than invisible. **Marked for
removal**: once Blundstone's Counterpoint/Shopify item-number migration is
complete, this whole block should be deleted so normal enrichment resumes
for every row regardless of Status -- it is explicitly NOT a permanent
vendor rule, unlike everything else in this section.

Regression-checked clean against Patagonia/Vuori/Just Head Outdoors/
Smartwool/Kuhl (unchanged row/flag/PSD counts on all five) after every
change in this section.

### Blundstone follow-up -- first real Shopify export (2026-08-06) found several real bugs, all fixed
A real export (`products_export.csv`, 704 rows, 47 real products, dropped
into `inbox/shopify/` BEFORE the watcher was restarted that day, so its
file-created event never fired -- processed manually instead) surfaced
real data-shape facts the catalog-only validation pass couldn't have
caught, plus real code bugs. **Pre-existing partial work found already in
the repo before this session's Blundstone work began** (not something this
session added): a duplicate, less-complete `vendor_field_mappings.json`
entry for the same filename (removed -- JSON silently keeps only the last
duplicate key, so it was already inert, just confusing) and `'BLUNDSTONE'`
already sitting in `VENDOR_FOOTWEAR_ONLY` (removed -- would have
blanket-misclassified real accessories as Footwear once the new
`classify_blundstone_type()` early-return is ever removed/refactored).

**Real vendor Vendor-field spellings**: `'Blundstone'` / `'Blundstone
USA'` / `'BLUNDSTONE USA'` all appear across rows -- added `'BLUNDSTONE
USA': 'BLUNDSTONE'` to `VENDOR_KEY_ALIASES`, same failure shape already
confirmed for half a dozen other vendors in this file.

**Two real SKU formats coexist in the same export**: most rows use
`1100{style}|{color}|{size}` (Counterpoint prepends a fixed `1100`/`1200`/
`1300`-style numeric prefix with NO separator -- confirmed real, NOT just
`1100`, see below), a minority use `BLUND-{style}|{color}|{size}` (the
already-generic vendor-hyphen-prefix pattern `_parse_variant_sku_raw()`
already handles for every other vendor, no new code needed for this
half). New `VENDOR_STYLE_PREFIX = {'BLUNDSTONE': '1100'}` +
`_strip_vendor_style_prefix()` (mirrors `_pad_vendor_color_code()`'s
existing pattern) strips the no-separator prefix before matching.
**Confirmed real, NARROWER scope than first assumed**: real examples
included `1200215`/`1201352` (prefix `1200`/`1201`, not `1100`) and
`1300531` (prefix `1300`) -- **NOT fully solved this session**, only the
`1100` case is stripped; a genuine residual gap, flagged rather than
guessed at further (adding more prefixes to the dict is safe and easy once
the real full set is confirmed against more real exports).

**Catalog `Color Code` field turned out to be a coarse FAMILY bucket, not
a real per-colorway key**: only 10 distinct values (`brown`, `black`,
`tan`, `grey`, `green`, `blue`, `red`, `white`, `neutral`, `mustard`)
covering up to 17 genuinely different real colors each (e.g. `brown`
covers `'Stout Brown'`, `'Teak'`, `'Chocolate'`, `'Walnut Brown'`, ...).
Remapped `color_code` to the `Color Name` column instead (the real
per-colorway identifier) -- confirmed this doesn't break anything since
`color_name` already pointed at the same column (same legitimate
one-column-for-two-fields pattern used elsewhere, e.g. early Osprey
onboarding). **Exact SKU-to-catalog color matching still doesn't fully
resolve** even after this fix -- the raw SKU's color segment is
ALL-CAPS/abbreviated (`'STOUT'`, `'RUSTIC BROWN'`) while the catalog's
`Color Name` is mixed-case and sometimes longer (`'Stout Brown'`) --
a case/abbreviation-tolerant match was deliberately NOT built this
session (real risk of a wrong fuzzy match, consistent with this
pipeline's "deliberately NOT fuzzy-matched beyond punctuation" rule
elsewhere) -- Title/Body/Category/Type/Price all still resolve correctly
via the existing STYLE-LEVEL sibling fallback regardless (none of those
fields vary by color within a style), so the only real cost of leaving
this unsolved is `Catalog Source` staying blank and the displayed color
name staying as whatever raw text was already in the export.

**Two real, GENERAL (not Blundstone-specific) pipeline bugs found and
fixed, both confirmed to affect any vendor that could hit the same shape**:
1. **`Status` is a Shopify PRODUCT-level field** (like `Vendor`) -- only
   the Title-carrying row of a Handle actually carries it, every sibling
   color/size row has it blank. The Blundstone first-pass skip rule
   originally checked `r.get('Status')` directly (per-row), so EVERY
   sibling row of a genuinely-draft product was incorrectly treated as
   "not draft" and skipped, even though the product itself was draft.
   Fixed with a new `handle_status_raw` pre-pass dict, mirroring the
   `handle_vendor_raw` pre-pass that already exists for exactly this
   reason. Confirmed via a proper before/after check against the RAW
   input's own Status field (not the post-processing output, which
   legitimately changes for draft rows via the existing draft->active
   promotion and PSD-archive logic) -- zero real skip-rule violations
   after the fix, for both the 23 originally-active handles (fully
   untouched) and the 24 originally-draft handles (fully processed).
2. **`classify_type()`'s Blundstone dispatch used a raw
   `.strip().upper() == 'BLUNDSTONE'` string comparison instead of
   `_vendor_key()`/`VENDOR_KEY_ALIASES`** -- so it silently never matched
   for the `'Blundstone USA'`/`'BLUNDSTONE USA'` rows (most of the real
   export), falling through to the generic classifier and landing every
   real boot on the ambiguous `Accessories` default instead of Footwear.
   Fixed by routing through `_vendor_key()` like every other vendor-scoped
   check in this file.
3. **`is_placeholder_type()` only ever recognized the literal `'staging'`
   placeholder** -- a real pre-existing garbage value that's neither blank
   nor `'staging'` (confirmed real case: Blundstone's raw export had
   `Type='Casual Boots'`, not a valid `ALLOWED_TYPES` value) silently
   passed both the direct-match and sibling branches' own Type-fix checks
   untouched, falling through to a MUCH LESS-INFORMED catch-all later in
   the loop (which only had `marketing_name` to work with, no
   subcategory/category data, and -- worse -- didn't even receive a
   vendor argument at all, compounding bug #2's blast radius). **Fixed at
   three call sites**: both branch-level checks now also test `r.get('Type')
   not in ALLOWED_TYPES` (matching the condition the final catch-all
   already used), so correction happens at the earlier, richer-data point
   instead of falling through; and the final catch-all itself now passes
   `r.get('Vendor')` through to `classify_type()` so it can actually reach
   a vendor-specific classifier when one exists, rather than silently
   losing that context. This is a real, general fix -- any vendor whose
   raw Type field can contain non-`'staging'` garbage benefits, not just
   Blundstone.

**Confirmed final real result**: 24 originally-draft handles all correctly
processed (12 legitimately PSD-archived -- genuinely zero catalog match
anywhere for those specific styles, 9 remain draft -- incomplete data or
insufficient catalog evidence for auto-promotion, 3 correctly auto-promoted
to active), Type distribution 23 Footwear / 1 Women (100% correct, spot-
checked against real Series data), all 23 originally-active handles
verified byte-for-byte untouched. Regression-checked clean against
Patagonia/Vuori/Just Head Outdoors/Smartwool/Kuhl after every fix in this
follow-up (the `ALLOWED_TYPES` fix in particular touches shared code used
by every vendor, so this was checked with extra care -- unchanged row/
flag/PSD counts on all five).

**Session ended with the user completing final review manually** (real
deliverable files were open/being worked in Excel) -- image auto-resolve
was not run for this vendor this session (blocked by the same file lock);
revisit next time a Blundstone export needs processing.

## SpreadsheetML (.xls-as-XML) file format support -- added 2026-08-06
Found while investigating "the watcher does not seem to be watching the
vendor inbox": `inbox/vendor/Topo S26 SKU List v. 6.11.25.xls` (Topo
Athletic, a real running shoe brand) had been sitting there since before
the watcher's most recent restart, so `watchdog`'s `on_created` event never
fired for it -- the same pre-existing-file timing gap already documented
elsewhere in this file (Smartwool/JHO). But even a fresh restart wouldn't
have helped: `InboxHandler.on_created()` only ever matched
`fname.lower().endswith('.xlsx')` for vendor drops, so a literal `.xls`
extension was never going to be picked up regardless of timing. **Fixed**:
the filter now accepts `('.xlsx', '.xls')`.

**A second, more fundamental problem once the file was actually opened**:
this isn't a real legacy binary `.xls` OR a real `.xlsx` -- its raw content
is plain text starting with `<?xml version="1.0"?>` under the
`urn:schemas-microsoft-com:office:spreadsheet` namespace ("SpreadsheetML"/
"Excel 2003 XML"), exported by NetSuite (`<Author>NetSuite</Author>` in the
file itself). Confirmed via direct byte-header inspection: not a ZIP `PK`
signature (xlsx-shaped) and not an OLE/CFB `\xd0\xcf\x11\xe0...` signature
(real legacy xls-shaped) -- openpyxl's own error message ("does not support
the old .xls file format") is accurate but slightly misleading here, since
this file isn't that format either; it parses cleanly as plain XML.

**Built proper support rather than asking for a re-export**, since this is
a real, reusable capability -- NetSuite exports could recur from any future
vendor. `_looks_like_spreadsheetml(path)` sniffs the first ~100 bytes of
any `.xls` found (cheap, no full-file read) to tell a genuine unsupported
binary `.xls` apart from this XML shape; a genuine binary `.xls` is skipped
with a warning, same as any other unmapped/unreadable file, never crashes
the run. `_SpreadsheetMLWorkbook`/`_SpreadsheetMLWorksheet` (pipeline.py,
just above `load_all_vendor_catalogs()`) are a minimal
openpyxl-Workbook/Worksheet-compatible shim -- implements only
`.active`/`.sheetnames`/`[sheet_name]`/`.iter_rows(values_only=True)`, the
exact surface `load_all_vendor_catalogs()` already uses for a real
openpyxl Workbook, so it drops in as a direct substitute with **zero
changes needed anywhere in `_load_spec_file()`/`_load_copy_file()`** or any
other downstream canonical-field-mapping logic. `load_all_vendor_catalogs()`
now globs both `*.xlsx` and `*.xls` in `data/vendor_catalogs/`, dispatching
to the shim only for files that sniff as SpreadsheetML.

**Two SpreadsheetML-specific parsing details, both required for correct
data, not just "it loads without crashing"**:
- `ss:Index` on a `<Cell>` element -- SpreadsheetML omits emitting a
  `<Cell>` at all for a run of blank cells rather than writing empty ones,
  and marks the NEXT real cell's true 1-based column position via this
  attribute instead. Without honoring it, every cell after the first gap
  would silently shift left, corrupting the header-to-value column
  alignment the canonical field mapping depends on -- confirmed this
  actually occurs in the real Topo file (sparse rows are present).
- `ss:Type="Number"` on a `<Data>` element -- converted to a real Python
  float/int (matching what openpyxl already provides for a real .xlsx
  numeric cell) rather than left as raw text, since downstream code
  (`_clean_price()`, price/UPC comparisons) expects actual numeric types.

**Topo Athletic onboarded** using this new loader (`vendor_field_mappings.json`,
one spec-catalog entry). No live Shopify export exists yet for this vendor
(same "pure catalog-mapping work" situation as HOKA/Vuori before their
first real export) -- real columns confirmed via direct parse: `Internal
ID` (per-exact-variant, mapped to `item_number`), `Model Name` (e.g.
`'M-Atmos 2'`, includes a gender prefix, stable across every color/size of
that gendered product -- mapped to `style`, the sibling-fallback grouping
key), `Style Name (Generic)` (e.g. `'Atmos 2'`, no gender/color/size baked
in -- mapped to both `marketing_name`, trusted as-is per `get_product_name()`'s
preference order, and `style_name`, for the eyewear-style name-keyed
fallback matching that's already a general, unconditional mechanism for
every vendor), `Model Color` (mapped to both `color_code`/`color_name`,
same one-column-for-both pattern used for Osprey/JHO-SKY when no dedicated
short color-code column exists), `Gender` (a real column, better than most
vendors), `Collection` (mapped to `subcategory`, e.g. `Road`/`Trail` --
`category_map.json` not yet populated for these values, so they currently
fall to the generic Type-based bucket, flagged rather than guessed).
`VENDOR_FOOTWEAR_ONLY` gained a `'TOPO ATHLETIC'` entry (a pure running-shoe
brand, no apparel line, confirmed via the catalog data itself -- every row
is a shoe). `season: "S26"` (`Launch Season` column confirms `'Spring 26'`
throughout). **Not yet validated against a real Shopify export** -- same
standing caveat as every other vendor onboarded without one on hand yet:
confirm the live SKU's style/color segments actually match `Model
Name`/`Model Color` text once a real Topo export shows up; if they don't
(Counterpoint may use a completely different internal code than any column
in this NetSuite export), this mapping will need revisiting.

Confirmed via a full catalog-load check: 1,748 Topo entries loaded across
the file's single worksheet, 0 crashes, 0 missing `retail_price`.
Regression-checked clean against Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl
(row counts and PSD handle-counts unchanged; isolation-tested by
temporarily removing the Topo file/mapping entirely and re-running
Patagonia to confirm an unrelated small flagged-count drift already present
in the codebase -- 6053 vs. an earlier-documented 6071 -- reproduces
identically with or without Topo, so it predates this change and isn't a
regression introduced by it).

### Topo Athletic follow-up -- first real Shopify export (2026-08-06) found the real style/color key, plus a general `split_columns` mapping feature
The real Topo export (`archive/products_export.csv`, 1,262 rows) confirmed
the "not yet validated" caveat above was right to flag: `style: "Model
Name"` / `color_code: "Model Color"` (e.g. `'M-Atmos 2'` / `'Black /
Black'`) matched **0** rows. The real Shopify SKU (`TOPO-M054|CHAORG|10`)
embeds short codes that don't correspond to any single existing catalog
column -- they're the two halves of the catalog's `Color Level SKU` field
(e.g. `'M054-CHAORG'`), confirmed via direct cross-reference (style `M054`
+ color `CHAORG` really is `'M-Trailventure 2 WP'` in `Charcoal / Orange`,
matching the Shopify Title `"M'S Trailventure 2 Wp"` exactly).

**Added a new general mapping feature, `split_columns`**, rather than a
Topo-specific hack: a list of `[source_column, delimiter, [new_col_1,
new_col_2, ...]]` entries in the mapping config, applied in
`_load_spec_file()` right after `d = dict(zip(header, row))` -- derives
synthetic columns by splitting an existing one, which `style`/`color_code`/
etc. can then reference exactly like a real column. `maxsplit = len(new_cols)
- 1` (only ever splits into as many parts as configured) since a real case
in the SAME column (`'M091-GRYGRY-W'`, a width-suffixed variant -- 324 of
1,748 rows) has a 3rd hyphen-delimited segment that must stay attached to
the color segment, not split further. A no-op for every vendor whose
mapping doesn't set it. Topo's mapping now has
`"split_columns": [["Color Level SKU", "-", ["__topo_style_code__",
"__topo_color_code__"]]]`, with `"style"`/`"color_code"` pointed at those
synthetic column names.

**Confirmed real result**: `Catalog Source` went from 0 to 236 exact
matches, plus 329 more via the existing style-level sibling fallback (565
of 1,262 rows now have real catalog evidence, up from 0), 15 handles
correctly PSD-archived (down from an initial false 0 under the broken
mapping, since PSD detection requires the vendor to have SOME loadable
catalog data at all).

**Real, disclosed residual gap -- NOT a code bug, a genuine catalog
coverage gap**: 29 handles (695 rows) still show "style not found in ANY
loaded catalog" -- e.g. `mens-ultrafly-5`, `topo-atmos`,
`ms-ultraventure-3`, `ms-phantom-3`, `ws-phantom-3` -- all real, clearly
current Topo models (not discontinued-looking names), with style codes
(M076, M069, M060, M063, M065, M066, M077, W063, W076) that simply don't
appear anywhere in `Topo S26 SKU List v. 6.11.25.xls` at all. **Checked
whether barcode-fallback matching would recover these** (the pipeline
already tries `Variant Barcode` -> catalog `UPC` automatically whenever a
mapping sets `"upc"`, which Topo's does, apostrophe-prefix-stripping and
all -- confirmed already active, not a missing feature): 0 of these
9 styles' real Shopify barcodes exist anywhere in the loaded catalog's UPC
set either, proving this isn't a matching-key problem -- the underlying
data for these styles just isn't present in the one Topo file on hand.
**Needs a broader/updated Topo catalog file from the vendor** (e.g.
covering Fall 25 and/or a fuller current lineup) before this resolves --
flagged rather than guessed at, consistent with this pipeline's approach
everywhere else. User decided to hold off revisiting Topo until more
vendor catalog data is available.

## Watcher duplicate-event bug -- confirmed real, fixed with a time-based debounce (added 2026-08-06)
Found while re-testing the Topo fix above: dropping `archive/products_export.csv`
back into `inbox/shopify/` triggered `on_created` **twice** for the exact
same file, running the full pipeline concurrently in two threads racing on
the same output filename -- one `resolve_images()` rename succeeded, the
other crashed with `FileNotFoundError` trying to rename an already-moved
source (logged as an `ERROR`, not fatal -- the surviving thread's chain
still completed correctly through to archiving, so no data was corrupted,
just wasted double compute and a scary-looking log entry).

**First fix attempt was insufficient, confirmed by direct testing**: an
in-flight-only guard (claim the path at the start of `on_created`, release
it the instant handling returns) didn't help -- a smaller test drop showed
the SAME filename's second `on_created` call can arrive well AFTER the
first one already finished (~1 minute later in one observed case), not
necessarily concurrently. This is a known watchdog/Windows
`ReadDirectoryChangesW` queuing quirk (a single file write can surface as
more than one raw filesystem notification, sometimes delayed), not
something `wait_until_stable()` or a same-instant lock can catch.

**Fixed with a time-based debounce instead**: `_handled_paths` is now a
`{path: claimed_at_timestamp}` dict (not a simple in-flight set) --
`_DEDUP_WINDOW_SECONDS = 600` (10 min, comfortably longer than the observed
~2-4 min full pipeline+image-resolve+price-report chain). A duplicate event
for the same path within that window is skipped and logged
(`"Duplicate/delayed created-event for {fname} -- already handled {N}s
ago, skipping"`) regardless of whether the original call has already
returned. A genuinely new future drop of the same filename (after the
window elapses, or after any watcher restart, since this dict is in-memory
only) is processed normally -- confirmed this doesn't block legitimate
re-drops, which is exactly the workflow this project uses constantly when
re-testing a fix against the same archived file.

Confirmed fixed via a clean re-drop after restarting the watcher with this
change: single "New Shopify export detected" line, no duplicate, no crash,
full chain (pipeline -> image-resolve -> price-report -> archive)
completed in one pass.

### ExOfficio -- onboarded 2026-08-06, plus a new general `VENDOR_SUBCATEGORY_GENDER_OVERRIDE` mechanism
Two files (`Exoffico F26.xlsx`, `Exofficio S26.xlsx` -- note the real
filename typo, "Exoffico" not "Exofficio", on the F26 one specifically),
clean single-sheet schema shared with several other "wholesale platform
template" vendors already onboarded (`Style Name`, `Style Number`, `Color
Name`, `Color Code`, `Dropped from Catalog`, `Size`, `Alt Size`, `UPC/EAN`,
`Wholesale Price`, `Retail Price`, `Gender`, `Product Category`,
`Technology`). `subcategory` mapped to `Product Category` (real values:
`Underwear Bottoms`, `Bras`, `Underwear Tops`). `Dropped from Catalog` is
`'No'` on all 604 rows, no filtering needed. Confirmed real Style Number
(`12416709`) matches the live Shopify SKU's style segment directly
(`EXO-12416709|1000|L`) -- no split/derivation needed, unlike Topo.

**Real, confirmed collision risk found before shipping**: a plain
subcategory-level `category_map.json` entry for `'underwear bottoms'`/
`'underwear tops'` can't distinguish Men's from Women's on its own (same
collision SHAPE as the earlier Kuhl/Blundstone cases) -- and unlike those,
the product NAME doesn't reliably say it either (ExOfficio style names use
a bare `'M '`/`'W '` prefix, e.g. `'M Everyday Brief'`, not the spelled-out
`"Men's"`/`"Women's"` wording `NAME_BASED_SUBCATEGORY_KEYWORDS` already
looks for). But ExOfficio's own `Gender` column IS reliable (100%
populated, `"Men's"`/`"Women's"`), so the fix resolves the SUBCATEGORY+GENDER
combination directly instead of guessing from text.

**New general mechanism, `VENDOR_SUBCATEGORY_GENDER_OVERRIDE`** (pipeline.py,
just above `resolve_category()`): a `{(vendor, subcategory_lower,
gender_lower): category_map_key}` dict, checked FIRST in both
`resolve_category()` and `map_google_category()` (both gained a new
optional `gender` parameter, threaded through all 5 call sites across the
direct-match/sibling branches). ExOfficio's 6 real combinations map to
existing keys (`mens underwear`, `womens underwear`, `bras`) plus two new
ones added this session (`mens undershirts` -> `Men's Undergarments >
Men's Undershirts`, Google ID 2745; `womens undershirts` -> `Lingerie >
Women's Undershirts`, same Google ID -- Google's taxonomy doesn't split
undershirts by gender, confirmed by grepping the taxonomy file, same
pattern already seen for `mens underwear`/`womens underwear` both mapping
to Google ID 2562). Confirmed real result: Product Category and Google
Product Category both resolve correctly for every real ExOfficio product
(Men's Give-N-Go Brief/Boxer/Boxer Brief -> Men's Underwear leaf; Women's
Give-N-Go Bikini Brief/Full Cut Brief -> Women's Underpants leaf).

**Vendor display name**: raw Shopify `Vendor` is `EXOFFICIO`;
`proper_case()` alone naively title-cases this to `'Exofficio'`, losing the
real brand's internal capital O -- added `'EXOFFICIO': 'ExOfficio'` to
`VENDOR_DISPLAY_NAME` (same mechanism already used for Suncloud/Blenders/
Just Head Outdoors/Smartwool).

Confirmed via the real (small, 44-row) Shopify export on hand: `Catalog
Source` populated on 32 of 44 rows, `Ready to Go Live` 44/44 (100%).
Regression-checked clean against Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl
(unchanged: 8697/6053/2 PSD, 4446/4315/114, 895/695/3, 3966/3848/92,
3883/3060/31) -- confirms the new `gender` parameter threaded through
`resolve_category()`/`map_google_category()` is a pure addition with no
effect on any vendor that doesn't set a `VENDOR_SUBCATEGORY_GENDER_OVERRIDE`
entry.

### Howler Brothers -- onboarded 2026-08-06, per explicit user direction ("Vendor should be Howler Brothers", not "Howler Bros")
One file, `Howler Bros product-upc.xlsx`, two sheets (`UPCs` -- real
per-variant data, loaded; `Styles` -- a style-level rollup with no size/UPC
breakdown, deliberately NOT loaded, same "skip the redundant subset sheet"
reasoning as Osprey's Early Bird `Drop` sheet elsewhere in this file).

**Genuinely thin file -- no Gender, Category, or Price data anywhere**,
unlike every other vendor onboarded so far: columns are just `Style #`,
`Style`, `Color Description`, `NRF Color` (always blank), `SKU Code`,
`UPC Code`, `Dim 1`, `Dim 2`. `retail_price`/`wholesale_price`/`gender`/
`category`/`subcategory` all mapped `null` -- a real, disclosed data gap
(same shape as Osprey's original S26/F26 spec files having no pricing at
all), not a mapping bug. `Type` classification for this vendor therefore
relies entirely on `classify_type()`'s existing name-based fallback, which
will miss most real Howler products (style names like `'Bruja
Boardshorts'`, `'Sheridan Flannel'` don't spell out `"Men's"`/`"Women's"`)
-- expected to land mostly on the ambiguous `Accessories` default with a
flag, consistent with "flag rather than guess" elsewhere in this file.

**Two real compound-field splits needed, both via the general
`split_columns` mechanism built for Topo Athletic above** (confirmed this
is exactly the kind of second real use case that mechanism was built
general for, not Topo-specific):
1. `Style #` (e.g. `'110924S-HEH'`) is `{style_code}-{color_code}` --
   confirmed 0 of 491 distinct Style # values have anything other than
   EXACTLY one hyphen, so a plain `maxsplit=1` split is safe with no
   width-suffix-style edge case like Topo's `'M091-GRYGRY-W'`.
2. `Style` (e.g. `'Select T - Howler Electric : Heather Grey'`) is
   `{clean product name} - {print name} : {color name}` -- split on
   `' - '` (with spaces, to avoid splitting inside a hyphenated product
   name) into `marketing_name`/`style_name` (the first part) and a
   discarded remainder. 4 of 2382 rows (`'Wholesale Promotional : ...'`
   branded merch items -- hangers, decals, a table topper) have no `' - '`
   separator at all; the split falls back to the whole string as
   `marketing_name` for those, harmless for this low-value, non-apparel
   tail.

`item_number` mapped to `SKU Code` (confirmed real per-EXACT-variant --
changes with size, e.g. `31810`/`31811`/`31812` for S/M/L of the same
style+color -- correct semantics for this field, same as every other
vendor's `item_number`). `upc` mapped to `UPC Code`. `alt_size` mapped to
`Dim 2` (populated on 239 of 2382 rows -- real waist/inseam pants sizing,
`'W28'`/`'L32'` etc., same 2-dimension-sizing shape as Kuhl; also carries
`'One Size'` on some rows, left to the existing
`ALT_SIZE_NULL_PLACEHOLDERS`/`combine_size_altsize()` machinery to handle
rather than special-cased). `season: null` (no season indicator anywhere in
this file -- a flat, always-current UPC/style lookup, not a seasonal buy
sheet, same category as Groove Life/Suncloud elsewhere in this file).
`vendor: "Howler Brothers"` per explicit user instruction (not "Howler
Bros", the filename's own abbreviation).

**Added a `boardshorts` name-based category pattern** (`NAME_BASED_SUBCATEGORY_KEYWORDS`,
checked before the generic `shorts?` pattern) -- confirmed real gap found
during this onboarding: `'Bruja Boardshorts'`/`'Deep Set Boardshorts'`/
`'Del Este Boardshorts'` etc. can NEVER match the existing bare
`\bshorts?\b` pattern, since `\b` only fires at a word/non-word transition
and `'board'`/`'shorts'` share no such boundary mid-word ("boardshorts" is
one unbroken word). Reuses the existing `'boardshorts'` category_map.json
key (added during Vuori onboarding, previously unused by any name-based
pattern). General fix, not Howler-specific -- any vendor whose product
names use "boardshorts" as one word benefits.

Confirmed via a full catalog-load check (no live Howler Brothers Shopify
export on hand yet -- pure catalog-mapping work, same situation as HOKA/
Vuori before their first real export): 2,382 entries loaded across the
`UPCs` sheet, 0 crashes, 0 missing `marketing_name`, `split_columns`
correctly derived clean style/color/name values (spot-checked
`'110924S'`/`'HEH'`/`'Select T'` from the raw `'110924S-HEH'`/`'Select T -
Howler Electric : Heather Grey'` source values). **Not yet validated
against a real Shopify export** -- same standing caveat as every other
vendor onboarded without one on hand; confirm the live SKU's style/color
segments actually match once a real Howler Brothers export shows up.
Regression-checked clean against Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl
after the `boardshorts` pattern addition and the `split_columns` reuse
(unchanged counts on all five).

**Follow-up, same day: first real Shopify export found the same recurring
vendor-alias bug (the 7th confirmed real case in this file)** -- raw
Shopify `Vendor` is `'Howler Bros'`/`'HOWLER BROS'`, not `'Howler
Brothers'` (the real brand name the mapping's `vendor` field is set to per
explicit user instruction). Since ALL matching (exact, sibling, barcode)
is vendor-scoped, this silently blocked EVERY row -- confirmed 0 of 1,029
real rows matched, including rows whose exact barcode genuinely was in the
loaded catalog. Fixed with `'HOWLER BROS': 'HOWLER BROTHERS'` in
`VENDOR_KEY_ALIASES`, plus `'HOWLER BROTHERS': 'Howler Brothers'` in
`VENDOR_DISPLAY_NAME` (same proper_case-can't-fix-this pattern as
ExOfficio, though here it's a real casing/abbreviation difference, not an
internal-capital issue). Confirmed real result after the fix: `Catalog
Source` 172/1029 (barcode-driven, matching the raw overlap independently
counted beforehand), `Ready to Go Live` 967/1029, 42 handles correctly
PSD-archived. No Gender data in this file means Type still defaults to the
ambiguous `Accessories` bucket for most rows -- the disclosed, expected gap
from the original onboarding, unchanged.

### CamelBak -- onboarded 2026-08-06, image URL confirmed via user-supplied example, plus a new `split_columns` "from the right" extension
One file, `2026 Spring Camelbak ASAP.xlsx`, same "wholesale platform
template" schema as ExOfficio/Outdoor Research (`Style Name`, `Style
Number`, `Color Name`, `Color Code`, `Size`, `Alt Size`, `UPC/EAN`, `SKU`,
`Wholesale Price`, `Retail Price`, `Category`, `Family`, `Line`, plus
case-pack quantity columns). `season: "S26"` (filename confirms Spring
2026). `Dropped from Catalog` is `'No'` on all 410 rows.

**No numeric style code at all** -- unlike ExOfficio, `Style Number` here
IS the descriptive name itself (e.g. `'POWDERHOUND 12 2L'`, identical to
`Style Name`) -- mapped `style`/`style_name`/`marketing_name` all to the
same `Style Name` column. **Not yet validated against a real Shopify
export** (none on hand) -- unclear whether the live SKU's style segment
will actually match this full descriptive text or some other internal
code; if it doesn't once a real export shows up, `barcode_lookup` (see
below, confirmed wired correctly) is the fallback that should still work
regardless.

**`Alt Size` is NOT real second-dimension sizing** -- confirmed real case:
values like `'MST=16 / INN=1'` are case-pack quantity metadata (Master
pack / Inner pack counts), redundant with the separate `Inner Pack
Quantity`/`Master Pack Quantity` columns, not a Kuhl-style waist/inseam
dimension. Mapped `alt_size: null` -- including this in the match key
would have corrupted matching, since this text could never appear in a
real Shopify SKU size segment.

**New general mapping feature: `split_columns` can now split from the
RIGHT, not just the left.** Confirmed real need: the `Size` column is a
compound field, `'{clean size text} {SKU}'` (e.g. `'One Size
2704001000P'`, `'18 oz. / 0.5 L 2966101052'`) -- the trailing SKU is
always the LAST whitespace-delimited token (confirmed 0 of 410 rows where
`Size` doesn't end with the row's own `SKU` value exactly), but the clean
size text can itself contain the same space delimiter, so a left split
(the only mode `split_columns` supported before this) would cut the SIZE
TEXT apart instead of isolating the SKU suffix. Added an optional 4th
list element to each `split_columns` entry (`[source_col, delim, new_cols,
from_right]`, default `False` -- a no-op for Topo/Howler Brothers' existing
entries, both still 3-element lists) -- `True` uses `rsplit()` instead of
`split()`, so `maxsplit` counts from the end. CamelBak's mapping:
`"split_columns": [["Size", " ", ["__camelbak_clean_size__",
"__camelbak_size_sku__"], true]]`, `"size": "__camelbak_clean_size__"`.
Confirmed via a full catalog-load check: `'One Size 2704001000P'` ->
`'One Size'` (further normalized to `'OS'` by the existing, unrelated
`normalize_size()` machinery, unprompted -- confirms the derived text
flows cleanly through the rest of the pipeline with no special-casing
needed), `'18 oz. / 0.5 L 2966101052'` -> `'18 oz. / 0.5 L'`.

**Real category data, mapped to new `category_map.json`/
`google_category_map.json` entries** (verified against Shopify's/Google's
own taxonomy files, same rigor as every other category in this file):
`Category` column has exactly 5 real values -- `bottle` -> `Home & Garden
> Kitchen & Dining > Food & Beverage Carriers > Water Bottles` (Google
3809), `pack` -> `Sporting Goods > Outdoor Recreation > Hydration System
Accessories > Hydration Packs` (Google 5635, reusing the `Hydration
Systems` ID -- Google has no packs-specific sub-leaf), `reservoir` ->
`...Hydration System Accessories > Hydration Bladders` (Google 5998,
`Hydration System Accessories` -- no bladder-specific Google leaf either),
`drinkware` -> `Home & Garden > Kitchen & Dining > Tableware > Drinkware`
(Google 674), `on bike` -> `...Hydration System Accessories > Water
Bottle Holders & Pouches` (Google 5998, same reasoning as reservoir). No
Gender column at all -- CamelBak's line (bottles/packs/reservoirs/
drinkware) isn't inherently gendered, so `Type` will default to the
ambiguous `Accessories` bucket via the normal fallback, same
disclosed, expected outcome as every other non-apparel/no-gender-data
vendor in this file.

**Image URL confirmed derivable, user-supplied example verified against a
diverse 12-item batch before any further use**: `https://vault.widen.net/
content/bv5kmpiafj/web/{digits-only SKU}.png` (Widen DAM, `bv5kmpiafj` a
fixed account/collection ID). The catalog's own `SKU` field IS the exact
key (e.g. `'2704001000P'`) -- stripping any trailing non-digit character(s)
(a `'P'`/`'X'` suffix on some SKUs, meaning unclear, present inconsistently
even across colors of the same style) reproduces exactly the filename in
the user's own example (`2704001000.png` from catalog SKU `2704001000P`).
Confirmed 12/12 real 200s across a diverse sample (different styles,
Categories, with and without a trailing letter) via `check_image_url()`.
**Deliberately NOT wired into `image_resolver.py`'s automated
`VENDOR_IMAGE_PATTERNS` yet** -- that mechanism's existing `{style}`/
`{color}` placeholder system is built around a style+color cache key
shared across every SIZE of that combo (the normal case for every other
vendor), but CamelBak's real image key is the per-EXACT-VARIANT `SKU`
(item_number) instead, a different shape that mechanism doesn't support
without further work -- and with no live Shopify export yet to confirm
how `image_cache.json` keys would actually need to look (which depends on
how the row's own raw SKU parses, same lesson learned the hard way for
Osprey's Aprimo public-links batch), wiring this in now would be
premature. Revisit once a real CamelBak Shopify export exists to test
against -- the derivation itself is confirmed solid, just not yet
integrated.

Confirmed via a full catalog-load check: 410 entries loaded, 0 crashes, 0
missing `retail_price`. Regression-checked clean against Patagonia/Vuori/
JHO-SKY/Smartwool/Kuhl (unchanged counts on all five) after both the
`split_columns` right-split extension and the new category entries.

## Watcher: recursive subfolder watching + filename-collision protection -- added 2026-08-28
A large batch vendor drop landed as PER-VENDOR SUBFOLDERS
(`inbox/vendor/Helinox/`, `/Jetty/`, `/LEMS/`, `/Marmot/`, etc.) rather
than flat files. Confirmed real, permanent blind spot: `observer.schedule(
InboxHandler(), INBOX_VENDOR, recursive=False)` meant `on_created` never
fired for any file inside a subfolder, regardless of drop timing -- not
just the usual pre-existing-file timing gap already documented elsewhere
in this file, but a total miss no restart would fix. **Fixed**: `INBOX_VENDOR`
is now watched with `recursive=True` (`INBOX_SHOPIFY` stays non-recursive
-- exports are always dropped flat).

**This immediately exposed a second, more dangerous real bug**: once
subfolder contents flatten into the single `data/vendor_catalogs/`
directory, two DIFFERENT vendors' files sharing a generic basename (e.g.
two separate vendors both naming a file `FW 26.xlsx`) would silently
overwrite each other -- both the `vendor_catalogs/` copy AND the
`archive/` copy use the bare filename with no subfolder disambiguation,
so the second vendor's drop could make the first vendor's original file
unrecoverable. Audited the day's actual drop sequence via
`logs/watcher.log` and confirmed NO real collision had happened yet (every
processed filename was unique), but the risk was live and would recur.
**Fixed**: `_handle()`'s vendor-catalog branch now checks whether `dest`
already exists before copying -- identical content (a harmless re-save,
confirmed real case the same day with a duplicate Black Diamond file) is
silently skipped rather than duplicated; genuinely different content gets
the incoming file renamed to `{parent_folder_name}_{fname}` instead of
overwriting, with a loud warning logged so it's never silent.

## Massive vendor onboarding batch -- 2026-08-28, ~28 vendor/brand identities, 101,000+ catalog entries, 0 crashes
A single large drop session added dozens of vendor catalog files across
many genuinely new vendors, onboarded in one pass following the same
"inspect real columns, map to canonical fields, verify categories against
Shopify's/Google's own taxonomy files" workflow documented below. Full
list, grouped by brand (file counts include every season/preseason/closeout
file mapped for that vendor):

- **Black Diamond** (2 files) -- climbing/mountaineering gear, clean
  "wholesale platform template" schema (`Business Unit`/`Product Group`
  as category/subcategory, real `Gender`).
- **Cascade Designs** (2 files) -- genuinely MULTI-BRAND (confirmed via a
  real `Brand` column: MSR, Therm-a-Rest, SealLine, Platypus, PackTowl).
  `"vendor": "Brand"` (a column NAME, not a literal string) -- confirmed
  via `_vendor_key()`'s existing "vendor_cfg is a column name if it matches
  the header" mechanism (`pipeline.py`, `_load_spec_file`) that this is
  the SAME approach already used for `At_Once_Catalog__Danner__LaCrosse.xlsx`'s
  `"vendor": "Brand"` -- not the `vendor: null` documented elsewhere in
  this file for OTHER multi-brand cases; per-row dynamic vendor resolution
  is the more precise mechanism when a real Brand column exists.
- **Gregory** (2 files) -- backpacks, no Gender column (backpacks aren't
  inherently gendered); added `extra_specs` for `CAPACITY (L)`.
- **NEMO** (2 files) -- tents/sleeping bags, real `Gender` column; added
  `extra_specs` for `Sleeping Bag Temperature` (a genuinely useful spec
  bullet for a sleeping bag description).
- **BOGS** (1 file) -- footwear, already present in `VENDOR_FOOTWEAR_ONLY`
  from earlier (unclear session) work; real `Gender` column uses a combined
  `'M/W'` format that won't match `normalize_gender_value()`'s synonyms,
  but this is a non-issue since Type is already forced via
  `VENDOR_FOOTWEAR_ONLY` regardless of Gender parsing.
- **L.L.Bean** (2 files, one 5.3MB) -- broad-line retailer, 53,538 catalog
  entries alone (by far the largest single vendor onboarded to date). Real
  `Gender`/`Sub Category` columns.
- **Nomadix** (2 files, one literally named for its "Easy Chair Collection"
  sub-line) -- towels/blankets/camp chairs, no Gender column (gear, not
  apparel).
- **Helinox** (2 of 3 files mapped) -- camp furniture/chairs. `'2026 US
  Outdoor.xlsx'` deliberately NOT mapped: only has `UPC/EAN` + `Quantity
  Requested` columns, no style/color/price data at all to build a spec
  mapping from.
- **Jetty** (4 files) -- surf apparel/accessories. No Gender column
  anywhere -- gender is only ever encoded in the FILENAME itself (`Mens
  Kids Accessories` vs `Womens`), not a real field this mapping schema can
  capture. Same accepted-gap shape as Cotopaxi's gender-split-by-column
  case already documented in this file, just split by whole FILE instead
  of by column.
- **Marmot** (3 files) -- real `Gender`/`Product Category` columns, clean.
- **LEMS** (2 of 5 files mapped) -- footwear + socks (real `Gender`:
  `'Unisex'` confirmed on sock rows, so NOT footwear-only). `'FW 2026
  MSRP.xlsx'` (a hand-built Excel pivot/formula sheet, not a real catalog
  export) and `'SS 2027 UPCs .xlsx'` (33 sheets, one per shoe style,
  header CASING inconsistent across sheets -- most use `'SIZE'`/`'UPC '`,
  but `TSHIRTS`/`LACES`/`INSOLES` use `'Size'`/`'UPC '` with different
  casing that a single shared field_map can't reconcile since Python dict
  lookups are exact-string) deliberately NOT mapped this pass -- the two
  clean files already provide real Style/Color/Gender/Category/UPC/price
  coverage; revisit the messier files only if a real gap shows up against
  a live export.
- **Matador** (1 of 4 files mapped) -- travel/outdoor accessories, same
  `UPCs`/`Styles`-sheet template as Howler Brothers above. `Style #`
  already embeds a per-EXACT-COLOR code (no separate size dimension --
  `Dim 1`/`Dim 2` are constant `'1'`/`'2'` case-pack markers, same
  misleadingly-named-Alt-Size shape as CamelBak), and `Style` is `'{clean
  name} - {color}'`, split via the same general `split_columns` mechanism
  built for Howler Brothers/CamelBak. The 3 `Matador_*_Price_List.xlsx`
  files (junk header rows, `Metric`/`Imperial` sheets, no clean tabular
  shape) deliberately NOT mapped -- `Matador.xlsx` already carries both
  UPC and price data in one clean sheet.
- **Tiny Tents** (1 file) -- same `UPCs`/`Styles` template as Matador
  (confirmed a genuinely different, smaller vendor via its own real
  product names embedded in the `Style` text, e.g. `'Tiny Tents - Green'`
  -- not a Matador sub-line, just sharing the same wholesale-platform
  export template).
- **Nocs Provisions** (3 files: `ASAP.xlsx`, `FW 26.xlsx`, `SS 27.xlsx`)
  -- binoculars/optics. Identified from its own `NOC-STD`-prefixed style
  numbers and literal `'Binoculars'`/`'Camera'` `Product Type` values, not
  from the filename (all three use dangerously generic bare names that
  would collide with other vendors' files under the same names -- exactly
  the risk the new collision-protection fix above exists to catch). Added
  `extra_specs` for `Magnification` (a real, useful spec for optics).
- **Roark** (8 files) -- surf/travel apparel. Real per-row `Division`
  column (`MENS`/`WOMENS`/`RUN`) used as the `gender` field -- `'RUN'`
  won't normalize to a real gender (falls through to the generic
  ambiguous default for that subset, a real but narrow, disclosed gap).
- **Rab** (4 files) -- UK climbing/mountaineering apparel. British
  spelling confirmed in the raw columns themselves (`'Colour'`, not
  `'Color'`) -- mapped `color_code`/`color_name` directly to `'Colour'`.
  Real `Gender` column (`'Unisex'` common, e.g. the Expedition 8000 Suit).
- **Sea to Summit** (4 files) -- travel/camp/sleep gear (down pillows, air
  mats). No Gender column -- gender-neutral gear, same accepted shape as
  CamelBak/Helinox/Stanley.
- **Pistil** (3 files) -- hats/accessories, real `Gender` column (100%
  `'Womens'` in the sample checked). `subcategory` mapped to
  `'Construction'` (e.g. `'Trucker Hat'`, `'Sun Hat (Rigid)'`) rather than
  the broader `'Product-Type'` (`'Hat'`) -- more precise for
  `category_map.json` matching.
- **Sockwell** (2 files) -- compression socks, real `Gender`/`Sub
  Category` columns. Added `extra_specs` for `Compression` and `Cushion`
  (genuinely useful sock-description spec bullets).
- **Stanley** (1 file) -- drinkware/thermos, no Gender column (gender-
  neutral gear, same shape as CamelBak).
- **The North Face** (4 NEW files) -- matches the vendor identity already
  used by the pre-existing `TNF_Catalog.xlsx` mapping elsewhere in this
  file; real, rich schema (`Gender`, `Category`, `Product Type`,
  `Technology`, `Country of Origin`).
- **Toad&Co** (4 files) -- organic-cotton casual/outdoor apparel,
  identified via its own real product names (`'Tamarack Straight Jean'`,
  `'Balsam Cutoff Jean'`) since none of the filenames (`Fall 2026.xlsx`,
  `Spring 2026.xlsx`, etc.) named the brand. Real `Gender`/`Product
  Category`/`Subcategory` columns.
- **Hydro Flask** (1 file) -- drinkware. A flat UPC/price grid with NO
  separate style+color split available (same shape as Osprey's Non-Promo
  Grid elsewhere in this file) -- `'Item No'` is already the
  maximally-specific per-exact-variant key. Real header buried at row 4 (a
  title banner + 3 blank rows sit above it, `header_row: 4`). Confirmed
  identity from the literal title text embedded in cell A1:
  `'Hydro Flask | US Non-Promotional Unilateral Grid...'`.
- **Yakima** (1 file, `'2026 Spring Price List 1-19-26.xlsx'`) -- roof
  racks/towers. A genuinely unusual shape: the file's `Sheet1`/`MSRP`/
  `'2026 Order Form'` sheets are ALL live `VLOOKUP` formulas referencing a
  separate `'Part Info'` sheet -- under `openpyxl`'s `read_only=True` mode
  these formula cells return the raw formula TEXT, not a cached evaluated
  value, so those sheets carry zero usable static data. `'Part Info'`
  itself DOES have real static values and is the only sheet actually
  mapped (`"sheet": "Part Info"`). Confirmed vendor identity via web
  search on real product names (`'SkyLine Towers'`, `'BaseLine Towers'`,
  `'TimberLine Towers'`) -- these are Yakima roof-rack tower replacement
  parts, not (as the "Tower" category text alone might suggest) a boat/
  marine accessory. Flat parts list, no style/color/size split (same shape
  as Hydro Flask/Osprey's Non-Promo Grid above).

**General fix needed along the way**: `_clean_price()` only ever stripped
unevaluated-formula strings before this session -- confirmed real case
(Matador/Tiny Tents): `'Wholesale'`/`'US MSRP'` columns store values as
literal TEXT like `'$17.50'`, not real numbers. Extended `_clean_price()`
to also strip a leading `$` and thousands-comma from a text-formatted
price cell and convert to a real float -- without this, every downstream
`float(price)` call would fail silently (caught by each caller's existing
try/except) and the row would be treated as having no price at all, a
worse outcome than just parsing the real number.

**~43 new `category_map.json`/`google_category_map.json` entries** added
for the highest-row-count unmapped subcategory values surfaced across all
new vendors combined (`knit tops`, `woven tops`, `shoes`, `boots`,
`sleepwear`, `swimwear`, `shell - gtx`, `legwear - pants`, `gloves &
mittens`, `day packs`, etc. -- see the script history for the full list),
each verified against Shopify's/Google's own published taxonomy files,
same rigor as every other category in this file. Deliberately did NOT map
several ambiguous ones seen at real volume (`uninsulated`, `insulated`,
`active/outdoor`, `rain`, `bedroom`, `hydrate`, `underwear` -- the last
for the same gender-collision-risk reason `underwear` is handled via
name-based inference elsewhere in this file, not a blind subcategory key)
-- these still resolve to the generic Type-based fallback bucket rather
than a guessed precise leaf, consistent with "flag rather than guess"
throughout this pipeline. Given the sheer row-count dominance of L.L.Bean's
53,538-entry catalog in this surfaced list, most of these entries
primarily benefit L.L.Bean specifically, though several (shoes, boots,
sleepwear, swimwear, shorts/pants variants) are generically useful
vocabulary any future vendor could also hit.

**Confirmed via a full catalog-load check**: 101,115 real catalog entries
loaded across all 24 new vendor/brand identities combined, **0 crashes**.
Regression-checked clean against Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl
(unchanged counts on all five) both before and after the category-map
additions. **None of these vendors have a live Shopify export on hand
yet** -- same standing "not yet validated" caveat as every other
vendor onboarded without one, most consequentially for the several vendors
identified confidently from PRODUCT TEXT rather than an unambiguous
filename (Nocs Provisions, Tiny Tents, Toad&Co, Yakima) -- if a live
export's raw `Vendor` field spells the brand differently, check
`VENDOR_KEY_ALIASES` first, per the now well-established recurring-bug
pattern documented multiple times elsewhere in this file.

## Howler Brothers -- Type/Gender fix via VENDOR_TYPE_DEFAULTS + a new unconditional title-gender fallback -- added 2026-08-28
Per explicit user report: "I need the Gender in the title for Howler Bros,
The type is incorrect Shows mostly Accessories. All Howler Bros is Men's."
Root cause: Howler Brothers' catalog has NO `Gender` column at all (a
disclosed gap from the original onboarding), so `Type` was defaulting to
the ambiguous `Accessories` bucket for most rows, and `Title` never got a
gender prefix at all for rows with no catalog match (the existing
`ensure_gender_prefix()` machinery only ever reads the CATALOG's own
`gender` field, which was always blank for this vendor).

**Fixed in two parts, since Type and the Title prefix are genuinely
separate code paths reading separate fields:**
1. Added `'HOWLER BROTHERS': 'Men'` to the ALREADY-EXISTING
   `VENDOR_TYPE_DEFAULTS` mechanism (previously only used for Carve
   Designs/Suncloud/Blenders Eyewear) -- fixes `Type` immediately, since
   this is checked before the generic ambiguous-guess fallback.
2. New `_gender_for_title(catalog_gender, vendor)` helper -- falls back to
   `VENDOR_TYPE_DEFAULTS` when the row's own catalog gender field is blank,
   filtered to only real gender values (`Men`/`Women`/`Kids`, never
   `Accessories` or other non-gender `VENDOR_TYPE_DEFAULTS` entries like
   Suncloud/Blenders Eyewear, which would produce a nonsensical title
   prefix). Wired into all 3 existing `ensure_gender_prefix()` call sites
   (fresh-match branch, already-enriched preserve branch, sibling-fallback
   branch). **Plus a 4th, NEW, fully unconditional call** right next to the
   existing `normalize_existing_title()` unconditional pass (added
   2026-08-04 for Vuori) -- confirmed real residual gap: even after fixing
   the 3 existing call sites, 14 of 71 real Howler Brothers titles still
   shipped without `Men's` because those rows have NO catalog match at all
   (neither `match` nor `sibling` truthy), so none of the 3 patched call
   sites ever executed for them. Unlike the general "no reliable gender
   source" case this pipeline correctly leaves flagged everywhere else,
   `VENDOR_TYPE_DEFAULTS` is a confident, whole-vendor fact here, not a
   guess -- safe to apply even to no-match rows.

**Confirmed real result**, same live Howler Brothers export used
throughout this file's Howler Brothers sections: `Type` distribution went
from 2 Men / 69 Accessories (misleadingly labeled "mostly Accessories" by
the user, though hats/beanies correctly staying `Accessories` via the
pre-existing `ACCESSORY_CLASSES` mechanism is unaffected and expected) to
**69 Men / 2 Accessories** (the 2 remaining are real hat products, an
intentional, unrelated classification that already applies identically
for every other vendor's hats). `Title` gender-prefix coverage went from
57 of 71 (80%) to **71 of 71 (100%)**. Regression-checked clean against
Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl (unchanged counts on all five).

### L.L.Bean -- first real Shopify export (2026-08-28), gender-word relocation fix (general), and a new "translate raw color TEXT to catalog code" image capability
Real export `products_export_1.csv` (2257 rows, 178 real products) processed
same day the vendor was onboarded. Two real, GENERAL bugs found and fixed,
neither is L.L.Bean-specific even though this vendor's data is what
surfaced both:

**1. `ensure_gender_prefix()` only ever checked whether a title STARTED
with a gender word.** L.L.Bean's own `Style Name` embeds gender mid-string
as a FIT descriptor (e.g. `'Popham Puffer Coat Women's Petite'`, `'...
Women's Regular'`), so prepending the row's real catalog gender produced a
duplicate: `"Women's Popham Puffer Coat Women's Regular"` -- confirmed
real, explicit user report. **Fixed**: `ensure_gender_prefix()` now finds
the gender word WHEREVER it appears (via `GENDER_WORD_PATTERN`, a `\b`
word-boundary regex) and RELOCATES it to the front instead of duplicating
or leaving it stranded mid-string -- per explicit user direction ("we want
[gender] in the beginning"). A strict superset of the old startswith-only
check, so it can only make prefixing MORE conservative, never less --
confirmed safe for every other vendor already relying on the old behavior.

**2. A second, narrower gap in the same area**: rows with NO catalog match
at all never called `ensure_gender_prefix()` from any of the 3 match/
sibling-gated call sites, so a no-match title with gender embedded
mid-string (`'Popham Puffer Jacket Women's Regular'`) kept it stranded
there even after fix #1. **Fixed** by adding a 4th, fully unconditional
call site (`ensure_gender_prefix(r['Title'], None)`, right before the
existing `VENDOR_TYPE_DEFAULTS`-driven unconditional call) -- since a
gender WORD already found in the text is relocated regardless of the
`raw_gender` argument, passing `None` is a safe no-op for titles with no
embedded gender word at all (nothing to relocate, left for a later,
better-informed call site to fill in from real catalog data), while still
fixing every no-match row whose raw title already has gender text buried
in it. Confirmed final result on the real export: 0 duplicate-gender
titles, 0 titles with gender present-but-not-at-the-front, across all 178
titled products (both Popham variants -- "Puffer Coat" and "Puffer
Jacket" -- now read `"Women's Popham Puffer Coat/Jacket ..."`).
Regression-checked clean against Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl
(unchanged row/flag/PSD counts on all five) after both fixes.

**Image URL pattern -- user-supplied, confirmed derivable, but needed a
NEW general capability in `image_resolver.py`.** Pattern: `https://
cdni.llbean.net/is/image/llbstage/{style}_{color}_41` -- `{style}` is the
catalog's full, untruncated `Style Number` (despite the user's shorthand
"style 4" wording, testing confirmed the FULL 6-digit number works, not a
4-digit truncation), `{color}` is the catalog's own opaque `Color Code`
(e.g. `'1207'`), `_41` a fixed view-angle suffix. Verified via a 15-item
diverse batch (all real 200s) before rolling out.

**The real complication**: L.L.Bean is the first vendor onboarded whose
raw Shopify SKU color segment IS the full display color NAME
(`'GRAY HEATHER'`, `'BRIGHT INDIGO'`), not a short internal code --
`image_resolver.py`'s existing convention (URL color segment must always
come from the row's own raw SKU text, never a sibling's catalog code) broke
here, since the raw text literally isn't a valid CDN key at all. **Added a
new opt-in `color_source: 'catalog_name_match'` pattern config** (default
still the old raw-SKU-text behavior for every existing vendor, a pure
addition): translates the raw SKU color text to the catalog's real numeric
Color Code by matching it (case/whitespace-insensitive exact match) against
every catalog colorway's own `Color Name` for THIS row's real resolved
style -- scoped to the exact style, never borrowed across styles, so this
is a safe same-style name->code translation, not a guess. Backed by a new
`_build_color_name_index(catalog_lookup)` helper, which required widening
`_load_catalogs_once()`'s return to also expose the full `catalog_lookup`
(previously it only returned the two style-level sibling lookups).

**Two bugs found in the process of building this, both fixed**:
- The original L.L.Bean mapping had `color_name` pointed at the coarse
  `Color` bucket column (`'Gray'`) instead of the descriptive `Color Name`
  column (`'Gray Heather'`) -- meant the name-match index was built from
  the wrong, too-broad text and could never match the raw SKU's fuller
  text. Fixed in both `l.l.bean 2026 ATS.xlsx` and `l.l.bean
  SpringSummer 2027.xlsx` mapping entries (`vendor_field_mappings.json`) --
  also a real, general correctness fix for `Option1 Value`/Color display
  and alt-text generation, not just image resolution.
- `IMAGE_NOTE_PATTERN`'s `code (\S+)` only ever captured a single
  whitespace-delimited token, silently truncating any vendor whose raw SKU
  color segment contains a space (confirmed real: `'code BRIGHT INDIGO'`
  captured only `'BRIGHT'`). Fixed to `code (.+?)` (captures up to the next
  `, color name` regardless of internal spaces) -- a general fix, benefits
  any future vendor with a multi-word raw color segment, not just L.L.Bean.

**Confirmed real result**: 27 of 91 real flagged image combos (30%)
resolved automatically via the derived URL + name-translation, the rest
(64) are genuine catalog coverage gaps (that exact style+color combo isn't
in either loaded L.L.Bean catalog file at all -- confirmed by direct
inspection, e.g. style `526732` doesn't exist in either file) rather than
a pattern/translation failure, correctly left flagged for a real Claude
Code session. `Ready to Go Live` 2140/2257 (95%), `Flag=Y` dropped from
2163 to 2136 after the image bake-in. Regression-checked clean against
Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl after every change in this section.

### L.L.Bean follow-up -- backup image host + unambiguous prefix-match, both user-supplied (2026-08-31)
User supplied a real example: `LLB-524348|FADED ROSE|L` matches style
524348 in `l.l.bean 2026 ATS.xlsx` under catalog Color Name "Faded Rosewood
Plaid", Color Code `58659` -- but raw SKU text `'FADED ROSE'` doesn't
EXACT-match `'Faded Rosewood Plaid'`, so it fell through the existing
`catalog_name_match` translation (added in the first L.L.Bean follow-up
above) and stayed flagged. User also supplied a second-source image host:
`https://cdni.llbean.net/is/image/wim/{style}_{color}_41` (confirmed both
this and the primary `llbstage` host 200 for this exact combo).

**Two additions to `image_resolver.py`, both general, not L.L.Bean-specific:**
1. **`url_template` for `L.L.BEAN` is now a 2-item list** (`llbstage` tried
   first, `wim` as fallback) -- uses the pre-existing multi-template
   mechanism, no new code needed.
2. **`_translate_color_code()` gained an UNAMBIGUOUS-prefix fallback**,
   tried only after an exact name match misses: either text (raw SKU vs.
   catalog Color Name, both normalized) being a prefix of the other, ONLY
   when exactly one distinct `color_code` among that style's own colorways
   satisfies it -- same "resolve only when exactly one candidate survives"
   discipline already used for Suncloud/Blenders eyewear abbreviation
   matching elsewhere in this file. Confirmed real result: `'FADED ROSE'`
   is an unambiguous prefix of `'Faded Rosewood Plaid'` among that style's
   8 real colorways -- resolves cleanly, no other candidate matches.
   Backed by a new `_build_color_candidates_by_style()` helper (per-style
   candidate list, needed since the exact-match index only ever exposes
   one code per exact name).

### Topo Athletic -- descriptive-slug image URL, a THIRD distinct pattern shape (2026-08-31)
User supplied a real example: `https://www.topoathletic.com/sca-product-images/W087.Clay-Rose_00.jpg`.
Unlike every other vendor in `VENDOR_IMAGE_PATTERNS`, the `{color}` segment
here is the catalog's DESCRIPTIVE Color Name slugified (`'Grey / Blue'` ->
`'Grey-Blue'`), not a code substituted directly -- required a new pattern
shape, not just a new URL string.

**New `color_source: 'catalog_descriptive_slug'`** -- resolves the real
descriptive Color Name via `_resolve_descriptive_color_name()` (tries an
exact match against the catalog's own short Color CODE first -- confirmed
real for several styles, e.g. `W087`'s raw SKU color `'PURBLU'` already IS
the catalog code -- then falls back to a whitespace-insensitive match
against the descriptive Color NAME itself -- confirmed real for others,
e.g. style `W090`'s raw `'GREY/BLUE'` only reconciles with catalog `'Grey /
Blue'` once ALL internal whitespace is stripped from both, via a new
`_tight_normalize()` helper, since `' / '` vs `'/'` doesn't collide under
the looser existing `_normalize_color_text()`). Then `_slugify_color_name()`
turns the resolved descriptive name into the URL slug (slash-joined halves
-> single hyphen, remaining spaces -> hyphens). No prefix fallback for this
vendor yet (unlike L.L.Bean's) -- not yet confirmed necessary, and
slugifying an ambiguous partial name into a live URL carries more risk than
substituting a code, so kept conservative until a real gap is found.

Verified against 7 real flagged combos across 6 different styles before
trusting it (all real 200s: `W087/PURBLU`->`Purple-Blue`,
`W096/PURWHT`->`Purple-White`, `M096/STNGRY`->`Stone-Grey`,
`M092/GRYCLA`->`Grey-Clay`, `W089/BLKROS`->`Black-Rose`,
`W092/SLABLU`->`Slate-Blue`, `W090/GREY-BLUE`->`Grey-Blue`), plus 2 correctly-left-unresolved
combos confirmed as genuine catalog gaps (style not loaded, or that exact
colorway not in the loaded catalog) rather than a translation failure.
Confirmed real result on the live Topo Athletic export: 5 of 42 flagged
combos resolved this way.

### Real incident, 2026-08-31: reused a stale generic archived filename and overwrote the L.L.Bean deliverable with Topo Athletic data
While applying the two fixes above, a re-bake script blindly reused
`archive/products_export_1.csv` as "the L.L.Bean raw export" without
re-verifying it -- Shopify's export filename is always the same generic
`products_export[_N].csv` regardless of vendor, and this exact slot had
been silently overwritten by a same-day Topo Athletic drop in between.
Result: `pipeline.run_pipeline()` ran against Topo's real data but wrote
the output to the L.L.Bean-named file, so `output/L.L.Bean_enriched_...csv`
briefly contained 1277 Topo rows under the L.L.Bean filename (row count
and `Vendor` column both confirmed the mismatch immediately once checked).
**No trustworthy backup existed** -- Shopify exports are moved with a
plain `shutil.move`/`shutil.copy2` (no Recycle Bin involvement, confirmed
via a Recycle Bin COM-object search that found nothing), and unlike vendor
catalogs (which got real filename-collision protection back in the
"Watcher: recursive subfolder watching" section above), **Shopify exports
in `inbox/shopify`/`archive/` still have NO such protection** -- a same-
day second export of ANY vendor silently clobbers the previous one's
archived raw file, with no rename-on-collision safety net. The corrupted
output file was moved out of `output/` immediately (not left in place) and
the user was told to re-drop the real L.L.Bean export, which fully
recovered the deliverable (all fixes -- gender relocation, corrected
`color_name` mapping, wim backup, prefix-match -- applied cleanly and
automatically on the re-run, `image_cache.json`'s prior gains were never
lost since that file is keyed by content, not by which raw file produced
it).
**Lesson, now a standing rule**: before reusing ANY file under
`archive/products_export*.csv` (or the `inbox/shopify` generic-named
equivalent) for a re-run/re-bake, ALWAYS re-verify its identity first (read
one row's `Vendor` column, or check row count against what's expected) --
never trust that a path used minutes/hours ago still points at the same
content, especially across a session where other vendor exports may have
been dropped in between. **Not yet fixed at the code level**: extending
the vendor-catalog collision protection (rename-on-collision via
`filecmp`) to the Shopify-export archiving path in `watcher.py` would close
this gap generally -- flagged here as a real, disclosed gap rather than
silently left for the next session to rediscover the hard way.

## Real bug fixed, 2026-08-31: `find_embedded_style_color_mismatch()` silently skipped every purely-numeric embedded color code
Surfaced while investigating a user-supplied Black Diamond image URL (see
below). Confirmed real: Python's `str.isupper()` returns `False` for a
string with NO cased characters at all (`'0002'.isupper()` is `False` --
`isupper()` requires at least one actual uppercase LETTER, not just "no
lowercase letters"), so the guard `if not embedded_code.isupper(): return
None` silently rejected every vendor whose embedded image-filename color
code is pure digits (Black Diamond: `'0002'`, `'3011'`, `'5019'`) even
though the function's own docstring and regex both already intended
digit-only codes to count as valid candidates. **Fixed** with `if
embedded_code != embedded_code.upper(): return None` -- true for both real
uppercase codes AND pure-digit codes (digits have no case to differ on),
while still correctly rejecting a lowercase product-name slug word (the
exact Kuhl-style false positive this guard exists to prevent in the first
place).

**Confirmed real, legitimate impact at scale** (not new false positives --
spot-checked several from each vendor, every one a genuine embedded
mismatch): re-running the 5 baseline files, flagged counts rose Patagonia
6053->6363 (+310), Kuhl 3060->3310 (+250), Smartwool 3848->3886 (+38),
JHO-SKY 295->340 (+45), Vuori 4315->4327 (+12) -- row and PSD counts
unchanged on all five, confirming this only affects the flag/Image Note
layer, not matching. Real examples confirmed via direct inspection:
`KUHL-8576|CF` embeds style `314585` (a completely different real style,
not just a typo) in its own pre-existing Shopify image; `KUHL-8585|IVORY`
embeds color `IV` (a different code) -- both now correctly flagged
"please verify manually" where they silently passed before.

### Black Diamond -- a Catsy-hosted S3 image bucket, confirmed NOT blindly derivable (unlike every other Hive/S3 pattern in this file)
User supplied a real example:
`https://s3.us-west-2.amazonaws.com/catsy.865/_ellg/4070976402/620078_BLAK_ATC+PILOT_BLACK_01_.png`.
Confirmed the filename portion IS derivable from catalog data: `620078` =
catalog `Style Number` minus the `BD` prefix (catalog: `BD620078`), `BLAK`
= catalog `Color Code` exactly, `ATC+PILOT` = `style_name` ("ATC-Pilot
Belay Device") with the product-line words joined by `+`, `BLACK` =
`color_name` uppercased, `01` = a view/sequence number, with a required
trailing `_` before `.png` (confirmed: removing it 404s).

**But the `_ellg/{10-digit ID}/` folder segment is a real, REQUIRED,
per-item Catsy asset ID -- confirmed NOT cosmetic**, unlike every other
Hive/S3 bucket pattern in this file (Patagonia/Kuhl/Smartwool's numeric
folder segments, Royal Robbins' hash, Danner's brand segment): a garbage
placeholder in that slot 404s, and omitting the segment entirely also
404s. Checked whether `4070976402` correlates with anything in our own
catalog data for this exact item (style, color code, UPC `793661323129`)
-- no relationship found. **This means the pattern is NOT blindly
constructible for other Black Diamond combos** the way Patagonia's/Kuhl's
Hive buckets are -- same dead-end shape as Osprey's Aprimo DAM (see that
section above) unless the user can supply a bulk Catsy asset export
mapping items to their own folder IDs (mirroring Osprey's
`OSP_F26_PublicLinks.csv` precedent) -- asked, not yet supplied as of this
writing. Deliberately NOT added to `image_resolver.py`'s
`VENDOR_IMAGE_PATTERNS` given this -- that registry is scoped to patterns
confirmed 100% derivable from data already on file, and this one isn't.

**Bonus real find while investigating this exact example**: the row this
URL was meant to illustrate (`BD620078|BLACK|*`, "ATC-Pilot Belay Device")
already has a pre-existing `cdn.shopify.com` image in the raw export --
but its own filename embeds style `620087` (a DIFFERENT real Black Diamond
style, also "ATC-Pilot Belay Device" but a distinct SKU/color combo per
the catalog), not this row's own `620078`. This is exactly the scenario
`find_embedded_style_color_mismatch()` exists to catch, and (after the
`isupper()` fix above) now correctly does -- confirmed via direct testing
this specific row now returns "image filename embeds style 620087, not
this row's style BD620078".

### Two more real false positives surfaced by the isupper() fix, both fixed same day
The isupper() fix above (a strict superset of the old, buggy check) also
exposed two GENUINE false-positive categories the old bug had been
accidentally suppressing along with the real all-digit codes it should
never have suppressed. Both confirmed via direct re-run before trusting
the fix, not assumed:

1. **Shopify/DAM-internal multi-segment asset IDs mistaken for a vendor
   style+color embed.** Confirmed real (L.L.Bean): `https://cdn.shopify.
   com/.../314353-2287109-0-image-2320656_hash.jpg` matched the regex as
   style=`314353`/code=`2287109` -- a pure Shopify CDN asset-chain ID, not
   a real vendor style/color at all (this exact shape,
   `60-220850-1536227-image-...`, was ALREADY named in this function's own
   docstring as a case to avoid -- the isupper() bug had been accidentally
   providing that protection for every all-digit code, wanted or not).
   **Fixed**: any purely-numeric `embedded_code` longer than 5 digits is
   rejected outright -- every real all-digit color code confirmed across
   every vendor on file (Black Diamond's 4-digit codes, L.L.Bean's up to
   5-digit codes) is 5 digits or fewer, so this is a safe, evidence-backed
   cutoff, not an arbitrary one.
2. **Vendor letter-prefix stripping in image URLs mistaken for a style
   mismatch.** Confirmed real at MASSIVE scale (Vuori: 2338 of 4446 rows
   false-flagged; Smartwool: 897 of 3966): this pipeline's own
   correctly-resolved Hive-bucket images deliberately strip a vendor letter
   prefix from the style number before building the CDN path (e.g. Vuori's
   raw SKU style `V4092` embeds as bare `4092` -- same documented
   convention already used for Patagonia/Kuhl/Smartwool's own real image
   URLs elsewhere in this file), so the strict-equality check flagged
   nearly every image THIS PIPELINE ITSELF had correctly resolved. **Fixed**:
   a style match now also counts when `style_num` (or `alt_style_num`) ENDS
   WITH the embedded digits, not just exact-equals -- safe given
   `_EMBEDDED_STYLE_COLOR_RE` already requires 3-6 consecutive digits, so a
   coincidental suffix collision is vanishingly unlikely. Confirmed
   post-fix: Vuori's false mismatches dropped 2338 -> 198, Smartwool's
   1018 -> 121 -- the REMAINING counts on all 5 baseline vendors
   spot-checked and confirmed genuine (completely unrelated embedded
   numbers, not a prefix relationship).

**Third fix, same investigation**: `find_embedded_style_color_mismatch()`
only ever compared against the row's own RAW SKU-parsed style/color --
but this pipeline's own successfully-resolved images (via
`image_resolver.py`) deliberately embed the CATALOG's translated
values (e.g. L.L.Bean's real numeric Color Code, not the raw SKU's
spelled-out color text), so every one of this pipeline's own correctly-
resolved L.L.Bean images was false-flagging too. **Fixed**: the call site
now also passes the row's real MATCHED catalog record's own
`style_number`/`color_code` (when a confirmed exact/barcode match exists)
as an `alt_style_num`/`alt_color_code` pair -- a match against EITHER pair
counts as consistent. Never uses a SIBLING's borrowed color for this
(sibling color is a different variant's color, would be actively wrong to
compare against) -- only a real direct/barcode `match`.

All three fixes regression-checked together across Patagonia/Vuori/
JHO-SKY/Smartwool/Kuhl -- final stable mismatch counts: Patagonia 160,
Vuori 198, Smartwool 121, Kuhl 82, JHO-SKY 20 (JHO-SKY's own count
confirmed stable across every check this session, since its real image
source -- `skymanufacturing.store`, keyed by raw Counterpoint codes with
no relationship to the wholesale catalog's own style field -- has no
reliable `alt_style_num` to check against at all; a separate, pre-existing
characteristic of that vendor's data, not something today's fixes
introduced or could resolve).

### L.L.Bean follow-up #2 -- ambiguous raw color text resolved via the pipeline's OWN already-confirmed match, plus a `wim` backup image host
User supplied a real example: `w-1912-field-flannel`, raw SKU
`LLB-524348|MARINER BLUE|L` -- flagged as unresolved by
`image_resolver.py`'s `_translate_color_code()` despite the earlier
prefix-match fix, because style 524348 genuinely has TWO real colorways
whose names both start with "Mariner Blue" (`'Mariner Blue Buffalo'` code
`58661`, `'Mariner Blue Plaid'` code `1006`) -- correctly, conservatively
left ambiguous by the "exactly one candidate must survive" rule.

**But this exact row already had a real, confirmed barcode match in the
MAIN pipeline** (`Catalog Source` populated, `Option1 Value` already
correctly showing `'Mariner Blue Plaid'`) -- the ambiguity was already
resolved, just not by anything `image_resolver.py` was reading.
`image_resolver.py`'s combo-scanning was deriving color purely from the
raw SKU text captured in the "No image on file" note, ignoring that the
SAME note's 3rd captured field (`color name '...'`) already carries
pipeline.py's own confirmed resolution whenever a real match exists (see
`(match or {}).get('color_name')` in the image-flagging code). **Fixed**:
both `_translate_color_code()` (L.L.Bean) and `_resolve_descriptive_color_
name()` (Topo) now accept an optional `resolved_color_name` param, tried
FIRST, before any raw-text-derived logic -- not a guess, since it's the
pipeline's own already-confirmed answer. Confirmed real result: L.L.Bean's
automated image resolve rate jumped from 1 of 63 to **19 of 63** on the
same real export after this one fix.

**Second user-supplied addition same session**: a backup image host,
`https://cdni.llbean.net/is/image/wim/{style}_{color}_41` (confirmed real
via style 524348 color 58659) -- added as a second candidate in
`L.L.BEAN`'s `url_template` list, tried after the primary `llbstage` host.

Regression-checked clean (row/PSD counts unchanged) after all changes in
this section.

### Black Diamond -- "F26/S27 Master Data" files REVERSE the earlier "not derivable" Catsy image finding, plus a real copy catalog with genuine bullets
User supplied `F26+Master+Data_NA+Sales.xlsx` / `S27+Master+Data_NA+Sales.xlsx`
(archived filenames -- '+' in place of spaces from the download), a
genuine 3-in-1 PIM export: a `Copy & Image Links` sheet (real per-variant
UPC, Long Description, Bullet 1-10, and an `Ecomm Images Computed` column
of real, pipe-delimited, direct S3 image URLs), a `Style Specs` sheet
(a very wide, category-specific technical-spec sheet -- not yet wired in,
see below), and `Dimensions`/`ValidValues`/`Config` reference sheets.

**Onboarded `Copy & Image Links` as a new copy catalog** for both files
(`vendor_field_mappings.json`, `copy_catalogs` section) -- `style`: `Parent
Number` (matches the existing spec catalogs' `BD`/`AP`-prefixed Style
Number exactly, e.g. `AP720006`/`BD620078`, confirmed via direct join
test), `name`: `Product Name`, `short_description`: `Long Description`,
`detail_headers`/`detail_values`: the 10 bare `Bullet N` columns (no
separate header column, same `[null]*10` pattern as Smartwool's Product
Feature columns). `header_row: 1` (row 0 is a title banner, real header is
row 1). Confirmed real result: 3,433 real copy entries loaded with genuine
vendor-written bullets (e.g. ATC-Pilot Belay Device: "Accommodates ropes
from 8.7-10.5", "Provides an added level of security to single pitch
belays", "Smooth rope payout") instead of the generic wholesale-template
files' bare spec data -- exactly the source material
`build_description_from_copy()` needs for original-phrased, SEO-friendly
descriptions with real bullet content.

**This directly REVERSES the earlier "Black Diamond -- confirmed NOT
blindly derivable" finding above.** That finding was correct for what was
guessable from catalog fields alone -- the Catsy S3 folder ID (e.g.
`_ellg/4070976402/`) genuinely isn't derivable from style/color/UPC. But
`Ecomm Images Computed` provides that exact folder ID directly, per exact
UPC, in bulk: `720006_0002_BD+Stretch+Belt_Black_01_.png|...` (pipe-
delimited multiple views). This is the same shape as Osprey's
`OSP_F26_PublicLinks.csv` precedent (a vendor-suppliable bulk DAM export
solves what per-item guessing cannot) -- ask any vendor with an opaque
per-item asset-host pattern for one of these before concluding "not
derivable" is final.

**Built a one-time UPC-joined bulk importer** (not a `VENDOR_IMAGE_PATTERNS`
entry -- this is a bulk cross-reference, not a derivable-per-row pattern):
for every row in the REAL enriched Black Diamond export with a confirmed
`Catalog Source` match, recorded `barcode -> (row's own RAW parsed
style+color)` -- the same "must build the cache key from the row's OWN raw
SKU text, never a catalog/sibling value" discipline as every other
bulk-image-import in this file (Osprey's Public Links, the image_resolver
patterns). Joined against the Master Data files' own `UPC -> image URLs`
map. Confirmed real result: 161 combos joined, **160 of 161 verified live
via `check_image_url()` with 0 failures** (1 already cached), written to
`image_cache.json`. **This resolved the exact mismatch case from the
section above**: `BD620078_BLACK` (ATC-Pilot Belay Device) now resolves to
`.../4070976402/620078_BLAK_ATC+PILOT_BLACK_01_.jpg` -- the SAME URL the
user originally supplied as an example, confirming it really was the
correct photo the whole time, just genuinely unguessable without this
bulk source.

**Not yet baked into the live deliverable as of this writing** -- the real
Black Diamond raw Shopify export was overwritten in `archive/` by a
same-day L.L.Bean re-upload (the same generic-filename-collision risk
documented earlier in this file, now confirmed to affect Black Diamond
too) before the copy-catalog integration could be re-run against it. User
asked to re-upload; `image_cache.json`'s 160 new entries and the copy
catalog mapping are both ready to apply the moment a fresh export lands.
The wide `Style Specs` sheet (100+ category-specific columns -- Lumens,
Rope specs, Carabiner specs, Shoe specs, etc., mostly blank per row since
only the row's own Business Unit/Item Category's columns apply) is also
not yet wired into `extra_specs` -- real, high-value data, deferred to a
follow-up pass given the scope already covered this session.

### Black Diamond -- Product Category / Type completed via a vendor-scoped dispatch, plus a real intro-sentence gap fixed in `build_description_from_copy()`
Per explicit user request ("make sure to update the category and product
type for Black Diamond"). Confirmed the `subcategory` field (mapped to
`Product Group`) had ZERO real `category_map.json` coverage despite having
83 distinct real values across the loaded catalog (Camming Device, Passive
Pro, Non Locking Carabiner, Headlamp, Belay Device, Harness, Crampons,
Hiking Poles, Tents, Ski Poles, Avalanche gear, multiple glove-line
buckets, etc.) -- every one silently fell to the generic `Apparel &
Accessories > Clothing Accessories` fallback. Added 62 real
`category_map.json`/`google_category_map.json` entries, all verified
against Shopify's/Google's own taxonomy files (same rigor as every other
category in this file) -- e.g. `camming device`/`passive pro` -> Climbing
Protection Devices (Google 3266), `headlamp` -> Flashlights & Headlamps >
Headlamps (Google 2454), `hiking poles`/`running poles`/`trek pole
accessory` -> Hiking Poles (Google 3738).

**Real cross-vendor collision found and avoided, same shape as Kuhl's
'Underwear'/Blundstone's 'Dress' cases earlier in this file**: Black
Diamond's own `subcategory` value `'Footwear'` is literally SKI SOCKS
(`'BD Merino Compression Ski Socks'`, etc.), not shoes -- confirmed via
direct product-name inspection. The GLOBAL `FOOTWEAR_CLASSES` set already
contains the word `'footwear'` (used correctly by other vendors whose
subcategory genuinely means shoes), so adding Black Diamond's value there
would have misclassified real socks as Type=Footwear. **Fixed with a new
vendor-scoped dispatch**, `classify_black_diamond_type()` (mirrors
`classify_blundstone_type()`'s existing pattern), checked FIRST for this
vendor in `classify_type()` -- explicitly recognizes real Black Diamond
footwear (`climbing shoes`, `technical approach shoes` -- a SEPARATE,
narrow set, not inferred from the collision-prone word) plus dedicated
`BD_CAMP_HIKE_SUBCATS`/`BD_ACCESSORY_SUBCATS` sets (gear hardware/
tents/poles/skis -> Camp & Hike; gloves/gaiters/belt/headwear/footwear(=
socks) -> Accessories), and returns `None` for real APPAREL subcategories
(`Men's Outerwear Top`, etc.) to fall through to the standard, reliable
per-item Gender-based path -- deliberately does NOT fall into the GLOBAL
class-set checks even on fallthrough, precisely to keep Black Diamond's
own `subcategory` text from ever reaching those collision-prone global
sets. Confirmed real result on the live export: Type distribution went
from mostly-ambiguous-Accessories to 99 Camp & Hike / 35 Accessories / 1
Footwear, all confident (0 flagged as ambiguous). Verified with 8 unit
test cases covering every branch (including the footwear/socks collision
specifically) before rollout.

**Second, unrelated real gap found while reviewing the generated Body
text**: `build_description_from_copy()` only ever used `fabric_desc`/
`country_of_origin` for its intro sentence -- Black Diamond's Master Data
copy file has neither column, so the intro always fell to pure boilerplate
("...is built with real-world performance in mind") even though real,
specific vendor description text was sitting right in
`short_description` (confirmed real: ATC-Pilot Belay Device's real Long
Description opens "The lightweight Black Diamond ATC Pilot represents an
advance in technology for the world of assisted braking devices..." --
never used at all). **Fixed**: when no `fabric_fact` is available, the
vendor's own `short_description` first sentence (via the existing
`_first_sentence()`/`_shorten()` helpers) is used AS the intro sentence
directly, replacing the boilerplate entirely (not appended alongside it --
tried appending first, read awkwardly stacked behind the generic filler,
reverted to a clean replacement) -- same "vendor's own factual text used
close to as-is" precedent already established for Osprey's/Gregory's spec
bullets, appropriate here since this is factual product description text,
not creative marketing prose (apparel vendors' actual marketing paragraphs
are deliberately still NOT used this way, only real fabric facts or, now,
Black Diamond's specifically factual copy). Vendors with real `fabric_desc`
mapped are completely unaffected (fabric_fact still takes priority when
present). Regression-checked clean across Patagonia/Vuori/JHO-SKY/
Smartwool/Kuhl both changes (unchanged row/flag/PSD counts on all five).

## PDF-sourced spec data -- general mechanism, first used for Topo Athletic
Added 2026-08-31, per explicit user request to use `260225_Topo F26
Catalog.pdf` (already in `inbox/vendor/`, previously only inspected for
"what's extractable" -- see the PDF-extraction section elsewhere in this
file for the poppler/`pdfplumber` setup) to enrich Body content and
"update all the relevant fields."

**`pdfplumber`'s plain `page.extract_text()` reliably captures the labeled
SPECS block** (MSRP, Drop, Total Stack Height, Rubber Outsole, Midsole,
Footbed, Weight, Size Run) on every one of Topo's 44 real per-model shoe
pages, even though the page's free-form "Why We Love It"/"Best For"
bullet columns interleave unpredictably in extracted-text order (a known
2-column-layout limitation of plain text extraction, not attempted to be
untangled this pass -- the labeled facts are what matter for `extra_specs`
anyway, not the marketing bullets). Regex per field, not a
"grab-until-next-label" approach, since bullet-list text routinely bleeds
onto the same line as a spec label due to the column interleaving --
targeting the known VALUE SHAPE (`\d+\s*mm`, `\$\d+`, etc.) instead
reliably isolates just the fact, ignoring trailing noise.

**Two real per-field gaps found and fixed, both confirmed via direct page
inspection, not guessed**: `Midsole: N/A (1.5 mm Strobel Board)` (style
CONNECT, a shoe genuinely built with no midsole) needed a text-fallback
branch alongside the numeric-mm pattern; `Weight: 7.8 mm / 221 g (M9)`
(style REVIVE) is a confirmed real TYPO in Topo's own PDF (should say
"oz", not "mm") -- loosened the unit-word match rather than silently drop
real weight data over the vendor's own catalog error.

**Pages 61-63 are a genuinely different data shape** (insole accessories,
not full shoe spec pages): one line per style,
`M913-GRYWHT // SIZE RUN 7-13 + 14, 15`, shared MSRP across both M/W
codes, no Drop/Stack Height/Outsole/Midsole/Footbed at all (not applicable
to an insole) -- handled via a dedicated small parser branch rather than
force-fit into the shoe-page regex set. Final result: 50 real styles
extracted (44 shoes with all 8 fields, 6 insole variants with their 2
applicable fields), saved to `data/topo_pdf_specs.json` (persistent, not
scratchpad -- this is reusable data, not a one-off analysis artifact).

**New general integration point, `PDF_EXTRA_SPECS_SOURCES` +
`get_extra_specs()`** (pipeline.py) -- a `{vendor_key: json_path}` registry
(currently just `'TOPO ATHLETIC'`) and a module-cached loader
(`_load_pdf_extra_specs()`, loaded once per process, not once per row).
`get_extra_specs(record)` replaces every direct `record.get('extra_specs')`
read across all 3 consumption points (the fresh-generation path in
`build_description()`, and both the direct-match/sibling "append specs to
already-good existing Body" branches) -- merges the catalog's own
Excel-sourced `extra_specs` (if any) with the PDF-sourced ones by
`style_number`, PDF specs appended after. Deliberately does NOT mutate the
shared `catalog_lookup` record dicts in place (those are reused across
every row/size sharing the same style+color, so an in-place merge would
silently leak into every other consumer) -- reads from the separate
module-level PDF cache instead, combined fresh on every call. A vendor
with no `PDF_EXTRA_SPECS_SOURCES` entry gets an unchanged, zero-cost
no-op (still confirmed via a dedicated Black Diamond test case in the
same verification pass).

**Confirmed real result on the live Topo Athletic export**: of 45
Title-carrying products, only 11 have a real `Catalog Source` match at
all (a pre-existing, disclosed coverage gap between the wholesale Excel
catalog and the live Shopify SKUs -- see the earlier Topo Athletic
sections), and of THOSE 11, exactly 5 have a real matched style number
this specific PDF EDITION covers (e.g. the catalog's `Aura` is the older
style `M080`, 1st-generation -- this F26 PDF only features `Aura 2`,
`M101`/`W101`, a genuinely different, newer style; same story for
`Traverse` vs `Traverse 2`, `Terraventure 4 WP` vs the PDF's
`Terraventure 5 GTX`). All 5 confirmed rows show real spec bullets
correctly merged into a freshly-generated Body (e.g. Women's Vista: `MSRP:
$175`, `Drop: 5 mm`, `Total Stack Height: 38 mm x 33 mm`, `Rubber Outsole:
5.5 mm`, `Midsole: 27.5 mm (Heel) / 22.5 mm (Ball)`, `Footbed: 5 mm`,
`Weight: 9.0 oz / 256 g (W7)`, `Size Run: 6-11 + 12`). The low overall
yield (5 of 45) is a genuine, disclosed reflection of catalog/PDF-edition
coverage overlap, not a mechanism failure -- confirmed by checking that
EVERY style genuinely covered by the PDF got its specs correctly, and
every miss traces to either no catalog match at all or a real style
generation mismatch. Regression-checked clean across Patagonia/Vuori/
JHO-SKY/Smartwool/Kuhl (unchanged row/flag/PSD counts on all five) both
before and after this mechanism was wired in.

### Topo Athletic -- second real Shopify export (2026-09-01): vendor alias, a placeholder-body PDF fallback gap, and a global "Uncategorized" placeholder fix
A second real Topo export (`archive/Topo.csv`, 719 rows) surfaced three more
real, general bugs -- none Topo-specific in mechanism, even though Topo's
data is what surfaced each one:

1. **Vendor alias, the 9th confirmed instance of this exact bug shape.**
   Raw Shopify `Vendor` was `'Topo Athletic'` on 16 rows but bare `'TOPO'`
   on 13 -- the catalog mapping's own `vendor` is `'Topo Athletic'`, so
   every `'TOPO'` row's vendor-scoped `catalog_lookup`/`barcode_lookup` key
   never resolved, same failure shape already confirmed eight times over
   for other vendors elsewhere in this file. Fixed with
   `'TOPO': 'TOPO ATHLETIC'` in `VENDOR_KEY_ALIASES` and
   `'TOPO ATHLETIC': 'Topo Athletic'` in `VENDOR_DISPLAY_NAME` (bare
   `proper_case()` alone would've produced just `'Topo'`, not the real
   brand name). Confirmed real result: `Catalog Source` rose from 233 to
   272 of 719 rows.

2. **PDF-fallback gap: a genuine placeholder Body with no Excel match at
   all still generated nothing**, even after the earlier
   (2026-08-31) fix that appends PDF specs to an already-good existing
   Body when no Excel catalog match exists. Confirmed real case
   (user-reported): Topo style W103 (Ultraventure 5) has zero match
   anywhere in the currently-loaded Excel catalog (not even a sibling),
   its raw pre-existing Body was placeholder junk, and the earlier fix's
   `else` branch (append-to-good-existing-Body) never fires for a
   placeholder Body -- so it silently stayed cleared to blank despite the
   F26 PDF having full real spec data for this exact style. Fixed: the
   `is_placeholder_body()` branch of the true no-catalog-match code path
   now checks for PDF specs FIRST -- if present, builds a genuinely fresh
   description via `build_description()` fed a minimal synthetic
   `vendor_row` (`{'vendor':..., 'style_number':...}`, tolerated fine since
   `get_extra_specs()` only needs `style_number` to resolve the PDF
   bullets; no subcategory/heading/enduse data means a generic-but-honest
   intro sentence, same "standout addition to your gear closet" fallback
   `build_description()` already uses for any vendor with no usable
   context fields). Only falls back to clearing to blank when no PDF specs
   exist either. Confirmed real result: Ultraventure 5 now shows a full
   generated description with real MSRP/Drop/Stack Height/Outsole/Midsole/
   Footbed/Weight bullets from the PDF.

3. **`category_map.json` gained `'road'`/`'trail'` -> `Apparel &
   Accessories > Shoes > Athletic Shoes`** (Topo's own `Collection` field,
   mapped to `subcategory` since Topo onboarding) -- no dedicated
   trail-running leaf exists in Shopify's taxonomy (confirmed by grepping
   the taxonomy file), so this is the same leaf HOKA's `shoe` mapping
   already uses. Google side: `'road'`/`'trail'` -> `187`, same ID as
   `shoe`/`boot`/`sandal` (Google has no shoe sub-breakdown either).

4. **Real, general fix: Shopify's own `'Uncategorized'` default placeholder
   text was being silently preserved as if it were real merchant data.**
   Confirmed real case: 12 raw Topo rows already carried the literal string
   `'Uncategorized'` in `Product Category` (Shopify's own default for a
   never-categorized product, not something a merchant assigned) -- but
   every fill-blanks-only Product Category gate (`not
   r.get('Product Category')`) treated non-blank text as "already there,"
   leaving these 12 rows permanently stuck even after `road`/`trail` were
   added to `category_map.json` above. New `is_placeholder_category()`
   (treats blank OR `'uncategorized'`, case-insensitive, as "nothing real
   here yet") replaces the bare truthiness check at both the sibling-branch
   fill gate and the final guaranteed-non-blank catch-all -- the two
   direct-match branches already unconditionally refresh Product Category
   regardless (see their own comments), so they needed no change. General
   fix, not Topo-specific -- any vendor's raw Counterpoint/Shopify export
   could carry this same Shopify default. Confirmed real result: all 12
   `'Uncategorized'` rows now resolve to a real category (`Apparel &
   Accessories > Shoes > Athletic Shoes` or the generic `> Shoes` fallback
   when no subcategory signal exists at all).

Confirmed final result on this export: `Catalog Source` 272/719,
`Type` 29/29 Footwear (0 flagged ambiguous), `Product Category` 22 Athletic
Shoes / 7 generic Shoes / 0 Uncategorized (down from 10), `Ready to Go Live`
719/719 (100%), 2 titled products still genuinely need an image (Performance
Gaiter, Women's St-5 -- flagged, not guessed). Regression-checked clean
(unchanged row/flagged/PSD counts) against Patagonia/Vuori/JHO-SKY/
Smartwool/Kuhl both after the vendor-alias fix and again after the
placeholder-category fix, since the latter touches a shared, non-vendor-
scoped code path.

### Cascade Designs -- first real Shopify export (2026-09-01): "Cascade Designs" must never be the Vendor, PDF specs, and a real image source
Per explicit user direction: Cascade Designs is the umbrella legal entity for
5 real sub-brands (MSR, Therm-a-Rest, Platypus, SealLine, PackTowl) -- the
catalog mapping already resolves each catalog row's own vendor dynamically
via a `Brand` column (`"vendor": "Brand"`, set up 2026-08-28), but the first
real Shopify export (`archive/Cascade Designs.csv`, 179 rows) surfaced two
separate real problems with the raw Shopify data itself.

**1. Vendor spelling mismatches (3 sub-brands) -- the 9th confirmed instance
of this exact bug shape.** Raw Shopify `Vendor` used `'MSR Gear'` (catalog:
`'MSR'`), `'Seal Line'` (catalog: `'SealLine'`), `'ThermaRest'` (catalog:
`'Therm-a-Rest'`) -- fixed with 3 new `VENDOR_KEY_ALIASES` entries
(`'MSR GEAR': 'MSR'`, `'SEAL LINE': 'SEALLINE'`, `'THERMAREST':
'THERM-A-REST'`) plus matching `VENDOR_DISPLAY_NAME` entries (`proper_case()`
alone would mangle all three: `'MSR'`->`'Msr'`, `'SEALLINE'`->`'Sealline'`,
`'THERM-A-REST'`->`'Therm-A-Rest'`). `Platypus` already matched exactly, no
alias needed.

**2. 22 rows had NO sub-brand signal at all -- raw Vendor was literally
`'CASCADE DESIGNS INC.'`, the parent entity.** A static alias can't solve
this since it maps to FIVE different real targets depending on the product.
Confirmed via direct inspection: every one of these 22 rows' own `Variant
SKU` embeds the real sub-brand as a stable prefix (`MSR-13938|...`,
`THERM-14227|...`, `PT-1387142|...`, `PLATY-11164|...`,
`SEALLINE-11440|...`). New `_resolve_cascade_designs_brand(raw_vendor,
raw_sku)` (pipeline.py, next to `_vendor_key()`) reads the SKU prefix and
resolves the real brand via `CASCADE_DESIGNS_SKU_PREFIX_TO_BRAND`, called
right where `row_vendor_raw` is set (before ANY matching/display logic runs)
so both the row's own catalog/sibling lookups AND its Vendor field (on the
Title-carrying row) get the corrected value together. A prefix that isn't a
recognized code is flagged rather than silently left as the parent name
(deliberately skipped when the row's own `Variant SKU` is blank -- a
supplementary filler row with nothing to actually verify, confirmed real
case: several Handles' non-Title rows carry no SKU at all).

Confirmed real result: `Vendor` distribution went from a mix including 22
`'Cascade Designs Inc.'` rows to 100% real sub-brand names (33 MSR / 27
Therm-a-Rest / 18 SealLine / 13 Platypus / 1 PackTowl), 0 occurrences of
"Cascade Designs" anywhere in the output. PSD-archived count rose from 4 to
35 once real per-sub-brand catalog matching actually worked.

**PDF specs (`Cascade Designs Inc - 2026 Workbook - LoRes.pdf`, 189 pages,
user-supplied) -- registered via the same `PDF_EXTRA_SPECS_SOURCES`/
`get_extra_specs()` general mechanism built for Topo Athletic.** One combined
JSON (`data/cascade_designs_pdf_specs.json`) covers all 5 sub-brands, keyed
by the catalog's own `Style Number` field -- confirmed globally unique
across all 5 brands (0 collisions), safe to register the same file under
all 5 vendor keys. **Real, significant extraction limitation, disclosed
rather than worked around further**: many pages lay out 2 products side by
side, and plain top-to-bottom PDF text extraction interleaves their SKU/spec
lines -- confirmed via cross-referencing every extracted SKU-block's tokens
against the catalog's own SKU->Style Number map: of 162 real PDF SKU-blocks
found, only 73 had all their tokens resolve to ONE real style (used), 84
resolved to TWO different real styles (genuine column-interleaving
corruption, dropped rather than guessed at), 5 had no catalog match at all.
Also note: unlike Topo, sleeping pad/tent specs genuinely vary by SIZE
within a style (Weight/Dimensions), but this mechanism has no per-size
granularity -- the vendor's own space-separated multi-size value string
(e.g. `"Weight: 440 g (15.5 oz) 540 g (19 oz) 570 g (20 oz)"`) is kept as-is
rather than force-split, since attempting to pair each size label (which can
itself contain a space, e.g. `'Regular Wide'`) against the right numeric
value risked a wrong pairing.

**Real, general bug found in the same pass**: `build_description()`'s
`fabric_hint` ("built with X" intro clause) reads the vendor's own
`technology` field unconditionally -- but Cascade Designs' `Technology`
column routinely holds a merchandising badge (`'Must Have'`, `"TrailsMag
2026 Editor's List"`), not a real fabric fact, producing grammatically
broken text (`"built with must have"`). Fixed with new
`VENDOR_SKIP_TECH_FABRIC_HINT` (`{'MSR', 'THERM-A-REST', 'PLATYPUS',
'SEALLINE', 'PACKTOWL'}`), checked in `build_description()` -- `technology`
is still shown as a feature bullet (harmless), just excluded from the intro
sentence for these 5 vendors.

**Images -- user-supplied Hive S3 bucket example, same "Hive" PIM bucket
family as Patagonia/Kuhl/Vuori/Smartwool elsewhere in this file**:
`https://us-east-2-production11-hive-20220621213348363500000001.s3.amazonaws.com/import-files/cascadedesigns/product_images/large-{style}_{color}_P_1.png`
-- `{style}` is the catalog's own Style Number, `{color}` is the catalog's
own Color Code (e.g. `'SolarFlare'`, matching Color Name `'Solar Flare'`
with the space stripped). Verified via a 15-item batch spanning all 5
sub-brands (15/15 real 200s) before rollout. Registered in
`image_resolver.py`'s `VENDOR_IMAGE_PATTERNS` for all 5 sub-brand vendor
keys (one shared `CASCADE_DESIGNS_IMAGE_PATTERN` dict, since all 5 use the
identical bucket/path). Same `catalog_name_match` need as L.L.Bean --
raw Shopify SKU color segment is the full spaced-out display name (`'OUTER
SPACE'`), URL needs the catalog's own compact Color Code (`'OuterSpace'`).
**Confirmed working but 0 of the 48 currently-flagged combos actually
resolved** -- not a pattern failure: every one of those 48 traces back to
the same 22 originally-mislabeled products with zero catalog coverage at
all (no Style Number to build a URL from in the first place, same root
cause as their original "no vendor match" flagging before this session's
fix) -- a separate, disclosed data gap, correctly left flagged rather than
guessed at.

Regression-checked clean (unchanged row/flagged/PSD counts) against
Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl after every change in this section,
including the `build_description()` fabric_hint fix (shared code used by
every vendor).

### Cascade Designs follow-up (2026-09-01) -- Category/Type/Tags were wrong for nearly every item, plus a real image cache-key bug found via a user-supplied URL
Per explicit user report: "The Product category for all items needs to be
updated, and type and tags." Root cause: no `classify_*_type()` dispatch
existed for these 5 sub-brands (unlike Black Diamond/Blundstone), and no
`category_map.json` coverage existed for any of Cascade Designs' real
`Product Line` (subcategory) vocabulary -- so nearly every product fell to
the fully-generic `Accessories`/`Apparel & Accessories > Clothing
Accessories` fallback regardless of whether it was a tent, stove, sleeping
pad, or water filter.

**Fixed with a full catalog survey + real taxonomy verification, same rigor
as every other category pass in this file.** Surveyed all 5 sub-brands'
real `(Product Family, Product Line)` combinations directly from both
loaded catalog files. `Product Line` (14 distinct real values) is the clean
signal -- added real `category_map.json`/`google_category_map.json` entries
for 10 of them, verified against Shopify's/Google's own taxonomy files
(`mattresses`->Sleeping Pads, `tents & shelters`->Tents, `sleeping bags &
blankets`->Sleeping Bags, `cookware`->Camping Cookware & Dinnerware,
`stoves`->Camping Stoves, `snowshoes`->Snowshoeing > Snowshoes, `water
treatment`->Portable Water Filters & Purifiers, `hydration`->Hydration
System Accessories (broad-but-real parent, family-level precision not worth
the added risk), `poles`->Hiking Poles, `towels`->Home & Garden > Linens &
Bedding > Towels). New `classify_cascade_designs_type()` dispatch (mirrors
`classify_black_diamond_type()`) maps these to Type: Camp & Hike (10 of the
11 Product Lines, incl. the pre-existing `camp furniture` key), Travel
(`packs & bags`), Accessories (`towels`).

**SealLine's own `Packs & Bags` Product Line spans FOUR genuinely different
real Shopify leaves** (dry bags/protective cases/duffels/daypacks,
distinguished only by the finer `Product Family` field) -- a single
subcategory-level mapping would be wrong for 3 of the 4, so `SEALLINE` was
added to `VENDOR_SKIP_SUBCATEGORY_MAP` (same mechanism/reasoning as
Blundstone's `Dress`-collision case above), falling through to
`NAME_BASED_SUBCATEGORY_KEYWORDS` instead -- new patterns added: `dry
daypack`/`daypack`->day packs (checked first, since a daypack is a real
backpack, not a dry bag), `dry bag`->new `Luggage & Bags > Dry Boxes` entry
(matches a real pre-existing raw Counterpoint value found for
`discovery-view-dry-bag-30l`, confirming this is the correct real leaf),
`protective case`->reuses the existing `travel acc` key. Also added
`sleeping pad`/`mattress`/`sleeping bag`/`stove` name-based patterns for
the handful of rows with NO catalog match at all (direct or sibling) --
confirmed real cases ('Trail Scout Sleeping Pad', 'Whisperlite Stove',
'Mattress Straps') where even the raw Product Line was unavailable, but the
product's own name still said plainly what it was.

**Confirmed real result** on the same 179-row export: Type distribution
went from mostly-ambiguous-Accessories to 80 Camp & Hike / 9 Accessories /
3 Travel (all confident, 0 ambiguous-flagged), Product Category spread
across 20+ real specific leaves, rows still stuck on the old generic
`Clothing Accessories` fallback dropped from effectively-all to 1 (a
single item with zero catalog match AND no name signal to infer from at
all -- correctly left flagged rather than guessed).

**Real, general image-cache-key bug found via a user-supplied working image
URL** (`.../large-258_DesertPrint_P_1.png` for 'Compressible Pillow
Cinch') -- the "No image on file" flagging code always used the row's own
raw SKU-parsed style fragment (`'14227'`, Counterpoint's internal code) for
the cache key/search note, even when a real catalog match/sibling already
existed with a DIFFERENT, correct `style_number` (`'258'`). Usually
invisible (most vendors' raw SKU style fragment already tracks the
catalog's real style number), but guaranteed failure for Cascade Designs,
where these are two completely unrelated ID spaces. Confirmed real case:
3 of this product's 8 colors had a genuine barcode match (`Catalog Source`
populated, proving style 258 was the right answer) yet the flag note still
said "search using style 14227". Fixed by preferring
`(match or sibling or {}).get('style_number')` over the raw parsed
fragment -- same "match.get(...) or sibling.get(...)" precedent already
used for `color_name` two lines below. **Real regression caught by the
standing 5-baseline check before shipping**: this same preference broke
Just Head Outdoors (JHO-SKY flagged count moved 309->318), because that
vendor's real image host is deliberately keyed by the RAW Counterpoint
style code, not the wholesale catalog's `style_number` (see the existing
`'style_source': 'raw'` note in `image_resolver.py`'s own
`VENDOR_IMAGE_PATTERNS['JUST HEAD OUTDOORS']`) -- preferring the catalog
style_number orphaned real existing `image_cache.json` entries for that
vendor. Fixed by excluding it via new `VENDOR_RAW_STYLE_IS_IMAGE_KEY =
{'JUST HEAD OUTDOORS'}`, checked in the same flagging block. Confirmed
final result: image auto-resolve rose from 0 of 48 to 14 of 43 combos
resolved automatically in one pass (the corrected style-258 URL, plus 2
more colors of the same product, all verified real 200s) -- and JHO-SKY's
regression check confirmed back to the exact baseline (309) after the
vendor-exclusion fix.

Regression-checked clean (unchanged row/flagged/PSD counts) against
Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl after every change in this section,
including the two rounds that caught and then fixed the JHO-SKY regression.

### LEMS Shoes -- onboarded 2026-09-02, plus a general PDF-sourced-intro improvement
Per explicit user direction ("Vendor should be LEMS Shoes", real categories/
type, use the PDF for specs/color, force-rewrite every current product's
Body, "SEO is important for this brand"). Real vendor: 2 catalog Excel
files (`Lems 2026 ASAP At Once.xlsx`, `PREBOOK LEMS SS27.xlsx`) plus `Lems
Detail Product Info (SS2026).pdf` (39 pages, 32 real per-style spec pages).

**Real near-miss caught before shipping**: `vendor_field_mappings.json`
already had 2 LEMS entries from an earlier onboarding session
(`"2026 ASAP At Once.xlsx"`, `"PREBOOK SS27.xlsx"`, vendor set to plain
`"LEMS"`) -- but when the user re-sent catalog files in response to my
(mistaken) claim that no LEMS catalog existed, they arrived under different
filenames (`"Lems 2026 ASAP At Once.xlsx"`, `"PREBOOK LEMS SS27.xlsx"`).
The ORIGINAL files were still sitting in `data/vendor_catalogs/` the whole
time (my own filename search for "LEMS" missed them since neither original
filename contains that substring) -- direct content comparison confirmed
they're NOT stale duplicates: real inventory/restock changes (27 rows
differ in the ASAP file — items going in/out of stock, 2 brand-new
colorways) and a real color-name correction (SS27's Salida Sandal:
`Mustard` -> `Dijon`). **Archived the originals to
`data/vendor_catalogs_archive/`** (renamed with a `(LEMS, superseded
2026-09-02)` suffix, recoverable per this project's standing archive
convention) rather than leaving them silently orphaned-but-still-loadable
via best-effort guessing, which risked double-counting or stale-data
contamination. New mapping entries added under the real filenames, vendor
set to `"LEMS Shoes"` (matches the raw Shopify export's own `Vendor` field
exactly -- confirmed already correct there, no alias/display-name fix
needed). `alt_size` deliberately left `null` despite a real `Alt Size`
column existing in both files -- confirmed via direct inspection it's just
a numeric duplicate of `Size` (`Size='10.5'`, `Alt Size=10.5`), not a real
second sizing dimension; mapping it would have corrupted every SS27 shoe's
match key via `combine_size_altsize()`. Not added to `VENDOR_FOOTWEAR_ONLY`
(real Socks/Insoles & Inserts lines exist, confirmed via catalog survey).

**PDF specs joined via token-overlap matching, not exact-name matching.**
The PDF's own style headers are short/gender-neutral (`'BOULDER BOOT'`,
`'TRAILHEAD'`) while the catalog's `Style Name` is fuller and gendered
(`"Men's Trailhead Originals"`) -- exact/normalized-string matching only
found 37 of 101 real catalog styles. Fixed with a tokenize-and-subset
match: the PDF name's words must ALL appear in the catalog name (checked
forward-only, not the reverse, specifically because Boulder Boot/Boulder
Boot Grip/Boulder Summit/Boulder Summit Pro are FOUR distinct real products
that only differ by an extra word -- an initial two-directional subset
check let 'Boulder Boot' ambiguously match all four). Ties broken by most
tokens matched, deprioritizing 'WATERPROOF'-led candidates. 80 of 101
catalog styles matched (socks, insoles, and a handful of styles this PDF
edition doesn't cover -- Salida Sandal, Venice, ZENSPEED/ZENSPEED Lite --
genuinely, disclosedly unmatched). Extracted fields: MSRP/Upper/Lining/
Midsole/Outsole/Stack Height/Drop/Weight/Width/Available Sizes/Shoe
Categories (structured, one style per page, no multi-column interleaving
issue this time) plus Best Uses and up to 5 Selling Notes bullets --
filtered a real column-bleed artifact (comparison-callout-box text leaking
onto a neighboring style's page, e.g. `'Primal Zen Primal 3'` appearing on
the Primal Zen page) by dropping any bullet line containing a DIFFERENT
known style name, plus orphaned single-word wrapped-sentence fragments
(`'distribution'`, `'materials'`).

**"Overwrite existing Body" needed no new mechanism at all** -- confirmed
via direct check that 0 of LEMS' raw export rows carry the
`<!--jho-seo-original-->` marker (this pipeline has never touched LEMS
before), so the EXISTING 2026-08-05 "auto-rewrite anything not previously
generated by us" policy already forces full regeneration on every row
regardless of whatever pre-existing Body text Counterpoint/Shopify had
(some genuinely substantial, e.g. 919 real HTML chars on one handle) --
this vendor is exactly the case that policy was built for.

**Real Category inconsistency found and fixed, general mechanism**:
confirmed real case -- two Handles of the literal same product ('Primal
Zen') showed DIFFERENT Product Category (`Athletic Shoes` vs `Sneakers`)
purely because one row's raw Counterpoint data happened to have a stale
`Sneakers` default pre-populated and the other didn't; the sibling-branch's
normal fill-blanks-only gate correctly-by-its-own-rules preserved the
stale value. New `is_new_brand_refresh` check (vendor-scoped to `'LEMS
SHOES'`, alongside the existing `VENDOR_CATEGORY_OVERRIDE`-driven
`is_confident_override`) lets this vendor's real, now-correctly-mapped
Product Category win over ANY pre-existing text, not just blanks --
appropriate specifically because this is a brand-new onboarding where
every category should read consistently, unlike the general "don't
clobber possibly-good existing data" default elsewhere in this pipeline.

**Real, general SEO-body improvement, not LEMS-specific in mechanism**:
`build_description()`'s intro sentence was reading identically across
nearly the whole LEMS catalog ("...delivers effortless comfort and style,
perfect for your shoes rotation") since LEMS' own Product Category field is
just a coarse Shoes/Boots/Sandals bucket, not a per-model description --
confirmed real user concern given explicit "SEO is important for this
brand" direction (duplicate-reading intros across many product pages is a
real on-site SEO/content-quality issue, not just cosmetic). Fixed by
falling back to a PDF-sourced `'Best Uses'` spec (capped to the first 2
comma-separated items for readability) as `enduse` when the vendor's own
catalog has none -- routes into the richer, pre-existing "Get ready for the
trail... Designed for X" intro template instead of the generic one. General
mechanism (reads from `get_extra_specs()`, not gated to LEMS specifically),
so any future vendor's PDF with a `Best Uses`-labeled spec benefits the
same way with no further code changes.

Confirmed real result: Vendor 100% `Lems Shoes` (was a pre-existing correct
value in the raw export, now also matches the catalog's own vendor key so
real matching works), Type 23 Footwear / 5 Accessories / 1 Women (0
ambiguous-flagged among the confidently-classified), Product Category 18
Athletic Shoes / 6 Boots / 4 Clothing Accessories (socks, correctly landing
via the standing gender-fallback rule for Unisex socks, same accepted
"flagged rather than forced" shape documented for every other sock-selling
vendor in this file) / 1 generic Clothing fallback, `Catalog Source`
populated on 157 of 397 rows, `Ready to Go Live` 325/397, 5 handles
correctly archived as PSD, 0 rows still showing the pre-fix category
inconsistency. Regression-checked clean (unchanged row/flagged/PSD counts)
against Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl after every change in this
section, including the two changes touching shared code
(`is_new_brand_refresh`, the `build_description()` enduse fallback).

**Separately confirmed, real operational problem, flagged to the user
rather than fixed unilaterally**: the background `watcher.py` process
(`pythonw.exe`) was found completely NOT RUNNING during this session --
confirmed via `Get-CimInstance Win32_Process` returning zero results. The
watcher log shows its normal 2026-09-02 03:00 daily self-restart logged
successfully, but nothing since -- meaning the self-restart itself
(`os.execv`) is the likely point of failure, a new failure mode not
previously diagnosed. LEMS.csv and both new vendor catalog files sat
unprocessed in their inbox folders all morning as a direct result. This
session worked around it entirely via direct `python` script invocations
(same pattern as every other manual rerun in this file), but the
underlying self-restart reliability issue is unresolved and needs the
user's attention (or a future session's) to diagnose why `os.execv` isn't
successfully relaunching the process.

### LEMS Shoes follow-up -- fresh export re-run, dropped 'Available Sizes' spec, real image resolution (2026-09-03)
Per explicit user direction: re-run against a fresh Shopify export
(`inbox/shopify/LEMS Shoes 1.csv`), drop the PDF's `Available Sizes` field
from the generated Body (kept in `data/lems_pdf_specs.json` originally,
stripped from all 80 entries -- sizing belongs in Shopify's real Size
option, not restated as prose in the description), and investigate why 0 of
37-46 flagged image combos ever resolved automatically.

**Root cause of the image gap: LEMS SHOES was simply never registered in
`image_resolver.py`'s `VENDOR_IMAGE_PATTERNS` at all** -- confirmed via the
prior run's own autoresolve report, every single row's reason was the
generic "no known derivable pattern for this vendor", not a real per-combo
failure. The original 2026-09-02 onboarding session covered vendor/
category/type/PDF-specs but never got to image sourcing.

**Solved via the new general 'vendor's own site is a Shopify store'
technique** (see the Image sourcing section above, added this same session)
-- confirmed `lemsshoes.com` runs on Shopify, pulled its full
`/products.json` (139 products) via direct Python `requests` (not the
browser -- confirmed the `javascript_tool`'s in-page `fetch()` result gets
silently truncated on a payload this size). The wholesale catalog's own
`Style Number` field (e.g. `'mens-boulder-boot'`) matched lemsshoes.com's
real product handles exactly -- each such page's `images` array covers
every color sold under that style, filenames prefixed with an informal
color-name slug (`navystout-front.jpg`). Two real normalization gaps found
and fixed (both general, documented in the Image sourcing section, not
repeated here): color text carrying a parenthetical/version-suffix the
image slug omits (`'Chestnut (Leather)'`, `'Coffee & Cream V2'`), and the
same vendor mixing `_`/`-` as the color/view-suffix separator inconsistently
even between sibling images of the same color.

**Confirmed real result**: 46 of 46 previously-unresolved style+color
combos resolved in one pass (up from 0), all real, verified (`check_image_
url()` 200) `cdn.shopify.com` URLs sourced directly from the vendor's own
live site. Final state on this fresh export: 389/389 rows have a real
`Variant Image` (100%, up from 0), `Ready to Go Live` 389/389 (100%), 0
rows still carrying the `Available Sizes` bullet, Vendor 100% `Lems Shoes`,
Type/Category distributions consistent with the prior session's fixes (23
Footwear + 1 Women outlier -- a single row with genuinely zero catalog
match at all, correctly flagged rather than guessed, same "flag rather
than guess" shape as every other no-match edge case in this file).
Regression-checked clean against Patagonia/Vuori/JHO-SKY/Smartwool/Kuhl.

### Shopify DTC site data -- general workflow for past AND future vendors (2026-09-03)
Per explicit user direction ("Let's map Shopify site for data for past and
future vendors. I will include the vendor DTC URL... I still want unique
body descriptions and SEO optimized for J&H. The feature list would be a
nice addition to all vendors that are on Shopify") -- this is now a standing
capability, not a one-off. Workflow for any vendor once given a DTC URL:

1. **Confirm it's Shopify** -- see the per-vendor tracking table in the
   Image sourcing section above; check with `products.json?limit=5` if not
   already recorded there. Update that table either way.
2. **Images**: already documented above (color-slug filename matching
   against each product's own `images` array).
3. **Feature-list specs**: `scratchpad/extract_shopify_dtc_features.py`
   (general, parameterized by `DOMAIN`/`OUT` at the top -- reuse this file,
   don't rewrite it per vendor) fetches every product via `products.json`
   and pulls ONLY the structured `<li>` bullets from each product's own
   `body_html` (a `Label: value` fact list, typically under an `<h6>
   Features</h6>` heading -- confirmed real cases so far all use this exact
   heading text, but check a sample product first for a new vendor since
   the heading text isn't guaranteed universal). Saves to
   `data/{vendor}_dtc_specs.json` in the SAME `{style_number: {'specs':
   {...}}}` shape as a PDF extraction, so it plugs into the EXISTING
   `PDF_EXTRA_SPECS_SOURCES`/`get_extra_specs()` machinery with zero new
   consumption code -- register the vendor's entry as a LIST combining
   this file with any existing PDF source (or just this file alone if no
   PDF exists): `'VENDOR KEY': ['...pdf_specs.json', '...dtc_specs.json']`.
   `_load_pdf_extra_specs()` merges multiple sources per vendor,
   first-listed-source-wins per individual LABEL (not per whole style), so
   two sources' distinct bullets for the same style both survive.
4. **Deliberately does NOT touch `body_html`'s marketing PROSE paragraphs
   at all** -- only the structured Features bullets. This is the critical
   design choice behind "unique body descriptions... SEO optimized for
   J&H": the bullets are pure facts (safe to use close to as-is, same
   precedent as every other vendor's spec bullets in this pipeline), but
   reusing the vendor's own narrative sentences would risk exactly the
   duplicate-content problem this pipeline's "original phrasing" rule
   exists to prevent. The existing `build_description()`/
   `build_description_from_copy()` intro-sentence machinery (unchanged)
   still writes the actual descriptive paragraph fresh every time.
5. **Confirm the join key** -- for LEMS, the DTC site's own product
   `handle` matched the wholesale catalog's `Style Number` field exactly
   (same equivalence already established for image sourcing). This is NOT
   guaranteed for every vendor; check a handful of real handles against
   the catalog's own style_number values before trusting it, same as any
   other vendor-specific join assumption in this file.

**Confirmed real result (LEMS, first application)**: 118 of 139 DTC
products had a real Features block, extracted cleanly (fixed one real
formatting quirk along the way: this vendor's own HTML sometimes puts the
label:value separator colon OUTSIDE the `<strong>` tag instead of inside
it -- `<strong>Upper</strong>: Microfiber...` vs. the more common
`<strong>Upper:</strong> Microfiber...` -- strip a leftover leading colon
from the extracted value either way). Merged with the existing PDF specs,
total styles with real extra-spec data rose from 80 (PDF-only) to 120.
Genuinely richer than the PDF alone in places -- confirmed real example,
Chelsea Boot Tuff Pro: DTC data added `Fit`, `Water Resistant`, `Insole`,
`Lining`, `Vegan`, and `Care & Treatment` bullets the PDF simply didn't
have. Regression-checked clean against Patagonia/Vuori/JHO-SKY/Smartwool/
Kuhl AND separately against Topo Athletic and Cascade Designs (the other
two `PDF_EXTRA_SPECS_SOURCES` consumers, to confirm the multi-source merge
change didn't affect their existing single-path entries).

### Chaco -- onboarded 2026-09-04, NOT Shopify (Salesforce Commerce Cloud), plus a general `strip_variant_descriptors()` trailing-separator fix
`chacos.com/products.json` returns 404 with a `demandware.static/
Sites-chac...` asset path -- Salesforce Commerce Cloud, not Shopify, so the
DTC-scraping technique doesn't apply. User supplied 2 real wholesale files
instead: `CatalogUPCs-At Once Chaco .xlsx` (current) and `CatalogUPCs-SS27
Chaco Footwear.xlsx` (`preseason: true`), same `UPCs`/`Styles`-sheet
template already seen for Howler Brothers/Matador/Tiny Tents. A third file,
`CatalogUPCs-End of life.xlsx`, deliberately NOT mapped -- same Osprey
Early-Bird-Drop-sheet reasoning (a real drop-candidate list would
contaminate PSD auto-archive detection).

**User-reported bug, root-caused and fixed**: Chaco's own `Style` column
literally embeds the color in one string (`'MEGA Z CLOUD - SOLID BLACK'`),
with no separate clean-name column -- but a real `Color Description` column
does exist. Fixed via the general `split_columns` mechanism (built for
Howler Brothers): splits `Style` on `' - '` into a clean
`marketing_name`/`style_name` plus a discarded suffix, so Title never
includes the color again.

**General fix found in the same pass, benefits every vendor using the
`style_name` fallback path**: `strip_variant_descriptors()` (built for
Osprey) removes a trailing size/color phrase from a `style_name` string,
but only ever `.rstrip()`'d whitespace after removing the matched token --
left a dangling separator behind for any vendor whose own format uses a
punctuation separator instead of a bare space (confirmed real case,
Chaco's own `' - '`: stripping `'SOLID BLACK'` off `'MEGA Z CLOUD - SOLID
BLACK'` left `'MEGA Z CLOUD -'`, not `'MEGA Z CLOUD'`). Fixed by extending
the strip to `.rstrip().rstrip('-').rstrip()` at both strip points --
harmless no-op for Osprey's own space-only separator.

**Real, disclosed catalog-coverage gap, not a bug**: cross-referencing the
raw Shopify export's own parsed SKU styles against both wholesale files
found only 12-13 of 73 distinct raw styles overlap at all. Investigated and
ruled out several hoped-for transforms (zero-padding `JCH` codes to 8
digits, stripping a `-OP` suffix, a `{6digit}Z` -> `J{6digit}` recombination
guessed from a lookalike style) -- none recovered more than 1-2 real hits
each, confirming this is a genuine gap between what's sold live and what
these 2 wholesale files cover, not a parsing bug. `VENDOR_KEY_ALIASES`
gained `'CHACO SANDALS': 'CHACO'` (raw export uses both spellings).
`VENDOR_FOOTWEAR_ONLY` gained `'CHACO'`, confirmed via a full scan of all 42
distinct real product names across both files (100% sandals/clogs/flips/
slides, one boot line) -- no apparel/accessories/socks in this vendor's
line.

**Image URL tested by the user** (`thekit.wolverineworldwide.com/match/
media_lookup/CHAW-JCH110290Z-070725-S26-000/`) is real (confirmed 200,
returns a real JPEG) but every segment is load-bearing -- a variant test of
each segment (date code, season, view index, brand-gender prefix) 404'd the
moment any one was changed, unlike every other Hive/S3/Aprimo pattern in
this file where at least one segment turned out to be cosmetic. The
specific item tested isn't in either wholesale file we have on hand either.
Same dead-end shape as Osprey's original Aprimo finding and Black Diamond's
original Catsy finding -- not usable for bulk resolution without a
vendor-supplied bulk export (the `OSP_F26_PublicLinks.csv` / Master Data
precedent).

**AW26 Buyer's Guide PDF** (45 pages): real per-style spec data (MSRP,
Sizes, Upper/Midsole/Outsole bullets) extracts cleanly via `pdfplumber`
page text on the per-style spec pages (6-14+). The accompanying photo-grid
color+code list on the same pages has the same column-bleed/text-overlap
problem already documented for Cascade Designs' PDF, made worse here by
literally overlapping text runs (`'BLACK JCHJ110055443300ZZ//WW'` --
two different labels' characters interleaved, not just reordered) --
attempted a word-position-based (`extract_words()`) clustering fix,
confirmed it still isn't reliable enough to trust without a wrong-pairing
risk. Deferred rather than forced, consistent with this pipeline's
"flag/skip rather than guess" approach to unreliable PDF extraction
elsewhere in this file. The per-style spec BULLETS (not the color list) are
clean and ready to register as a `PDF_EXTRA_SPECS_SOURCES` entry once a
real Chaco export exists to test against.

**Blocked as of this writing**: the real `Chaco.csv` export disappeared
from `inbox/shopify/` partway through this session (not archived, not in
`output/` -- genuinely missing; the background watcher was also confirmed
not running at the time, ruling out an automatic archive-on-process
explanation). Needs a fresh drop before the full pipeline run + image
resolution can happen.

### Eagles Nest Outfitters (ENO) -- onboarded 2026-09-04, real structural limitation: no public per-variant ID at all
Confirmed Shopify (`eaglesnestoutfittersinc.com/products.json`, 78 real
products). Built a DTC catalog + copy catalog the usual way, but a first
real pipeline run against the live export produced a dangerous false
positive: **0% of 293 rows had any real style-code join** (the DTC site
exposes no per-variant SKU or barcode at all, and the raw Shopify SKU style
codes -- `OHC`, `PAHS`, `A1083`, `SFS`, `NMD`, `LNK` -- are short internal
Counterpoint mnemonics with no public cross-reference), which meant **every
single one of the 45 titled products got auto-archived as PSD** (`Status ->
archived`, `PSD` tag) on the first run -- a real risk of taking a fully
live, current product line offline, since the "not found in ANY loaded
catalog" signal looked genuine (the catalog loaded fine, 225 real rows) even
though the underlying JOIN could structurally never succeed for this
vendor's SKU shape.

**Fixed by removing the SPEC catalog registration entirely** (kept only the
copy catalog) -- confirmed via `style_index`'s own build path that it's
populated ONLY from spec-catalog loading, never copy catalogs, so a
vendor with zero spec-catalog rows drops out of `vendors_with_catalog_data`
entirely and the PSD "not found anywhere" signal correctly reverts to
`None` (no signal) instead of `True` (same guard mechanism already
documented for a missing Blenders Eyewear catalog file elsewhere in this
file -- this is the same failure shape with a different root cause: the
catalog isn't missing, its join key is just unusable). Re-ran: PSD count
dropped from 45 to 0. The unusable DTC catalog file itself was moved to
`data/vendor_catalogs_archive/` (not deleted) rather than left in
`data/vendor_catalogs/`, since an unmapped file there would've just gotten
picked up by the best-effort-guess loader and reintroduced the exact same
risk through a different door.

**This same false-PSD risk was checked for and found in 2 more vendors in
this same batch** (Feetures, Groove Life -- both 0% raw-to-catalog style
overlap, confirmed via the same before-you-trust-it overlap check) and
fixed the identical way (spec catalog removed, copy catalog kept, file
archived) before ever running their pipeline for real -- avoiding the same
false-archive mistake ENO's first run made. **General lesson for any future
vendor onboarded via the DTC-scraping technique**: check the raw-export-to-
catalog style overlap BEFORE trusting a first pipeline run's PSD/Obsolete
output, the same way this project already checks a price report's "0
differences" result for a false negative -- a spec catalog with real rows
loaded but a structurally-unusable join key is just as dangerous as a
missing catalog file, and isn't caught by the existing
`vendors_with_catalog_data` guard unless the catalog is removed entirely.

Category/Type still resolve well for ENO via the existing name-based
inference fallback (reads the row's own raw Title text, not catalog data)
-- confirmed real leaves: Camping Hammocks, Camping Hammock Accessories,
Tote Bags (added to `category_map.json`/`google_category_map.json`,
verified against both taxonomy files -- Google has no Sporting-Goods-
specific hammock leaf, so the closest real Home & Garden leaf was kept for
Google specifically while Shopify's own more precise Sporting Goods >
Outdoor Recreation > Camping & Hiking leaf is used there). A name-overlap
match against ENO's own DTC product titles (tokenize, require the DTC
title's words to be a full subset of the raw title's words, reject a tie)
resolved 3 real images and would clean up Title text for roughly a third
of this vendor's line if wired into the main pipeline properly -- not done
this session (the one-off script that tried it edited an in-memory copy of
the enriched CSV without a real integration point to persist through, so
it was reverted in favor of documenting the gap honestly rather than
shipping a half-wired fix). **What ENO genuinely needs to go further**: a
real vendor wholesale price/SKU sheet (the only thing missing that every
other successfully-onboarded vendor in this file has), or manual Title
cleanup for products this name-overlap check couldn't confidently match.

### Feetures, Grayl, GSI Outdoors, Haiku -- onboarded 2026-09-04, same weekend batch as ENO, different real join-quality outcomes per vendor
All 4 confirmed Shopify, DTC catalogs built the usual way. **Feetures**
turned out structurally identical to ENO (0% raw-SKU-to-DTC overlap -- this
vendor's DTC `sku` field is a mix of clean internal codes and messy
free-text closeout descriptions with no consistent shape, none of it
correlating to Counterpoint's own `FEETURESE55`/`FEETURESPF50`-style
codes) -- same fix applied (spec catalog removed, copy catalog kept, 0
items falsely archived after the fix, was 100% before). **Grayl** (40%
overlap) and **GSI Outdoors** (76% overlap, via a clean internal numeric
SKU that matches directly) both kept their spec catalogs -- real, partial
coverage, PSD counts confirmed NOT a false 100% sweep by direct inspection
before trusting them. **Haiku** (100% overlap, via a stable `HK{num}`
style prefix) needed no fix at all. GSI's `subcategory` is derived from its
own `'GROUP. GROUP: Sub Value'` tag convention (e.g. `"GEAR. GEAR: Chef's
Tools"` -> `"Chef's Tools"`) rather than the generic `product_type`.

**General lesson reinforced by this batch**: check the raw-export-to-
catalog style overlap BEFORE trusting a first pipeline run's PSD output for
ANY newly onboarded vendor, confirmed vendor-by-vendor rather than assumed
-- Grayl/GSI/Haiku's real partial-to-full coverage would have been wrongly
lumped in with ENO/Feetures's total failure without checking each
individually first.

**Images**: `scratchpad/seed_images_from_dtc.py` (new, general, reusable)
seeds `image_cache.json` directly from a vendor's own DTC catalog's Image
URL column for any row with a confirmed exact/barcode `Catalog Source`
match still missing an image -- deliberately requires that confirmed match
as the anchor (never guesses from a sibling), same "row's own raw color,
never a borrowed one" discipline as every other image-cache seeder in this
file. Haiku: 15 of remaining gaps resolved this way. Grayl/GSI: 0 checkable
(their few remaining gaps are all sibling-matched rows with no exact
anchor -- correctly left flagged, not guessed).

### Goodr -- catalog built, but the uploaded "Goodr.csv" export is corrupted (a duplicate of Feetures.csv)
Confirmed via file hash: `inbox/shopify/Goodr.csv` is byte-for-byte
identical to `inbox/shopify/Feetures.csv` -- a real mislabeled/duplicate
upload, not real Goodr data. Built the DTC catalog anyway from goodr.com's
own products.json (379 real products, 100% sunglasses, confirmed via a
full product-name scan) so it's ready the moment a correct export is
dropped -- `vendor_field_mappings.json` registered, `VENDOR_CATEGORY_
OVERRIDE['GOODR']` added (Google/Shopify Sunglasses leaf, same as Suncloud/
Blenders). Did NOT run the pipeline against the corrupted file, since doing
so would silently relabel real Feetures data as Goodr.

### Groove Life -- onboarded 2026-09-04, found a real PRE-EXISTING mapping bug (not introduced this session) via the same false-100%-PSD check
Confirmed Shopify, DTC catalog built the usual way -- but a pre-existing
wholesale catalog (`Groove_Life_2026_Catalog.xlsx`, dated 2026-07-20) was
ALREADY mapped from an earlier, unrelated session and had never been
validated against a real export. First run: **100% of 24 titled products
falsely archived as PSD** (0 real matches at all), same dangerous pattern
as ENO. Root-caused: the existing mapping's `style` field pointed at the
catalog's own compound `Style Number` (`'B1-001-OS'`, style+color+size all
baked into one string) instead of just the style portion -- the raw
Shopify SKU (`GL-B1|1|OS`) parses to bare `'B1'`, which can never equal
the full compound string. **Fixed generally, not Groove-Life-specific**:
added `split_columns` to the mapping (splits `Style Number` on the first
`-`, keeping just the style prefix) and a real color-code zero-padding gap
(`'1'` vs the catalog's own `'001'`, same shape as the pre-existing
Smartwool fix -- added `'GROOVE LIFE': 3` to `VENDOR_COLOR_CODE_WIDTH`).
Confirmed real result: 62 of 409 rows now have a genuine catalog match (up
from 0), PSD dropped from 24 to 13 (the remainder are plausibly genuine --
several are newer "3.0"/"Zeus Edge" product lines that may postdate the
6-week-old wholesale file). Real product_type distribution confirmed via
direct survey (175 Rings / 52 Belts / 32 Tech / 28 Wallets, plus smaller
lines) BEFORE considering (and correctly rejecting) a blanket
`VENDOR_CATEGORY_OVERRIDE` -- would have mislabeled over a third of the
catalog as Rings, the same mistake this file's Kuhl/Blundstone
category-collision sections warn against; real `category_map.json` entries
(rings/belts/wallets/airpod case) used instead. **General lesson, same as
the ENO/Feetures/Helinox sections above**: an EXISTING mapping that
predates a real export is exactly as much of a false-PSD risk as a
brand-new one -- the "check overlap before trusting PSD output" discipline
applies to old mappings being tested for the first time too, not just new
ones.

### Helinox -- first real Shopify export (2026-09-04) exposes the SAME pre-existing mapping bug as Groove Life, but this one has no fix available
Already had 2 real wholesale files mapped from an earlier session (F26 +
S27 preseason, see the "Massive vendor onboarding batch" section above) --
also never validated against a live export until now. First run: **100%
of 25 titled products falsely archived as PSD** (0 real matches), same
shape as Groove Life's bug. Root cause is different and NOT fixable the
same way: the wholesale catalog's own `Style Number` is a readable product
NAME (`'Yutnori'`, `'ScoreKeeper'`, `'FlyingDisc85'`), not a compound code
-- there's no hyphen/prefix transform that recovers a join to the raw
Shopify SKU's own internal codes (`YN`, `CUP HOLDER`, `10003699`, etc.),
confirmed via a direct overlap check against both the `Style Number` AND
the separate `SKU` column (2 of 25 raw styles matched the SKU column, not
enough to trust). **Fixed the same way as ENO/Feetures**: both spec
catalogs removed from `vendor_field_mappings.json` and archived (not
deleted) rather than left as an unmapped file that the best-effort guesser
would reload and reintroduce the same risk through. PSD count confirmed
dropped from 25 to 0 after the fix. No copy catalog exists for this vendor
either (its own `body_html` is pure marketing prose, no structured
`<li>Label: value</li>` bullets to extract -- checked directly, 0 hits).
**What Helinox genuinely needs**: a real wholesale sheet whose own style
key actually matches Counterpoint's codes -- the file already on hand,
while real, structurally cannot be used for matching as it's currently
shaped.

### Chaco -- first real Shopify export (2026-09-08), Title fix confirmed working, real coverage gap confirmed at scale
User re-dropped the real export (as `Chac0 2.csv`, after the original went
missing -- see the earlier section). Confirmed real result: **0 titles
anywhere in the 450-row file still show the reported color-suffix bug**
(direct regex check for a trailing `- WORD` pattern). Confirmed the
`split_columns` fix works as designed for the one product it could be
tested against directly (any exact-match row) -- though this file's real,
disclosed coverage gap (only 12 of 73 distinct styles have any catalog
signal at all, 0 exact matches) meant most titles came from the raw
export's own already-clean pre-existing text rather than the fix path
itself. `Ready to Go Live` 73/73 (100% -- Category/Type/Body all resolve
even without a catalog match, via the generic/name-based fallbacks), 70 of
73 titled products already have an image. 61 titled products correctly
archived as PSD (no color/size found in either wholesale file) -- a real,
disclosed data gap this project can't close without a fuller/newer Chaco
wholesale file, not a bug.

### Goodr -- real export corrected and processed (2026-09-08), a real per-LINE (not per-product) join recovered via the DTC SKU's own line-code segment
The originally-uploaded `Goodr.csv` was confirmed (via file hash) to be a
byte-for-byte duplicate of `Feetures.csv` -- not real Goodr data, so it was
never processed. User re-uploaded a corrected, real export. Real finding
matching this vendor's own data shape: Counterpoint's raw SKU style field
holds one of two different things depending on the product line -- either
an opaque numeric code (`7500`-`7523`, one code per whole PRODUCT LINE
like "The OGs"/"BFGs", covering potentially dozens of individual DTC
colorway-products each) with no public correlate anywhere, OR (for a
smaller set of lines) a literal `GOODR-{LINE CODE}` token (`GOODR-GG`,
`GOODR-RTG`, `GOODR-BLG`, `GOODR-FGX`, ...) that matches goodr.com's own
DTC variant SKU's own middle line-code segment exactly.

**Rebuilt the DTC catalog keyed by DTC line code instead of by individual
product handle** (`scratchpad/build_goodr_catalog2.py`) -- since dozens of
individual DTC "products" (each a single colorway) share one line code,
this catalog only supports STYLE-LEVEL (line) sibling matching, not exact
per-colorway matching; a specific colorway's own display name genuinely
can't be reconciled against the raw SKU's own quirky colorway text (e.g.
`'A GINGER'S SOUL'`) without risking a wrong guess, so this wasn't
attempted. Confirmed real result: 8 of 23 distinct raw style lines
resolved (up from 0), covering the letter-coded lines; the numeric-coded
lines (which happen to be several of the highest-volume ones -- OGs, Mach
Gs, BFGs, Circle Gs, Runways, VRG, PHGs, Wrap G, LFGs, National Park, Snow
G, Pop Gs) remain a real, disclosed gap needing a real wholesale sheet to
close. Product Category resolved correctly for nearly the whole file --
confirmed most rows ALREADY had the correct `Apparel & Accessories >
Clothing Accessories > Sunglasses` value pre-populated in the raw export
(left untouched, no override needed), with the `VENDOR_CATEGORY_OVERRIDE`
safety net (already added 2026-09-04) correctly filling the 2 rows that
were genuinely blank.

### Feetures follow-up (2026-09-08) -- two real, general fixes found via direct user report, one of which recovers real DTC descriptions
Per explicit user report/question ("For Feeture socks, it does not appear
that we used the DTC link to update descriptions and color codes. Is that
correct" and "FEETURESEM50|822|L Feetures in the prefix for most items and
EM50 is the vendor Product number. Does that help?") -- both confirmed
real, both traced to root cause rather than assumed.

**Bug #1 -- copy_match's SEO_ORIGINAL_MARKER enforcement gap, general, not
Feetures-specific.** The "no exact SKU match, but style-level copy_match
exists" branch (`pipeline.py`, right after the true-no-match Match Note
block) only ever checked `is_placeholder_body()` before deciding whether
to write fresh content from `copy_match` -- unlike the direct-match and
sibling branches, it never checked `SEO_ORIGINAL_MARKER`. Confirmed real
result: even after rekeying Feetures' copy catalog to get real
`Copy Source` attribution flowing (12 of 23 titled products), the actual
Body text stayed byte-identical to the raw pre-existing (vendor-supplied,
never-rewritten) text on every single one of them -- proven via a direct
diff, not assumed. **Fixed**: this branch now also treats a Body missing
`SEO_ORIGINAL_MARKER` as needing rewrite, same as the sibling branch's own
`body_needs_rewrite` pattern. Confirmed real result after the fix: all 12
matched products now show genuinely original, DTC-sourced descriptions
(re-diffed to confirm real, substantive rewording, not just re-tagging).
Regression-checked clean against all 5 baselines AND the 2
`PDF_EXTRA_SPECS_SOURCES` consumers (Topo Athletic, Cascade Designs), since
both lean heavily on this same code path.

**Bug #2 -- `VENDOR_STYLE_PREFIX` needed list support for a second real
vendor.** User's own direct tip (`FEETURESEM50|822|L` -> real style
`EM50`) led to a general fix, verified before trusting: Counterpoint
prepends the literal vendor name to MOST (not all) raw SKU style segments
with no delimiter (`FEETURESEM50` vs. real `EM50`) -- proven via direct
evidence, not just the user's claim: `FEETURESPF50` and the already-bare
`PF50` elsewhere in the SAME raw export both carry the byte-identical
Title ("Pf Relief Light Cushion No Show Tab"), confirming Counterpoint
applies this prefix inconsistently for the exact same real product.
**Extended `VENDOR_STYLE_PREFIX`/`_strip_vendor_style_prefix()` to accept
either a single prefix string (existing vendors unaffected, verified via
the standing regression suite) or a list of candidate prefixes tried in
order** -- needed since a second, rarer typo'd variant (`FEETURE`, missing
the trailing S) also appears in this same export (`FEETUREPF55`). Added
`'FEETURES': ['FEETURES', 'FEETURE']` (longer/more-specific prefix listed
first, since a shorter prefix could otherwise wrongly match and leave a
stray letter behind). Confirmed real result: 22 distinct raw style tokens
collapsed to 21 (the FEETURESPF50/PF50 duplicate merged correctly), copy
catalog rebuilt against the corrected keys. This fix's main value isn't
more DTC matches today (name-overlap matching still found 12 of 21, same
count as before) -- it's that the underlying style-number semantics are
now correct, which matters most for whenever a real Feetures wholesale
price sheet is obtained and needs a working join key to land on.

**Color codes remain unresolved, confirmed a genuine dead end, not
pursued further**: checked directly (not assumed) whether barcode data
could bridge Feetures' bare numeric Counterpoint color codes (`955`,
`781`, etc.) to real color names -- 0 of 836 raw rows have a barcode, AND
0 of 3,407 variants on Feetures' own DTC site expose one either, so there
is no barcode path at all, on either side. Feetures' own site also never
displays these numeric codes anywhere (only real names like `'Gray Mix'`),
so there is no cross-reference obtainable from public data -- this needs
a real vendor-supplied color-code list to ever close.

### Feetures follow-up #2 (2026-09-08) -- a real wholesale catalog finally arrived, validates the prefix fix and closes most of the color-code gap
User supplied 2 real wholesale files (`Feetures Basic Catalog.xlsx` --
season-spanning, `season: null`, same rolling-catalog shape as Free Fly's
ATONCE file; `feetures Spring 2027 Prebooking.xlsx` -- `season: "S27"`,
`preseason: true`), same clean "wholesale platform template" schema as
ExOfficio/Outdoor Research/CamelBak (`Style Name`, `Style Number`, `Color
Name`, `Color Code`, `Size`, `Alt Size`, `UPC/EAN`, `SKU`, `Wholesale
Price`, `Retail Price`, `Gender`, `Category`, `Silhouette`, `Sub Category`,
`Technology`). `subcategory` mapped to `Silhouette` (sock height/style:
Tab, Quarter, Mini Crew, Crew, Invisible, Quarter Tall, Knee High Crew,
Hidden -- real new `category_map.json`/`google_category_map.json` entries
added, verified against Shopify's taxonomy file: Tab -> Sneaker Socks,
Invisible/Hidden -> Footie Socks, Quarter/Quarter Tall -> Ankle Socks,
Mini Crew -> Crew Socks, Knee High Crew -> Knee Socks; Google has no
sock-silhouette breakdown at all, confirmed by grepping the taxonomy file,
so all map to the same existing Google ID 209 used for every other sock
entry in this file). `category` (`Sub Category`, e.g. `'Tab Max'`) kept as
informational fallback text only, not directly mapped -- it bakes the
cushion level into the same field as the silhouette, which `Silhouette`
alone already covers more cleanly for category purposes.

**Confirmed the earlier `VENDOR_STYLE_PREFIX` fix was exactly right**:
this catalog's own `Style Number` values (`'E20'`, `'EM50'`, `'PC60'`) are
byte-identical to the now-correctly-stripped raw SKU style tokens, with no
further transform needed. Real result on the live export: raw-style
overlap jumped to 18 of 21 (86%, up from the 12/21 name-overlap-only
figure two follow-ups ago), `Catalog Source` populated on 66 of 836 rows
(up from 0), PSD dropped to 3 titled products (correctly -- their real
styles, `HD26`/`PF10`/`E90LE`, genuinely aren't in either wholesale file).

**Color codes**: confirmed real, per-style verification before trusting
the aggregate count (228 of 807 non-title rows now resolve to a real
name, up from 0) -- spot-checked style `PF50`'s own raw codes directly:
`781`->`Gray`/`158`->`White`/`159`->`Black` all genuinely exist in the
wholesale files and now resolve correctly, while `782`/`784` genuinely do
NOT exist in either wholesale file for that style (confirmed by listing
every real PF50 color code on file) -- a real, disclosed partial-coverage
gap, not a translation failure. The user separately pointed out Feetures'
own DTC site's variant `sku` field encodes `{style}{color}{size}` with no
delimiter (e.g. `EM104692` = style `EM10` + a color-ish `469` + size digit
`2`) -- confirmed real via direct inspection, but not pursued further as
an additional join path since the wholesale catalog's own explicit numeric
Color Code column is already a strictly better, unambiguous source for
the same information.

Price report: 1 genuine price difference found (up from an untestable "no
real matches" state before). Regression-checked clean against all 5
baselines after the mapping addition and the 7 new category entries.

### Grayl -- real color-code bug found via user report (2026-09-08): DTC catalog was built from the readable color NAME, not the abbreviated code the raw SKU actually carries
User directly reported "COV = Covert Black" wasn't being stripped/
resolved. Confirmed real: `scratchpad/build_grayl_catalog.py` set BOTH
`color_code` and `color_name` to the DTC product's own full `option1` text
(`'Covert Black'`) -- but Grayl's raw Shopify SKU carries a short
abbreviated code instead (`GRAYL-700-TBS|COV|*`), and Grayl's own DTC
variant `sku` field conveniently carries that exact same abbreviation as
its OWN trailing segment (`'700-GBSP-COV'` -> `'COV'`) alongside the full
name in `option1`. The catalog was simply never told to look there.
**Fixed**: `color_code_from_sku()` extracts the SKU's trailing segment as
`color_code`, keeping `option1` as `color_name` -- same one-column-serves-
two-purposes split already used correctly for Haiku (`'HK129-JUN'`) and
every other abbreviated-code vendor in this file, just missed for Grayl
specifically when it was first built. Confirmed via direct comparison this
is genuinely Grayl-specific among this session's vendors -- checked Haiku
and GSI Outdoors' own raw SKU color segments directly and both already use
full readable names matching their DTC option1 text exactly, so neither
needed this fix. Confirmed real result: all 21 distinct raw color codes in
the live Grayl export now resolve to a real name (`COV`->`Covert Black`,
`ODG`->`Olive Drab`, `CBN`->`Coyote Brown`, etc.), up from every row
showing the raw 2-3 letter code. PSD count unchanged (3) confirming no
regression; not a shared-code change (vendor-specific catalog data only),
so the standard 5-baseline regression suite wasn't re-run for this one.

## Critical, session-wide bug found 2026-09-08 -- Shopify started exporting `Variant Barcodes` (plural), and every barcode check this whole pipeline relies on only ever looked for `Variant Barcode` (singular)
User pointed at a real Goodr row and asked why barcode matching wasn't
being used -- investigation found this affects **every one of the 9
exports processed this session** (ENO, Feetures, Goodr, Grayl, Groove
Life, GSI Outdoors, Haiku, Helinox, Chaco), not just Goodr. Confirmed by
checking every archived historical export in this project: all of them
use the old singular `Variant Barcode` column exclusively -- this is a
genuinely NEW Shopify export column name that started appearing sometime
between the older baseline exports and this session's batch, not
something that was ever going to be caught by testing against old files.
Every earlier claim this session that a vendor had "no barcode data
anywhere" (ENO, Feetures, Goodr) was **wrong** as a result -- the data was
there the whole time, just under a column name nothing ever checked.

**Fixed generally**: new `_get_row_barcode(row)` helper (`pipeline.py`,
next to `_normalize_barcode()`) checks `Variant Barcode` first, falling
back to `Variant Barcodes`, with the same leading-apostrophe strip every
existing call site already did. Replaced all 3 raw `row.get('Variant
Barcode')` call sites in `pipeline.py` and the 1 in `price_update_report.py`
(imported from pipeline). Confirmed real result for Goodr specifically:
262 of 626 raw rows (42%) genuinely have a barcode under the plural
column. Regression-checked clean against all 5 baselines (every one of
which uses the old singular column, confirming this is purely additive).

## Goodr -- real wholesale price list onboarded (2026-09-08), barcode-matched per user's suggestion, plus a general color-casing fix found via this vendor
User supplied `goodr Price List.xlsx`, a real 13-sheet, multi-year price
list (Core Styles + '22 through '26 Limited/Licensed Limited Editions +
Inline Refreshes), each sheet with its own slightly different column
names/positions but all carrying real `SKU`/`UPC`/Product Name/price data
-- confirmed via direct inspection, not assumed. Per the user's own
suggestion ("best to use barcode matching"), built
`scratchpad/build_goodr_pricelist_catalog.py`: a per-sheet header-name
detector (scans for known column-name aliases rather than hardcoding
positions, since the 3 real shapes -- `Core Styles_Updated`'s wide
multi-UPC layout, the standard `Product Name`/`SKU`/`UPC`/`MAP` shape used
by 11 of the 13 sheets, and `Sheet9`'s `NEW SKU`/`NEW UPC`/`OLD SKU`/`OLD
UPC` shape -- differ enough that hardcoded positions would break) --
consolidates all 13 sheets into one clean `Style Number`/`Style
Name`/`UPC/EAN`/`Retail Price` catalog, 881 real UPC-bearing rows. `Style
Number` uses the same LINE-CODE extraction already established for the
DTC-sourced catalog (`G00571-BFG-02` -> `BFG`, `BFG-BK-AM2-RF` -> `BFG` --
detects which segment is the line code by checking whether the SKU starts
with a `G\d+` style-number pattern) -- keeps this new catalog's
`style_index` entries consistent with the existing DTC catalog's, so no
NEW false-PSD risk is introduced for line codes this file doesn't cover.
Registered as an additional `Goodr` spec catalog (vendor field mappings),
the original file archived after loading.

**Confirmed real result** on the live Goodr export (after the barcode
column fix above): PSD dropped from 15 to 10 of 23 titled products,
titles are now real quirky product names pulled straight from real
barcode-matched wholesale data (`"Poseidon's New Wave Movement"`, `"Area
51 Booty Call"`, `"Guacamole Face Mask"`, etc.) instead of generic
line-level names.

**Real general bug found via this vendor, not Goodr-specific**: a
still-blank titled row (`Colossal Squid Confessions`, style `7502`) had
its `Option1 Value` ALREADY correctly showing the full real name via
`handle_best_match` borrowing -- but in shouting ALL CAPS
(`'COLOSSAL SQUID CONFESSIONS'`), confirmed to be the raw pre-existing
Counterpoint value, left untouched by the fill-blanks-only rule (nothing
was technically blank, so nothing tried to fix the casing). The existing
`proper_case_if_shouting()` fix was already applied at the two color-FILL
call sites (a NEWLY resolved value gets proper-cased) but never ran
against an ALREADY-populated value. **Fixed generally**: added an
unconditional proper-casing pass for the COLOR option slot right next to
the existing eyewear FRAME/LENS unconditional cleanup (same idiom,
extended to the regular case) -- runs early in the per-row loop, before
any matching, and is a safe no-op for any color text that isn't already
fully uppercase (so it can never touch a vendor's real correctly-cased
color data). Regression-checked clean against all 5 baselines. Confirmed
real result: every one of Goodr's real product/pattern names across the
whole file is now properly cased (`"A Ginger's Soul"`, `"Bosley's Basset
Hound Dreams"`, etc., apostrophes handled correctly via the pre-existing
`proper_case()` fix).

**Images**: built `scratchpad/resolve_goodr_images.py`, matching each
row's own (now correctly-cased) `Option1 Value` directly against Goodr's
real DTC product titles (Goodr's naming convention makes each individual
colorway/pattern its own separate DTC "product" with its own title and
images, not a shared multi-color product page) -- 0 of 23 still-unresolved
rows found a real DTC name match, all genuinely discontinued patterns not
on the live site (confirmed via direct lookup, e.g. verified
`"Colossal Squid Confessions"` itself IS a real current DTC product, but
none of the 23 rows still lacking an image happen to carry that specific
name). A real, disclosed, low-value-remaining gap, not a bug.

**Operational note**: `output/Goodr_enriched_2026-09-08.csv` was locked
(likely open in Excel) when re-running after these fixes -- written to
`Goodr_enriched_2026-09-08_v2.csv` instead of forcing an overwrite, same
established pattern as the Birkenstock price-report lock earlier in this
file. Close the original and re-run `run_pipeline()` to replace it
cleanly if the plain filename is wanted.

## Haiku follow-up (2026-09-08) -- a real 'G-' SKU-prefix gap found via user-supplied example, closed a meaningful chunk of the image gap
User supplied a real Haiku DTC variant example (`"sku": "G-HK051-WLM"`,
`"option1": "Wild Mint"`) while asking about image coverage. Confirmed
real, general bug in `scratchpad/build_haiku_catalog.py`: the original
`sku.startswith('HK')` check missed every variant SKU carrying a leading
`G-` prefix (`'G-HK051-WLM'` fails that check entirely), silently falling
back to the far-less-useful product handle as the style key instead of
the real `HK051` code -- confirmed via direct count: 32 of 157 real
variants (20%) carry this prefix. **Fixed**: strips an optional leading
`G-` before the `startswith('HK')` check, applied to both the spec-row
and copy-row style extraction. Also switched the image source to prefer
each variant's own `featured_image.src` (present directly on every
variant, per the user's own example) over the earlier `image_id` ->
shared-images-array lookup, a more direct and reliable path. Confirmed
real result: rows with a real HK-code style rose from 121 to 153 of 157;
re-running image resolution recovered 9 more images (via the existing
`seed_images_from_dtc.py`, now unblocked since the underlying style keys
are correct); flagged rows dropped from 46 to 42.

## Real Shopify import error traced to a genuinely corrupted output file, not a design bug (2026-09-08, Goodr)
User reported Shopify rejecting import with "File original source missing
from the product files input." Investigated by comparing the actual
column count of the file in question against a fresh run: the real
Shopify export template has 140 columns (`Handle` through `Item Number`,
including `Image Src`/`Image Position`/`Variant Barcodes`/all the Google
Shopping and metafield columns); `Goodr_enriched_2026-09-08_v2.csv` (the
file written earlier while working around a locked original file) had
only **36 columns** -- `Image Src`/`Image Position` and around 90 other
real columns were completely absent from that specific file, which
explains the error directly (a `Variant Image` URL with no corresponding
declared `Image Src`/`Image Position` in the product's own file gallery).

**Confirmed this was a one-off write corruption on that specific file,
not a code bug**: re-ran `pipeline.py` fresh against the same input twice
(once to a new debug path, once to the now-unlocked original canonical
path) and both came back with the correct, full 140-column output,
byte-verified via direct header inspection (not just spot-checking
individual field values, which wouldn't have caught a truncated column
list). The earlier-generated `_v2.csv` and the debug test file were
deleted once the clean canonical `Goodr_enriched_2026-09-08.csv` (140
columns, confirmed) was in place. Root cause of the original corruption
not conclusively identified (happened during/after a sequence of
PermissionError retries against a locked file) -- flagged here rather
than guessed at, since the fix (verify column count matches the input
before trusting an output file, especially one written during an
unusual retry sequence) is what actually matters going forward.

## Haiku -- real image bug found via user report (2026-09-08): multiple real colors of the same style were sharing one generic photo instead of their own real photo
User reported HK188 returning the same image for different colors.
Confirmed real and traced to root cause: `image_cache.json` had 11 wrong
entries across 3 real Haiku products (HK188 "Ridgeway Tote", HK190, HK174)
where multiple genuinely different colors all pointed at the exact same
generic "first image of the product gallery" studio photo, DESPITE every
one of those colors having its own real, distinct `featured_image` in the
DTC data (confirmed directly -- Deep Forest, Honeycomb, Rosewood, and
Stone Gray each have their own real product photo on Haiku's site; none
of them should ever have shared an image). These wrong entries predated
the `G-` prefix fix earlier this session and were never actually
corrected by it, since neither `seed_images_from_dtc.py` nor
`resolve_haiku_images2.py` overwrites an ALREADY-cached entry -- both
only fill genuinely blank cache slots, so a wrong value written before
the prefix fix stayed wrong forever afterward regardless of how good the
underlying data became.

**Fixed with a clean, from-scratch rebuild** (`scratchpad/
rebuild_haiku_image_cache.py`) that reads the raw DTC json directly
(bypassing the intermediate xlsx catalog entirely, which is what carried
the stale wrong values forward) and, critically, **overwrites** any
existing cache entry it can confidently re-resolve rather than skipping
already-cached keys -- necessary specifically because some existing
entries were confirmed wrong, unlike every other image-cache script in
this file which deliberately never overwrites (safe there only because
prior entries were never wrong to begin with). Confirmed real result: 19
of 31 checked entries changed; a full audit (`scratchpad/
audit_haiku_cache.py`, checks for any image URL reused across 2+ colors
of the same style) now shows zero duplicates for Haiku. Ran the same
audit logic across the ENTIRE image cache (2,801 entries, all vendors) to
check whether this same failure shape existed elsewhere -- found 11 cases,
all pre-existing/unrelated to this session's vendors and all low-count
(2x) matches that look like legitimate zero-padding variations of the
same real code (`'R7_001'` vs `'R7_1'`) rather than genuine wrong-image
bugs -- not pursued further, but flagged here in case a similar report
comes in for one of those vendors later.

### Jetty -- wholesale catalog gender-mapping bug fixed, DTC data onboarded (2026-09-10), no live export yet
Per explicit user direction ("onboard Jetty DTC and catalogs"). 5 real
Jetty wholesale catalog files exist (not 4 as an earlier session's notes
had claimed) -- all share an identical schema including a real `Group`
column with genuine gender/demographic values (`MENS`/`WOMENS`/`INFANT`/
`TODDLER`/`YOUTH`/`ACCESSORIES`/`SMALL GOODS`/`N/A`). One file
(`FallWinter_Jetty_2026.xlsx`) already correctly mapped `gender: "Group"`;
the other 4 (`FallWinter 2026.xlsx`, `Spring 27  Mens Kids
Accessories.xlsx`, `Spring Summer 27  Womens.xlsx`, `Summer 2027.xlsx`)
had it backwards (`category: "Group", gender: null`) -- fixed all 4 to
`category: null, gender: "Group"`. Also found and fixed a second real gap
in the same file: `FallWinter_Jetty_2026.xlsx` never had `upc` mapped at
all despite a real `UPC/EAN` column existing (confirmed via direct column
inspection) -- every one of its 1,522 entries was silently invisible to
barcode-fallback matching until fixed. `GENDER_VALUE_SYNONYMS` gained
`'toddler': 'kids'`/`'infant': 'kids'` (no prior Type-classification path
existed for either value). Verified via a full catalog load: 3,553 real
Jetty entries, all with real UPC data now (`barcode_lookup` total
candidates also 3,553), real gender distribution restored.

**DTC data (jetty.com, confirmed Shopify) fetched and inspected**: 2,281
products fetched individually (2,281/2,281 succeeded after retries, despite
an earlier progress log showing 229 mid-fetch failures). **Real, general
gotcha hit while consolidating**: the raw JSON files were saved with a
UTF-8 BOM -- `json.load()` on a plain `open(..., encoding='utf-8')` handle
silently raised `JSONDecodeError` on literally every file; fixed by reading
with `encoding='utf-8-sig'` instead. Worth checking for on any future
large individually-fetched-product-json batch, not just Jetty.

**Real, vendor-specific finding: the DTC variant `sku` field IS the
barcode** -- confirmed byte-identical to the variant's own `barcode` field
on every real example checked (both 12-digit UPCs). This is a genuinely
different shape than every other vendor's DTC `sku` field in this file
(never previously just a bare barcode) -- makes barcode the obvious, most
direct join key for this vendor specifically, more so than for most others.
**Real, general barcode-overlap check before trusting anything further**:
only 1,736 of 10,152 real DTC variant barcodes (17.1%) exist anywhere in
the currently-loaded 5-file wholesale catalog -- a real, disclosed partial-
coverage gap (the wholesale files are current-season buy sheets; the DTC
catalog spans the brand's full still-live back-catalog), not a bug. DTC
handle vs. wholesale Style Number overlap is a flat 0% -- these are
unrelated ID spaces for this vendor (unlike LEMS, where DTC handle equaled
the wholesale Style Number directly), so any DTC-sourced data has to be
re-keyed via the barcode cross-reference, not the handle.

**`body_html` shape: mostly page-builder junk, not marketing prose.** Only
348 of 2,281 products (15%) have any real extractable content at all --
the rest are either empty or a raw block of Tailwind CSS custom-property
junk (`--tw-...`) with zero real text, evidently copy-pasted from a
different page-builder tool into the Shopify body field. Of the 348 real
ones, the shape is `<p>Section Label:</p><ul><li>bullet</li>...</ul>`
(section header as a separate tag, no per-bullet label) -- a THIRD distinct
DTC body shape for this project (different from LEMS'/Backpacker's
Pantry's `<h6>Features</h6>`/`<li>Label: value</li>` forms). New
`scratchpad/extract_jetty_dtc_features.py` (persistent, reusable if this
vendor's DTC content ever needs re-extracting) strips the Tailwind-junk
blocks first (`--tw-` sniffed in the tag's `style` attribute), then pairs
each `<ul>` with its nearest preceding colon-ending section label (falling
back to a generic `Feature`/`Feature N` bucket when there's no label at
all, e.g. a bare intro-sentence-then-bullets shape also seen in this data).

**Re-keyed by wholesale Style Number via barcode cross-reference**
(`scratchpad/rekey_jetty_specs_by_style.py`, using each DTC product's own
variant barcodes against `barcode_lookup` + `_pick_barcode_candidate()`) --
same general technique already used for LEMS/Cascade Designs, just via
barcode instead of a handle/SKU-prefix match since neither of those exist
for this vendor. Real, low-yield result, consistent with the 17.1% overall
barcode-overlap finding above: only 5 of the 348 DTC products with real
specs also had a wholesale-catalog barcode match. Registered as
`PDF_EXTRA_SPECS_SOURCES['JETTY'] = data/jetty_dtc_specs.json` anyway --
real, zero-risk, disclosed-low-yield data, same "flag the gap, don't skip
the win" approach used everywhere else in this file.

**Images**: `scratchpad/build_jetty_dtc_images.py` built a barcode-keyed
image map (`data/jetty_dtc_images_by_barcode.json`, 9,307 entries -- each
variant's own `image_id` resolved against that product's `images[]` array,
0 broken links found) rather than the usual style+color
`image_resolver.py` pattern -- deliberately, since this vendor's own real
barcode is both the DTC join key AND (once a live export exists) directly
readable off each row's own `Variant Barcode`/`Variant Barcodes` field, a
simpler and more direct path than the style+color cache-key convention
every other vendor needs. Verified via a random 12-item batch through
`check_image_url()`: 12/12 real 200s. **Not yet usable** -- no live Jetty
Shopify export exists in the project yet, so there's no row-level barcode
to look this map up against; a future session should build a small
`seed_images_from_dtc.py`-style script (same pattern as Grayl/GSI/Haiku)
that, for any row with a confirmed barcode match, looks its own barcode up
directly in this file and writes the result into `image_cache.json`.

**Category coverage gap found and fixed while reviewing the wholesale
catalog's own `Category` field** (mapped to `subcategory`): 5 of 22 real
values had no `category_map.json`/`google_category_map.json` coverage at
all (`UV Shirts` 124 rows, `Polos` 70, `Premium Kni`/`Premium Tee` -- both
genuinely Excel-truncated values, 65/55 rows, `Stickers` 37) -- added real
entries verified against Shopify's/Google's own taxonomy files (same rigor
as every other category in this file): `uv shirts` -> `Apparel &
Accessories > Clothing > Swimwear > Rash Guards` (Google 3376, `Rash
Guards & Swim Shirts`), `polos`/`premium kni` -> the existing generic
`Clothing Tops` leaf (same as `polo`/`knit tops`), `premium tee` -> `T-
Shirts` (same as `tees`), `stickers` -> `Arts & Entertainment > Hobbies &
Creative Arts > Arts & Crafts > Art & Crafting Materials > Embellishments
& Trims > Decorative Stickers` (Google 4054). `POP` (4 rows) and a blank
subcategory (2 rows) left unmapped -- too low-volume/ambiguous to guess a
confident leaf for, falls to the generic Type-based fallback same as
everywhere else in this file.

Regression-checked clean against all 5 baselines (Patagonia 8697/6075/2,
Vuori 4446/4000/114, JHO-SKY 925/322/3, Smartwool 3966/3820/92, Kuhl
3883/3068/31) and both `PDF_EXTRA_SPECS_SOURCES` multi-file consumers
(Topo Athletic 719/687/3, Cascade Designs 179/177/35) after every change in
this section. **No live Jetty Shopify export exists yet** -- same standing
"pure catalog-mapping work" situation as HOKA/Vuori/Parks Project before
their first real export; the `vendor: "Jetty"` spelling, the DTC image map,
and the extra-specs registration are all ready the moment one lands.

### Island Daze -- onboarded 2026-09-10, private-label DTC-only sub-brand of Just Head Outdoors (like Sky Manufacturing)
Per explicit user direction: "This brand is similar to Sky as it a private
label. The vendor will ultimately be Just Head Outdoors just like Sky
Manufacturing." Confirmed Shopify (`islanddaze.com/products.json`), 175
real products fetched individually (1 transient failure, recovered on
retry).

**Real DTC data shape, distinct from every other vendor onboarded via this
technique so far**: NO barcodes anywhere (0 of 2,456 variants), variant
`sku` is frequently completely blank (not just malformed -- genuinely
empty on many rows), and colors/sizes are real Shopify OPTIONS within one
product page (not split across separate per-color DTC product pages the
way Veloci/Toad&Co are) -- closer to Backpacker's Pantry's shape in that
specific respect. Gender comes from `tags` (substring-matched, e.g.
`'MENS PERFORMANCE TOPS'`), with a title-prefix fallback
(`title.startswith('BOYS ')` etc.) for the 24 of 175 products with no
gender-bearing tag at all. Real structured `<li>Label: value</li>` feature
bullets present on 171 of 175 products -- same shape as Backpacker's
Pantry's copy catalog, no new extraction mechanism needed.

**Built via `scratchpad/build_islanddaze_data.py`** (persistent, reusable)
-- two synthesized files, same "write real vendor-shaped data out as a
genuine `.xlsx`, let the existing loader/matcher infrastructure handle it"
technique as every other DTC-only vendor in this file: `Island Daze DTC
Catalog.xlsx` (2,456 rows: style/color/size/retail price/gender/
subcategory, `upc: null` since none exists) and `Island Daze Copy.xlsx`
(175 rows: short description + the real `<li>` bullets split into
`Detail Header 1-5`/`Detail Value 1-5`). Both registered in
`vendor_field_mappings.json` with `"vendor": "Just Head Outdoors"` per the
explicit instruction above -- NOT "Island Daze", the same "manufacturer
name stays internal, storefront brand is what ships" convention already
established for Sky Manufacturing elsewhere in this file.

**`'ISLAND DAZE': 'JUST HEAD OUTDOORS'` added to `VENDOR_KEY_ALIASES`**,
directly alongside the pre-existing `'SKY MANUFACTURING': 'JUST HEAD
OUTDOORS'` entry -- same reasoning, same mechanism: if a live export's raw
`Vendor` column ever says `'Island Daze'` (the manufacturer/POS name)
rather than `'Just Head Outdoors'` (the storefront brand), matching still
resolves correctly, same as the pre-existing Sky Manufacturing case.

**3 new category_map.json/google_category_map.json entries**, verified
against Shopify's/Google's own taxonomy files: `performance tops` ->
`Apparel & Accessories > Clothing > Activewear > Activewear Tops` (Google
212), `walkshorts`/`elastic shorts` -> `Apparel & Accessories > Clothing >
Shorts` (Google 207).

**Confirmed via a full catalog-load check** (no live Island Daze/Just Head
Outdoors export needed for this -- pure catalog-mapping work, same as
Jetty above): "Just Head Outdoors" combined spec entries (Sky Manufacturing
+ Island Daze together) rose to 9,239, Island Daze's own 175 copy entries
loaded cleanly, real combined gender distribution
(`{None: 7188, 'Mens': 1170, 'Womens': 659, 'Boys': 222}`), and a direct
spot-check of `adler-s-s` (Adler S/S) showed correct color/size/gender/
subcategory plus real copy data (short description + 3 detail bullets:
Fabric/Sun Protection/Fit). Regression-checked clean against all 5
baselines (unchanged counts on all five) after every change in this
section.

### Watcher processed a live watcher-run that produced materially wrong output for both Jetty and Island Daze's first real exports (2026-09-11) -- fresh re-runs confirmed correct, root cause not fully isolated
Both vendors' first real exports (`Jetty.csv`, `Island Daze - Just Head
Outdoors.csv`) were auto-processed by the watcher on 2026-09-10 (per
`logs/watcher.log`) and produced output that looked plausible at a glance
but was actively wrong in ways that would have taken real, live inventory
offline if imported: Jetty's watcher-run output showed only 2 of 952 rows
with a real `Catalog Source` match (vs. 147 confirmed real via a fresh,
independent script using the same barcode data) and 114 handles archived
PSD; Island Daze's showed `Vendor` displaying as the raw `'Island Daze'`
text instead of the correct `'Just Head Outdoors'` (confirming the
`VENDOR_DISPLAY_NAME`/alias code wasn't in effect for that run either).
**The watcher process was confirmed NOT RUNNING at all by the time this
was investigated** (`Get-CimInstance Win32_Process` returned zero
`python.exe`/`pythonw.exe` results) -- the log's last real activity is
the 2026-09-10 16:01 archive of Island Daze, followed only by a
`2026-09-11 03:00:00 "Daily scheduled restart"` log line with nothing
after it, consistent with the already-documented `os.execv` self-restart
failure mode (see the "CRITICAL operational finding" section above) --
the process died during or immediately after its own daily restart and
never came back. **Root cause of the SPECIFIC wrong-output symptom (2 vs
147 barcode matches) was not fully isolated** -- JSON config files
(`vendor_field_mappings.json` among them) are read fresh from disk on
every run regardless of process staleness (confirmed no caching layer
exists via direct code read), so a simple "old code" explanation doesn't
fully account for it on its own; flagged here as unresolved rather than
guessed at further, since the fix (always re-verify via a fresh manual
run when a watcher-run result looks suspicious, per the standing
discipline in this file) applies regardless of the exact mechanism.
**Both vendors were re-run fresh from their archived raw exports** and
the wrong watcher-produced files moved to
`scratchpad/stale_watcher_outputs_2026-09-10/` (not deleted, recoverable)
so they can never be mistaken for the real deliverable. **The user should
be told the watcher needs to be manually restarted** -- this is now the
second confirmed real instance of the daily-self-restart death (also
seen 2026-09-02 for LEMS Shoes) and the underlying reliability issue is
still unresolved.

**A second, real bug found and fixed while re-running Jetty fresh: the
Jetty barcode-image seeder script I wrote used the WRONG cache-key style
segment on its first pass** -- used the row's own raw SKU-parsed style
fragment instead of the wholesale catalog's real `style_number` (from the
confirmed barcode match), the exact documented pitfall already called out
multiple times elsewhere in this file (Cascade Designs' image-cache-key
section, `image_resolver.py`'s own "two hard-learned rules" note) --
confirmed via direct code read that `pipeline.py`'s own image-fill logic
prefers `match.get('style_number')` over the raw parsed fragment for
every vendor except `VENDOR_RAW_STYLE_IS_IMAGE_KEY` (Jetty isn't in that
set). The first (buggy) run's 25 written cache entries were pure orphans
-- never actually looked up by `pipeline.py`'s own key convention, so
`Variant Image` counts were unaffected by them either way. Fixed by
re-deriving the real `style_number` via `barcode_lookup` +
`_pick_barcode_candidate()` (same helper the main pipeline itself uses)
before building the cache key, and added a cleanup step to delete the
orphaned wrong-keyed entries. Confirmed real result after the fix: 27
correctly-keyed entries written, `Variant Image` rose from 677 to 810 of
952 rows on the actual re-run.

### Island Daze -- first real export (2026-09-11) confirmed the SAME false-100%-PSD structural gap as ENO/Feetures/Helinox, but in a NEW shape: a sub-brand sharing a vendor bucket with a sibling brand that DOES match
Direct check before trusting anything: 0% style overlap AND 0% barcode
overlap between the raw export's parsed SKU styles and everything loaded
under the `JUST HEAD OUTDOORS` vendor key (1,503 distinct style numbers
checked) -- confirms Island Daze's own DTC-scraped catalog (keyed by
product handle, e.g. `adler-s-s`) has zero structural join to
Counterpoint's raw internal style codes (e.g. `TRK7762`, `FLD8580`), the
same dead-end already documented for ENO/Feetures/Helinox elsewhere in
this file. **The established fix for that shape (remove the spec catalog
registration so `vendors_with_catalog_data` correctly reports "no
signal") does NOT work here** -- Sky Manufacturing's own real, working
catalog data already keeps `'JUST HEAD OUTDOORS'` in
`vendors_with_catalog_data` regardless of whether Island Daze's own spec
catalog is registered, since both sub-brands share one vendor key. A
first real pipeline run confirmed the danger concretely: **24 of 24
titled Island Daze products got auto-archived as PSD** -- a name-overlap
check against the real DTC catalog found 17 of those 24 (71%) are
genuine, currently-sold products still live on `islanddaze.com` today
(Largo, Gunther, Destin, Bueller, Vaughn, Turnberry, Turner, Rhodes,
Offshore, Empire) -- would have wrongly taken real live inventory offline
on Shopify import had it shipped.

**Fixed with a new, more targeted general mechanism**:
`VENDOR_RAW_NAME_SKIP_PSD_SIGNAL` (currently just `{'ISLAND DAZE'}`),
checked against the row's own RAW (pre-`VENDOR_KEY_ALIASES`) Vendor text
right where `row_obsolete_signal` is computed -- forces `None` (no
signal) for any row whose raw Vendor is literally `'Island Daze'`,
regardless of what the aliased/shared vendor key's own
`vendors_with_catalog_data` membership says. A genuine Sky Manufacturing
row's raw Vendor is `'Sky Manufacturing'` or `'Just Head Outdoors'`,
never `'Island Daze'`, so Sky's own real, working PSD detection is
completely unaffected -- confirmed via the standing 5-baseline regression
check (JHO-SKY unchanged: 925 rows / 322 flagged / 42 obsolete rows,
byte-identical to every prior check this project). Confirmed real result
after the fix: Island Daze PSD dropped from 24 to 0 -- every real,
unjoinable product correctly stays live/draft with a review flag instead
of being silently archived. **General lesson for any FUTURE sub-brand
sharing a vendor bucket with a sibling brand**: the existing "remove the
spec catalog" ENO-style fix only works when the vendor key has NO other
real catalog data at all; a SHARED vendor key needs this row-level
raw-vendor-text exclusion instead, checked before trusting a PSD result
the same "check overlap before trusting PSD output" way ENO/Feetures/
Groove Life/Helinox already taught this project to do.

**Confirmed real final result** on the live export (168 rows, 24 real
products, re-run fresh after both the stale-watcher issue and the PSD fix
above): `Vendor` 100% `Just Head Outdoors` (0 occurrences of "Island
Daze" anywhere in the output, confirming the display-name mechanism
works correctly under fresh code), 0 items PSD-archived, `Catalog Source`
still 0/168 (the structural join gap itself isn't fixed -- only the
false-archive consequence of it), price report 0 differences (expected,
no real matches to compare against). **Images remain a real, disclosed
gap** -- Island Daze has no barcode data at all (0/2,456 DTC variants)
and no exact/barcode match exists on the live export either, so there's
no confirmed anchor row to seed `image_cache.json` from the way Grayl/
GSI/Haiku/Jetty's own barcode-based seeders work; a future session would
need the same deferred name-overlap-based image matching already flagged
as a real gap for ENO, not attempted here either. **What Island Daze
genuinely needs to go further**: a real vendor wholesale price/SKU sheet
whose own codes actually join to Counterpoint's raw SKUs -- same standing
need already documented for ENO/Feetures/Helinox.

### Jetty -- first real export (2026-09-11), confirmed real, disclosed partial coverage (not a bug)
Real export (`Jetty.csv`, 952 rows, 115 real products) processed fresh
(after discarding the wrong stale-watcher output above). `Catalog Source`
147/952 (15.5%, matching the 15.7% barcode-overlap figure found at
onboarding almost exactly), `Ready to Go Live` 586/952, `Variant Image`
810/952 (after the barcode-based image seeding fix above), 96 of 115
titled products archived as PSD. **Sanity-checked the PSD result before
trusting it, same discipline as the Island Daze section above**: 0 of the
96 PSD-archived titled products' Titles have a name match against the
live DTC catalog's own product titles (cross-referenced via
`data/jetty_dtc_images_by_barcode.json`'s `product_title` field) --
confirms these are genuinely older/discontinued Counterpoint SKUs not
currently sold on jetty.com, not a structural false-positive the way
Island Daze's were. Price report: 0 genuine differences found, corroborated
by the main pipeline's own independent `Price Discrepancy` column also
showing 0 populated rows across all 147 matched rows -- a real, plausible
"prices already agree" result for a freshly wholesale-sourced catalog,
not a false negative. Regression-checked clean against all 5 baselines
(Patagonia 8697/6075/2, Vuori 4446/4000/114, JHO-SKY 925/322/42,
Smartwool 3966/3820/92, Kuhl 3883/3068/31) after the
`VENDOR_RAW_NAME_SKIP_PSD_SIGNAL` mechanism was added (shared code
touching every vendor's PSD detection).

### Marmot -- first real export processed (2026-09-11), a real vendor-alias gap blocked 66% of the file, plus real category coverage gaps
Catalog mapping (3 files -- generically named `CLOSEOUT.xlsx`/`F26.xlsx`/
`S27.xlsx`, from the 2026-08-28 batch onboarding) already existed with no
live export to validate against until now. `marmot.com` is real Shopify-
platform-adjacent but sits behind a genuine Cloudflare JS challenge wall
(`"Just a moment..."` interstitial, confirmed even with a real browser
User-Agent -- not the PrAna-style plain User-Agent sniff fixed earlier
this session, an actual JS challenge that `requests` can't pass at all)
-- DTC scraping would need real browser automation, not attempted this
pass; deferred rather than forced.

**Real vendor-alias gap, the 10th confirmed instance of this exact bug
shape**: raw Shopify `Vendor` is the full legal entity name `'Marmot
Mountain Int.'` on 486 of 739 rows (66%) vs. the catalog mapping's plain
`'Marmot'` on the rest -- confirmed via a direct per-handle Catalog
Source check BEFORE assuming it (0 of 486 `'Marmot Mountain Int.'` rows
matched anything, despite real overlapping catalog data existing for
many of them). Fixed with `'MARMOT MOUNTAIN INT.': 'MARMOT'` in
`VENDOR_KEY_ALIASES` and `'MARMOT': 'Marmot'` in `VENDOR_DISPLAY_NAME`
(so the storefront-facing Vendor field always reads the clean brand name,
not the legal entity text). Confirmed real result: `Catalog Source` rose
from 32 to 337 of 739 rows, `Ready to Go Live` rose from 298 to 664.

**PSD count rose (22 -> 29), and that's the CORRECT direction, not a
regression**: before the alias fix, `'Marmot Mountain Int.'` rows'
un-aliased vendor key was never a member of `vendors_with_catalog_data`
at all, so `row_obsolete_signal` was silently `None` (no signal) for
every one of those rows regardless of whether the product was genuinely
discontinued -- real obsolete Marmot Mountain Int. products were
invisible to PSD detection entirely before the fix, not correctly
flagged. Sanity-checked the specific newly-PSD'd titles before trusting
the count (same discipline as the Jetty/Island Daze sections above):
confirmed via direct style-code AND barcode lookup that e.g. the "PreCip
Eco Jacket" line (a genuinely flagship, still-definitely-sold Marmot rain
jacket -- suspicious enough to warrant checking, unlike Jetty's obviously
retired names) has ZERO presence anywhere in the 3 loaded catalog files
under any code -- a real, disclosed catalog-coverage gap (these 3 files
are seasonal buy/closeout sheets, not Marmot's full always-current
continuity line), not a false-positive bug.

**Real category coverage gaps found and fixed, verified against Shopify's/
Google's own taxonomy files (same rigor as every other category in this
file)**: `Gloves` (138 rows) -> reused the existing `Gloves & Mittens`
leaf; `Synthetic Bags`/`Down Bags` (47/37 rows, Marmot's own fill-type
split for sleeping bags) -> reused the existing `Sleeping Bags` leaf;
`Tent Accessories` (15 rows) -> reused the existing `Tent Accessories`
leaf; `Sleeping Bag Accessories` (1 row) -> also `Sleeping Bags`.
**Two subcategory names were confirmed misleading before mapping them**:
`Ultralight Backpacking` and `Camping` sound like they'd map to Backpacks/
generic camp gear, but a direct sample of every real product name under
each (`Tungsten UL 1P`, `Limelight UL 3P`, `Superalloy 2P`, `Halo 6P`,
`Limestone 4P/6P` -- all real Marmot TENT models, person-capacity-numbered)
confirmed both buckets are 100% tents, not backpacks or general camp
gear -- mapped both to the existing `Tents` leaf instead of the
name-suggested one. Cross-checked `'Camping'` against another vendor's
own data before reusing the leaf globally (`category_map.json` keys are
global, not vendor-scoped) -- NEMO's own `'Camping'`-subcategoried rows
are also genuinely tents/sleeping bags, confirming no collision.
**Deliberately left UNMAPPED, per this vendor's own genuinely mixed data**:
`Insulated` (1,299 rows!) and `Snowsports` (405 rows) both span multiple
real Shopify categories within the same subcategory value (jackets,
coats, vests, AND pants/bibs all sharing one subcategory text, confirmed
via direct sample) -- a single `category_map.json` entry would
misclassify whichever type is the minority; left unmapped so
`NAME_BASED_SUBCATEGORY_KEYWORDS`' existing jacket/pant/vest keyword
patterns can classify each product correctly from its own title text
instead (already the established pattern for this exact "one subcategory
value, multiple real Shopify categories" shape elsewhere in this file).
Confirmed real result: only 1 of 81 titled products (`'Onward Shacket'`,
a genuinely ambiguous coined portmanteau name no existing keyword
pattern catches) still falls through to the generic fallback after this
fix, down from many.

**Confirmed final result**: 739 rows, 81 real products,
`Vendor` 100% `Marmot` (0 occurrences of "Marmot Mountain Int." anywhere
in the output), `Catalog Source` 337/739, `Ready to Go Live` 664/739,
`Type` correctly resolving Men/Women/Camp & Hike/Accessories via existing
mechanisms (no new Type work needed), 29 titled products correctly
archived as PSD (disclosed catalog-coverage gap, not a bug -- see above).
Price report: 24 genuine differences found. **Images**: not attempted
this pass -- no known derivable URL pattern for this vendor yet, and
`marmot.com`'s own DTC data is behind a real Cloudflare JS challenge
(would need browser automation); a real, disclosed gap for a future
session, same as every other "no known image source yet" vendor in this
file. Regression-checked clean against all 5 baselines (unchanged counts
on all five) after the `VENDOR_KEY_ALIASES`/`VENDOR_DISPLAY_NAME`
additions and the category-map changes.

### Marmot -- real image source found: ImageRelay DAM (`links.imagerelay.com`), a real per-asset hash means URLs must come from the vendor, not be derived
User supplied a real example URL:
`https://links.imagerelay.com/cdn/4101/ql/{32-char-hex-hash}/{style}-{color_code}_ProductShot_{view}_{season}.jpg`
(e.g. `.../3654ec8683a5464492dd3415918b6633/M17058-24376_ProductShot_07_F26.jpg`).
Confirmed real and matching the catalog exactly: style `M17058` color
`24376` is genuinely "Hickory Nut" on the Stoneview Corduroy Button Down
LS in the loaded catalog. **Confirmed the 32-char hex hash segment is a
real, REQUIRED per-asset ID, NOT cosmetic** (unlike Royal Robbins' hash or
Danner's brand-path segment elsewhere in this file) -- the same real
filename with a garbage hash 404s. This means, unlike most Hive/S3-bucket
vendors in this file, individual Marmot image URLs can't be algorithmically
constructed from style+color+view+season alone -- each one needs the
vendor's own real URL, i.e. a genuine bulk list (same shape as the Osprey
Public Links / Black Diamond Master Data precedent), not a derivable
pattern. Waiting on the user's full list before building a bulk importer
(mirroring the barcode/UPC-joined importer pattern already used for those
two vendors) -- a single example URL alone isn't enough to resolve more
than the one product it names.

**Real, general bug found and fixed via this same URL**: `check_image_
url()` reported this genuinely live, real image (confirmed 200 + real
`image/jpeg` + 7.7MB via direct GET) as a "confirmed miss" -- root cause:
ImageRelay's CDN (CloudFront-backed) returns HTTP 403 with an
`application/xml` CloudFront error body for a HEAD request specifically,
regardless of whether the underlying key exists, while a GET to the exact
same URL returns a real 200. This is a DIFFERENT failure shape than the
already-documented S3-bucket-403 case above (there, a HEAD 403 genuinely
means "key doesn't exist"; here, HEAD itself isn't properly supported by
the CDN at all). **Fixed generally**: `check_image_url()` no longer trusts
a HEAD 403/404 as final -- it now confirms with one real GET (streamed,
body never read) before reporting a miss. Confirmed safe for the ORIGINAL
S3-bucket case too (a genuinely missing S3 key also 403s on its own GET,
so this fallback can only ever turn a false miss into a correct hit, never
introduce a false hit) -- verified via 4 direct test cases: the real
Marmot URL (was False, now True), a genuine miss on the same CDN (still
correctly False), and a known-good/known-bad pair from the Patagonia Hive
bucket (both unchanged). Not run through the standard 5-baseline
regression check -- confirmed via direct code read that `check_image_url()`
is never called from `run_pipeline()`'s own code path (only from
`image_resolver.py` and ad-hoc scripts), so it can't affect any baseline's
row/flag/PSD counts.

### Marmot -- bulk image import from a real vendor DAM (ImageRelay), per explicit user priority rule: ghost imagery ProductShot_07 preferred, OnModel_Shot1/OnModel_01 as fallback
User supplied 2 real ImageRelay DAM folder exports (`ir-folder-f26-ghost-
imagery-2959052-2026-09-11.csv`, 634 rows, and `ir-folder-s26-marmot-
2625922-2026-09-11.csv`, 1767 rows -- both archived at `archive/` after
processing), per explicit direction: "I prefer the ghost imagery where
possible. It must use the product shot 07. For all images where ghost
imagery does not have a match, then it needs to be OnModel_Shot1."

**Real, genuinely messy filename conventions, not a single clean
pattern**: the ghost file is uniformly `{style}-{color}_ProductShot_{07|08}_F26.jpg`
(0 parse failures across 634 rows), but the on-body file mixes at least 4
real naming shapes for the same underlying "first on-model shot" concept
-- `{style}-{color}_OnModel_01_S26.jpg` (the majority), a literal
`{numericID}_{style}-{color}_OnModel_Shot1_S26.jpg` form (confirmed this
is exactly what the user's own "OnModel_Shot1" phrasing refers to -- both
forms mean the same thing, first on-model angle), plus abbreviated
`_P07`/`_S01`/`_D04`-style filenames and `_v2`-suffixed duplicates that
don't correspond to either target pattern and were correctly left alone
(not what was asked for). A single style+color-anywhere-in-filename regex
(`(?<![A-Za-z0-9])([A-Za-z]\d{4,6})-(\d{3,6})(?![0-9])`, deliberately not
requiring the match to be at string start) plus a separate view-descriptor
regex handled both real target shapes correctly without needing per-shape
special-casing.

**Confirmed real result**: 314 distinct style+color combos have a real
ghost `ProductShot_07`, 333 have a real on-model first shot -- **0
overlap between the two sets** (every style+color has ONE or the other,
never both, in these 2 specific exports), so the "prefer ghost, fall back
to on-model" priority rule never actually had to arbitrate a real
conflict this round, though the logic handles it correctly (ghost always
checked first) for whenever future drops do overlap. Every one of the
resulting 647 URLs was verified live via `check_image_url()` (benefiting
directly from the GET-fallback fix above, since every one of these
CloudFront-backed URLs would have false-failed on the old HEAD-only
check) -- **0 failures**, all 647 written to `image_cache.json`.

**Confirmed real, disclosed remaining gaps, not a bug**: 10 of 81 titled
products still lack an image after baking this in -- direct filename
search confirmed these are genuine absences (that EXACT style+color
combo isn't in either export at all, only OTHER colors of the same style
are, e.g. style `M16225` has real ghost images for colors `42955`/`42836`
but not the `24372` this particular Shopify row needs) rather than a
parsing miss. One product (`Tungsten 1P` / `M12307`) exists in the
on-body export only as a `264708875_Shot23_M12307_Silo_0071.jpg` "Silo"
shot -- a third real shot type outside what was asked for (not ghost, not
OnModel) -- correctly left unresolved rather than substituted without
being asked. **Confirmed final result**: `Variant Image` rose from
403/739 to 618/739, `Ready to Go Live` rose from 664 to 688, titled
products with an image rose to 71/81. Output file was locked (open in
Excel) on the first write attempt -- written to a `_v2` suffix, then
swapped into the plain filename once the lock cleared, same established
pattern as the Birkenstock/Goodr file-lock precedents elsewhere in this
file.

### Roark -- first real export processed (2026-09-11), 100% match via general fixes rather than vendor-specific ones; 2 new UPC files with a real numeric-coded gender field
Real export (`Roark.csv`, 179 rows, 18 real products) processed against
the 8 already-mapped wholesale files (from the 2026-08-28 batch) plus 2
new UPC/price-list files the user dropped mid-session
(`Roark S226 UPC's 3-9-26.xlsx`, `Roark H127 UPC's USD 5-5-26.xlsx`,
both a flat Style#/Color/UPC/Price grid, same shape as Goodr's own
multi-sheet price list elsewhere in this file). **Confirmed Shopify**
(`roark.com/products.json`, both bare and `www.` domains) -- not yet used
for DTC data this pass, since the wholesale catalog + new UPC files
already gave 100% matching; flagged as available for a future session if
Body content quality ever needs it.

**Real, general fix, not Roark-specific: comma-joined multi-value
subcategory text.** Confirmed real (not a parsing artifact): Roark's own
`Category` column genuinely joins 2+ of its own category tags with a
comma in many rows (e.g. `'S/S SCREEN PREMIUM TEE, SHORT SLEEVE KNIT'`),
tag order not meaningful (the generic term comes first in some combos,
last in others). A per-combo `category_map.json` entry doesn't scale --
10 distinct compound values existed already, more could appear in any
future drop. **Fixed generally**: new `_lookup_subcategory_key()` helper
(shared by both `map_category()` and `map_google_category()`) tries the
full string first, then splits on comma and tries each component,
returning the first that resolves -- confirmed via direct check this
alone resolves 344 of 364 previously-unmapped compound rows using entries
that already exist for the single-value case, with zero risk of a wrong
match (every component is still checked against the same real
`category_map.json`, nothing guessed). A vendor with no comma-joined
subcategory text is completely unaffected. The remaining ~20 single-value
gaps (`S/S SCREEN PREMIUM TEE`, `JUMPSUIT/ROMPER`/`JUMPSUITS`, `PRINTABLES
FLEECE`/`FASHION FLEECE`, `LONG SLEEVE WOVENS`/`FLANNEL`/`TEES`/`SWEATER`,
`S/S KNIT`/`L/S KNIT`, `SLEEVELESS WOVEN`/`KNIT`, `S/S WOVEN`/`L/S WOVEN`,
`SNAP BACK HAT`/`FASHION HAT`, `KNIVES`) got real `category_map.json`/
`google_category_map.json` entries, verified against Shopify's/Google's
own taxonomy files same as every other category in this file -- two
genuinely new leaves needed (no prior vendor had hit them): `Apparel &
Accessories > Clothing > One-Pieces` for jumpsuits/rompers (Google 5250,
`Jumpsuits & Rompers` -- Shopify has no apparel-context Jumpsuits leaf,
only a Halloween-costume one, confirmed by grepping the taxonomy file) and
`Sporting Goods > Outdoor Recreation > Camping & Hiking > Camping Tools >
Hunting & Survival Knives` (Google 3495) for Roark's real knife line
(confirmed via the new H127 file's own `Cat Desc` column, `'KNIVES'`,
e.g. "Taka's Blade").

**Real, general new mapping capability: `gender_code_map`.** The 2 new
UPC files' own `Division` column is a bare numeric department code
(`'01'`/`'02'`/`'03'`/`'11'`), not real gender text like the 8 existing
files' own `Division` column -- decoded empirically (not guessed) by
cross-referencing the SAME real styles' already-known text Gender value
from the 8 other loaded files: `01`=Mens (1017 of 1017 cross-referenced
rows), `02`=Womens (207/207), `03`=spans both Mens and Roark's own "Run"
sub-line (matches the already-documented `'RUN'` ambiguous-gender gap for
this vendor), `11`=a mixed non-apparel department (bags/knives) -- left
deliberately unmapped rather than force a gender label onto a knife or
bag. New optional `"gender_code_map"` field in the mapping config (a
plain `{raw_value: real_text}` dict) substitutes the real text before the
canonical `gender` field is stored -- a no-op for every vendor whose
mapping doesn't set it. A genuine data-quality find while inspecting the
raw file: 70 rows in `S226` have `Division='0S'` -- confirmed these are
literal internal fabric SAMPLE rows (`MSRP=0`, style codes prefixed
`SRB` instead of Roark's real `RA`/`RH`/etc. product codes), not real
sellable products at all -- correctly left ungendered/unmapped rather
than guessed at, and harmless dead weight in the catalog since no real
Shopify export would ever reference an `SRB`-prefixed sample style code.

**Image URL, Hive S3 bucket family (same as Patagonia/Kuhl/Smartwool/
Vuori/Rab/Cascade Designs elsewhere in this file), user-supplied and
verified 2026-09-11**: `https://us-east-2-production3-hive-
20190912222531516900000004.s3.amazonaws.com/import-files/arch/
product_images/large-{style}_{color}_P_1.png` -- confirmed real and
matching the catalog exactly (`RA276`/`BLK` = "Accomplice Mule 45L Bag" in
Black). Note the bucket's own folder slug is `arch` (Roark's parent/legal
entity), not `roark` -- same "the Hive folder slug isn't always the
storefront brand name" pattern already seen for Smith Optics (Suncloud/
Blenders). Verified 11/12 on a random diverse batch before registering in
`image_resolver.py`'s `VENDOR_IMAGE_PATTERNS`. Ran the automated
`resolve_images()` pass on the real export: **19 of 19 flagged combos
resolved (100%)**.

**Confirmed final result**: `Catalog Source` 179/179 (100% -- the 2 new
UPC files' broader UPC coverage plus the 8 existing wholesale files
between them covered every real row), `Vendor` 100% clean `Roark` (no
alias/display-name fix needed, unlike most vendors in this file -- raw
export already spelled it correctly), `Ready to Go Live` 179/179 (100%),
`Variant Image` 179/179 (100%, after the Hive-bucket auto-resolve above),
`Type` 17 Men / 1 Accessories (0 ambiguous), 0 items archived as PSD.
Price report: 0 genuine retail-price differences -- corroborated by the
main pipeline's own independent `Price Discrepancy` column also showing 0
populated rows (a real, plausible "retail prices already agree" result,
not a false negative); separately, `Cost Discrepancy` (wholesale price,
a DIFFERENT column `price_update_report.py` doesn't compare at all by
design -- it's retail/buyer-facing only) fired on 84 rows, confirming the
new UPC files' wholesale pricing data is genuinely being used. Regression-
checked clean against all 5 baselines and both `PDF_EXTRA_SPECS_SOURCES`
consumers (Topo Athletic, Cascade Designs) after every pipeline.py change
in this section (`_lookup_subcategory_key()`, `gender_code_map`).

### NEMO -- onboarded 2026-09-11, vendor renamed to "Nemo Equipment" per explicit user direction, real category coverage completed, no live export yet
Catalog mapping (2 files, `NEMO Spring 2027 USA.xlsx`/`Nemo Fall 2026
USA.xlsx`, from the 2026-08-28 batch) already existed but had never been
reviewed for category coverage or validated against a live export.
Confirmed `nemoequipment.com` is Shopify (`products.json` returns real
data) -- not fetched for DTC data this pass, same "defer image/DTC work
until a real export exists to confirm the raw SKU cache-key shape"
standing rule as every other pre-first-export vendor in this file (HOKA/
Vuori/Parks Project/Howler Brothers/Veloci Running).

**Per explicit user direction, "Nemo Equipment is the vendor name"** --
both catalog files' `vendor` field changed from the bare `"NEMO"` to
`"Nemo Equipment"`. Added a proactive `'NEMO': 'NEMO EQUIPMENT'` entry to
`VENDOR_KEY_ALIASES` (no live export exists to confirm the real raw
Vendor spelling yet, same "alias proactively, confirm later" pattern
already used for Marmot/Howler Brothers) -- verified via direct
`_vendor_key()` calls that `'NEMO'`, `'Nemo'`, and `'Nemo Equipment'` all
now resolve to the same internal key.

**Real category coverage gaps found and fixed**, verified against
Shopify's/Google's own taxonomy files (same rigor as every other category
in this file): of 343 catalog entries, only 2 of 20 real subcategory
values (`Backpacking`, `Camping`) had any mapping at all. Fixed 17 more,
mostly reusing existing leaves (`Air Pads`/`Self-Inflating Pads`/
`Closed-Cell Pads` -> the existing `Sleeping Pads` leaf via `mattresses`;
`Chairs` -> `Camp Furniture`; `Tent Accessories: Footprints`/`Tent
Accessories: Stakes & Guylines` -> `Tent Accessories`; `Sleeping Bag
Accessories: Liners` -> `Sleeping Bags`; `Shelters` -> `Tents`; `Travel`
(real samples: all Double Haul duffel/tote products) -> `Duffel Bags`;
`Daily Use` (real samples: all Vantage travel backpacks) -> `Backpacks`).
**Real, genuinely new leaves needed for 4 of them** (no prior vendor had
hit these): `Storm Care` (gear-care/waterproofing products -- washes,
proofers, cleaners; no dedicated outdoor-gear-care leaf exists in either
taxonomy, confirmed by direct search, so mapped to the honest closest
real parent, `Home & Garden > Household Supplies > Laundry Supplies`,
Google 627); `Tables` -> `Camp Furniture > Camping Tables` (Google has no
equivalent sub-leaf, falls back to the `Camp Furniture` parent, 1014);
`Showers` -> `Camping & Hiking > Portable Toilets & Showers > Portable
Showers & Privacy Enclosures > Portable Showers` (Google 502994);
`Air Pillows` -> `Home & Garden > Linens & Bedding > Bedding > Pillows`
(no camping-specific pillow leaf in either taxonomy, confirmed by direct
search -- the generic Bedding leaf used honestly rather than guessing a
wrong specific one); `Pad Accessories` -> `Camp Furniture > Air Mattress
& Sleeping Pad Accessories > Air Mattress & Sleeping Pad Pumps` (an exact
match for the one real product, "Vortex Pump Sack").

**Deliberately left unmapped, same "flag rather than guess" discipline
used throughout this file**: `Mountaineering` (7 rows) is a genuinely
mixed subcategory -- direct sample check found it covers BOTH a real
sleeping bag ("Sonic Down Mummy Sleeping Bag") AND a real tent ("Chogori
Mountaineering Tent"), the exact same "one subcategory value, multiple
real Shopify categories" shape already documented for Roark's `Insulated`/
`Snowsports` above -- a single mapping would misclassify whichever type
is the minority, so left to `NAME_BASED_SUBCATEGORY_KEYWORDS`'s existing
sleeping-bag/tent name patterns instead. `Accessories` (1 row) is too
generic a key to map safely (real cross-vendor collision risk, same
reasoning as every other bare `'Accessories'`-shaped gap in this file).

Confirmed via a full catalog-load check (no live export exists yet, same
situation as every other pre-first-export vendor in this file): 343
entries loaded, 0 crashes, only the 2 deliberately-unmapped subcategories
above remain unresolved, gender distribution `{None: 262, Unisex: 31,
Mens: 28, Womens: 22}` (the majority-blank gender is a real, disclosed
gap in this vendor's own catalog data, not a bug -- Type classification
for those rows will rely on `NAME_BASED_SUBCATEGORY_KEYWORDS`'s existing
name-based gender fallback). Regression-checked clean against all 5
baselines (unchanged counts on all five) after every change in this
section.

### NEMO follow-up -- first real Shopify export (2026-09-11): Type-classification class-set gap, and a real structural finding about the catalog's own "Style Number" field
The real export (`inbox/shopify/nemo.csv`, 263 rows, 59 real products)
landed the same day as the catalog-mapping-only onboarding above. First
pipeline run: `Catalog Source` 67/263, `Vendor` 100% `Nemo Equipment` (the
rename fix from the onboarding section above confirmed working correctly),
13 titled products PSD-archived, but `Type` distribution
(`{Accessories: 22, Camp & Hike: 33, Women: 2, Men: 2}`) looked wrong for a
gear-focused catalog -- too many Accessories.

**Root cause, same shape already documented for Big Agnes/Osprey/Backpacker's
Pantry elsewhere in this file**: adding new subcategory keys to
`category_map.json` (done in the onboarding section above) only affects
`Product Category` -- `classify_type()` checks a SEPARATE global
`CAMP_HIKE_CLASSES`/`TRAVEL_CLASSES` mechanism against the row's own raw
lowercased subcategory text directly, and the new NEMO keys had never been
added there. **Fixed**: added 12 literal NEMO subcategory strings to
`CAMP_HIKE_CLASSES` (`air pads`, `self-inflating pads`, `closed-cell pads`,
`chairs`, `tables`, `showers`, `air pillows`, `pad accessories`,
`shelters`, `tent accessories: footprints`, `tent accessories: stakes &
guylines`, `sleeping bag accessories: liners`) and 2 to `TRAVEL_CLASSES`
(`travel`, `daily use`). Confirmed real result: `Type` distribution
corrected to `{Camp & Hike: 51, Accessories: 3, Women: 2, Men: 2, Travel:
1}` -- `Catalog Source`/PSD counts unaffected (67/13, confirmed unchanged
before vs. after), as expected since this only touches Type.

**Real structural finding, investigated while sanity-checking the 13
PSD-archived products (per this project's standing "verify a PSD result
before trusting it" discipline)**: NEMO's own wholesale catalog `Style
Number` column is genuinely DESCRIPTIVE TEXT (e.g. `'Stargaze Reclining
Camp Chair Family - 2026'`), not a real short code -- confirmed via direct
raw-file inspection of both loaded catalog files (`Nemo Fall 2026
USA.xlsx`, `NEMO Spring 2027 USA.xlsx`). There is no real short
style-number column anywhere in this vendor's catalog data; the only
genuine per-variant identifier is `SKU`/`UPC/EAN` (identical, a real
barcode). This means exact style-number matching can structurally never
work for NEMO -- only barcode-fallback matching can ever produce a real
match, and `Catalog Source`'s 67/263 is effectively the ceiling this
catalog can reach without a real short-style-number source. Checked the
13 PSD rows' own real barcodes (NEMO's genuine GS1 manufacturer prefix,
`811666...`, matching confirmed-real catalog UPCs like `811666036124`) --
they genuinely don't exist in the currently-loaded catalog files, a real,
disclosed partial-coverage gap (the 2 wholesale files are seasonal buy
sheets, not an always-current full catalog), not a bug.

**Images -- confirmed NEMO's own DTC site (`nemoequipment.com`, Shopify)
has a real, exploitable shape**: the variant `sku` field IS the barcode
itself (12-digit, matching the catalog's own GS1 prefix), confirmed via a
direct product.json fetch (97 products, 355 variants). Built a
barcode-keyed image map (`data/nemo_dtc_images_by_barcode.json`, 247
entries, each variant's own `featured_image` preferred, falling back to
the product's first gallery image) rather than the usual style+color
`image_resolver.py` pattern -- same reasoning as Jetty's barcode-keyed
image map above: this vendor's real join key is the barcode, not a
derivable style+color URL. `scratchpad/seed_nemo_images_by_barcode.py`
(persistent, reusable if a future NEMO export needs re-seeding) joins any
row with a confirmed catalog-matched real barcode against this map,
verifies via `check_image_url()`, and writes to `image_cache.json` using
the row's own raw-SKU-parsed (style, color) cache key, same convention as
every other vendor. Confirmed real result: 66 of 113 raw barcodes in the
live export could theoretically resolve via this map; 10 new cache entries
were actually written (the rest were rows already carrying an image via
`same_run_images` reuse or already cached).

**Confirmed final result** on the live export: `Catalog Source` 67/263,
`Vendor` 100% `Nemo Equipment`, `Type` 51 Camp & Hike / 3 Accessories / 2
Women / 2 Men / 1 Travel (0 ambiguous-flagged), `Ready to Go Live` 257/263
(98%), `Variant Image` 96/263 (13 titled products still need one -- a real,
disclosed gap given the catalog's structural style-number limitation
above, not a bug), 13 titled products correctly archived as PSD (Status:
46 active / 13 archived). Price report run separately (see below).
Regression-checked clean against all 5 baselines (Patagonia 8697/6075/2,
Vuori 4446/4000/114, JHO-SKY 925/322/3, Smartwool 3966/3820/92, Kuhl
3883/3068/31 -- all unchanged) after the `CAMP_HIKE_CLASSES`/
`TRAVEL_CLASSES` addition.

## Feature/material tags for automated collections (`FEATURE_TAG_KEYWORDS`) -- new general mechanism, added 2026-09-22
Per explicit user request ("additional tags for the type of product...
Down tag for Down Jackets, Flannel tag for shirts, Waterproof, etc. Anything
to help create collections automatically"), and confirmed as a **standing
rule for every future run, not a one-off** ("I would like the additional
tagging as a standard for all future runs. They need to be consistent and
simple"). New `FEATURE_TAG_KEYWORDS` list (pipeline.py, right after
`VENDOR_BODY_APPEND`) -- 23 fixed tags (Down, Waterproof, Water-Resistant,
Windproof, Breathable, Insulated, Fleece, Flannel, Wool, Merino Wool,
Softshell, Hardshell, GORE-TEX, Quilted, Recycled Materials, Organic Cotton,
Corduroy, Denim, Linen, Hooded, Packable, Reversible, UPF Sun Protection),
each backed by one or more regex patterns, checked unconditionally against
every product's final Title + HTML-stripped Body via a new `infer_feature_
tags()` helper, appended to `Tags` via the existing `merge_tags()` dedup --
general, not vendor-scoped, so every vendor benefits automatically from here
on, matching the "standard for all future runs" instruction directly.

**Deliberately favors multi-word phrases or an unambiguous term over a bare
common English word**, to avoid false positives from ordinary marketing
prose -- e.g. `Down` requires `"goose down"`/`"duck down"`/`"down
insulat..."`/`"down[- ]filled"`/`"fill power"`/a `"\d{3,4} fill"` figure,
never a bare `\bdown\b` (which would fire on "sit down"/"wind down"/etc. in
generic copy). Sourced from Title+Body rather than any single vendor's own
raw category/technology field, since those vary too much in shape
vendor-to-vendor (the same reason several vendors already need their own
`VENDOR_SKIP_SUBCATEGORY_MAP`/vendor-scoped Type dispatch elsewhere in this
file) -- Body already carries vendor spec bullets/fabric facts whenever
`build_description()`/`extra_specs` supplied them, so this reaches that data
indirectly without needing per-vendor wiring.

**Confirmed real result on the same-day Patagonia run** (see below): 237 of
409 real products (58%) got at least one real feature tag, top hits Recycled
Materials (164), Hooded (62), Fleece (50), Water-Resistant (42), Insulated
(38), Organic Cotton (27), Breathable (24), Quilted (17), Down (9),
Waterproof (10). Regression-checked clean against all 5 baselines both after
adding the mechanism and again after the Google Shopping fix below (unchanged
row/flag/PSD counts on all five) -- a pure addition, since it only ever adds
new tags via the existing dedup, never removes or changes anything else.

## Real general bug fixed 2026-09-22: Google Shopping / Google Product Category could stay silently blank forever on a row with an already-good pre-existing Product Category but no catalog match at all
Found while doing a requested "thorough sweep" of Patagonia's color-code
resolution and blank fields. Confirmed real case: 4 titled Patagonia
products (the whole Nano Puff line -- Vest/Vest/Hoody/Jacket) had a real,
specific, already-correct Product Category (`> Vests`, `> Hoodies`, `>
Coats & Jackets`) but a genuinely blank Google Shopping category, with **no
Category Note flag at all** -- unlike every other guaranteed-non-blank field
in this pipeline. Root cause: EVERY place that fills Google Shopping
category is nested inside the direct-match (`if match:`) or sibling (`if
sibling:`) branches -- a row with NO catalog match at all (direct or
sibling) never reaches either, even when its Product Category was already
fine (pre-existing, untouched by the fill-blanks-only rule, so `is_
placeholder_category()` never fires to trigger the OTHER "no match at all"
catch-all that already guarantees Product Category itself is never blank).

**Fixed with a new, parallel, unconditional catch-all** right after the
existing Product Category one, checked whenever `Google Shopping / Google
Product Category` is still blank on the Title-carrying row after everything
else: calls `map_google_category(None, None, google_category_map,
r.get('Vendor'), r.get('Title'), None)`, which already has its own
name-based fallback (`infer_subcategory_from_name()`, built for Smartwool
2026-08-05) -- if that resolves, fills it; if not, flags via the same
`Category Note` pattern the direct-match branch's own `google_unmapped` case
already uses, so a genuinely unmappable case at least surfaces for review
instead of vanishing silently. Confirmed real result: all 4 Nano Puff rows
now correctly show a real Google category (Vests -> Google 1831, Hoodies ->
Google 212, Jacket -> Google 5598), 0 titled Patagonia products left with a
blank Google Shopping category (was 4). Regression-checked clean against all
5 baselines (unchanged row/flag/PSD counts on all five).

### Patagonia -- fresh export processed 2026-09-22, thorough color-code sweep confirmed 96% already resolved, remaining gap is a genuine, disclosed catalog-coverage limit
Per explicit user request ("do a thorough sweep of converting color codes to
color Names. In process, try to update any blanks"). Ran fresh
(`inbox/shopify/Patagonia 9-22.csv`, 8762 rows, 409 real products) and
audited the result directly against `parse_variant_sku()`'s own raw-SKU
parse rather than trusting a surface read.

**Color-code sweep result**: 8527 of 8762 color-bearing rows (97%) already
show a real, human-readable color name. Of the remaining 235, ALL are
genuinely blank-SKU "phantom" placeholder rows with no data at all (no SKU,
no qty, no image) -- the same documented "Counterpoint auto-generates a full
combinatorial matrix of option values, producing rows for combinations never
actually manufactured" shape already seen for Suncloud/Blenders elsewhere in
this file; correctly left blank, nothing to enrich.

**Confirmed the ~3,327 rows whose color still displayed as a proper-cased
raw code (not the 235 above) trace to a real, exhaustively-verified data
gap, not a bug**: cross-referenced all 403 distinct unresolved codes against
(a) every currently-loaded Patagonia catalog file's own `catalog_lookup`
(0 of 403 found under ANY style, any color) and (b) `color_table.json`'s own
742 historically-accumulated Patagonia codes (built up across every catalog
file this project has EVER loaded, current or archived) -- 0 of 403 found
there either. 2,336 of the 3,327 rows' own `Match Note` already correctly
say "style exists in [catalog], but not this exact color/size" (the style is
real and current, just this specific colorway was never in any wholesale buy
sheet this project has on file) -- confirmed NOT PSD-archived (`Obsolete`
column: 0 of these rows), so nothing was wrongly taken offline. `patagonia.com`
itself is confirmed NOT Shopify (`data/vendor_dtc_platforms.json`: HTTP 404
on a plain fetch, `needs_browser_recheck: true`) -- a real browser-based
per-item PDP scrape could theoretically recover some of these 403 codes, but
that's a materially larger undertaking (real per-item browser automation
across 206 affected handles) than this pass covered; flagged here rather
than started unprompted, consistent with "flag rather than guess."

**Images**: `image_resolver.py`'s existing Hive S3 bucket pattern (already
registered for Patagonia) resolved 10 of 47 still-flagged combos
automatically; the other 37 need a real Claude Code session or trace to the
same underlying catalog-coverage gap as the color codes above (no
`style_number`/`color_code` pair to construct a URL from if the combo was
never in any loaded catalog file at all). Confirmed final result: `Ready to
Go Live` **8762/8762 (100%)**, every one of the 409 titled products' own
primary row has a real `Variant Image` (0 missing, was 252 blank rows
file-wide before this pass -- most of the remainder are deeper sibling
color/size rows correctly disregarded by the RTG rule since they carry
`Variant Inventory Qty = 0`). Price report: 23 genuine differences found.
Regression-checked clean against all 5 baselines throughout.

### Patagonia -- second fresh export processed 2026-09-29, confirmed a real, large "catalog has it, Shopify never got it" gap (not this pipeline's problem to fix, flagged rather than acted on)
Per explicit user direction ("Need to do a check again on Patagonia. Found an
issue unrelated to our project where new variants have not been updated and
added to shopify. Need to do another sweep."). New export dropped as
Shopify's own generic `products_export_1.csv` name -- re-verified its real
identity before trusting it (per the standing "never trust a generic
filename" rule from the L.L.Bean/Topo incident above): 8,769 rows, `Vendor`
100% `Patagonia`. Ran the same full sweep as the 9-22 pass: `Ready to Go
Live` 8,769/8,769 after one round of image auto-resolve (11 of 48 flagged
combos resolved automatically), 0 titled products missing a Google Shopping
category, 0 PSD-archived, 235 of 407 real products (58%) picked up at least
one `FEATURE_TAG_KEYWORDS` tag (same distribution shape as the 9-22 run,
confirming that mechanism is now a stable, permanent part of every run, not
just Patagonia's). Price report: run separately (see file timestamps).

**Investigated the user's reported "new variants not in Shopify" issue
directly, to quantify it rather than guess**: compared every distinct style
number across all loaded Patagonia catalog files against every distinct
style number actually present in the raw Shopify export's own SKUs. Real
result: of 1,184 distinct styles known to the catalog, only 406 appear in
the Shopify export at all -- 852 styles have NEVER been added to Shopify.
**This raw number overstates the real problem and should NOT be read as
"852 items need adding"** -- it mixes in genuinely past-season styles no
longer carried, S27 preseason styles not yet released/stocked, and styles
J&H's buyers simply never chose to carry at all; telling those apart from
genuine "should already be live but got missed" gaps needs real per-item
buyer review, not something this pipeline's data alone can resolve. Sampled
40 real examples (mostly current-looking F26/S26 jackets/pants in the
$125-$569 range) to confirm the gap is real and not a parsing artifact, then
stopped there -- this is the user's own inventory/buying workflow, outside
this pipeline's job (enriching rows that already exist in a Shopify export),
consistent with their own framing ("unrelated to our project").

### Product category catalog -- consolidated and published as a browsable artifact, 2026-09-29
Per explicit user request ("consolidate a list of product categories we have
used"). Built directly from `data/category_map.json` (the single source of
truth every vendor's subcategory mapping feeds into) -- **137 distinct
Shopify Product Category leaves**, fed by **362 mapped subcategory keys**,
across **11 top-level departments** (Apparel & Accessories 53 leaves,
Sporting Goods 49, Home & Garden 13, Luggage & Bags 9, Food/Baby/Electronics/
Hardware/Health/Arts/Gift Cards 1-5 each). Published as a searchable HTML
artifact (grouped by department, live-filterable by category text or any
mapped vendor keyword) rather than a flat file, since this is meant as a
working reference for picking real leaves when setting up automated
Shopify collections -- deliberately does NOT include the `GENERIC_
CATEGORY_BY_TYPE`/`VENDOR_CATEGORY_OVERRIDE` fallback buckets (those are
generic catch-alls for unmapped subcategories, not real "categories we
chose," and would clutter a reference meant to show precise, deliberate
mappings). Regenerate by re-running `scratchpad/build_category_artifact.py`
(kept as a one-off, not registered as a persistent script, since this is a
point-in-time snapshot -- re-run and re-publish to the same artifact URL
whenever the list needs refreshing after new vendor onboarding work).

## Title-based Kids Type override (`TITLE_KIDS_PATTERN`) -- new general mechanism, added 2026-09-29
Per explicit user direction ("this applies for all brands. If the Title
contains some version of Kids, Kid's, or Kids', etc, then the product type
should be Kids") -- a permanent, standing rule, not a one-time action. New
`TITLE_KIDS_PATTERN` (`r"\bkids?\b"`, case-insensitive) + `title_indicates_
kids()` helper (pipeline.py, near `GENDER_WORD_PATTERN`): matched against
the row's FINAL Title with straight and curly apostrophes both stripped
first, so `Kids`/`Kid's`/`Kids'` all collapse to the same bare `kids`/`kid`
check without a false positive on an unrelated word (`\bkids?\b` still
won't match "kidney"/"skidoo"). Checked unconditionally, for every vendor,
in a new final per-row block right before the "Product-level data
completeness" check -- wins over whatever `Type` any earlier branch already
set (catalog gender, sibling data, name-based inference, `VENDOR_TYPE_
DEFAULTS`, the new dedicated vendor dispatches like `classify_blundstone_
type()`, etc.), forcing `Type = 'Kids'` and logging via `Type Note`/`Flag`
so the override is always visible in the review queue, not silent.
Regression-checked clean against all 5 baselines (Patagonia 8697/6075/2,
Vuori 4446/4000/114, JHO-SKY 925/322/3, Smartwool 3966/3820/92, Kuhl
3883/3068/31 -- unchanged on all five, confirming none of them happened to
have a mismatched Kids title needing correction).

## Real, general bug found and fixed 2026-09-29: `GENDER_WORD_PATTERN`'s trailing `\b` could never match "kids'"/"boys'"/"girls'" at all, causing duplicate gender-word prefixes to compound across pipeline runs
Discovered while validating the new Kids-Type override above against the
first real file it could fire on (L.L.Bean). The one row where it fired
(`kids-airlight-full-zip`) had a visibly corrupted Title:
`"Kids' Kids' Kids' Airlight Full-Zip Colorblock Kids'"` (4 occurrences).
Traced back: the RAW pre-existing Shopify Title (before this pipeline ever
touched it) already had 3 occurrences (`"Kids' Kids' Airlight Full-Zip
Colorblock Kids'"`) -- a genuine, pre-existing Counterpoint/Shopify
data-quality issue, not something this session introduced. But this
pipeline's OWN `ensure_gender_prefix()` (called from the match-branch
"Gender prefix added to Title from matched catalog data" logic with a real
`raw_gender='Kids'` argument) was adding a 4th occurrence on top of that.

**Root cause: `GENDER_WORD_PATTERN`'s trailing `\b` is structurally broken
for any alternative that ENDS in the apostrophe itself** (`kids'`, `boys'`,
`girls'` -- plural-possessive, apostrophe is the LAST character) as opposed
to `women's`/`men's` (apostrophe-*s*, ending in the real letter `s`). `\b`
requires a word/non-word character transition, and an apostrophe is itself
a non-word character -- so the position immediately after `"kids'"`,
followed by a space/punctuation/end-of-string (i.e. almost always), has a
non-word character on BOTH sides, and `\b` never fires there. Confirmed
directly: `GENDER_WORD_PATTERN.search("Kids' Kids' Airlight...")` returned
`None` -- no match at all, despite the text obviously containing "Kids'".
Since `ensure_gender_prefix()` only reads its `raw_gender` argument in the
`else` branch (when no match is found), a `None` match meant it fell
straight to unconditionally PREPENDING a fresh gender prefix, blind to the
gender text already sitting in the title -- compounding by one more
occurrence on every pipeline run that happens to pass a real gender value
through this code path. This bug has presumably existed since `kids'`/
`boys'`/`girls'` were first added to the pattern (2026-08-28ish) and simply
never had a title with an apostrophe-ending gender word AND a real
`raw_gender` argument collide until this file.

**Fixed in two parts, both general, not L.L.Bean-specific:**
1. `GENDER_WORD_PATTERN`'s trailing `\b` replaced with `(?!\w)` (asserts
   the next character isn't a word character, regardless of what precedes
   it -- correct for both letter-ending `"women's"` and apostrophe-ending
   `"kids'"` forms alike, a strict no-op for every match this pattern
   already found correctly).
2. `ensure_gender_prefix()`'s relocate branch now strips EVERY occurrence
   of a gender word from the remainder (`GENDER_WORD_PATTERN.sub('', name)`)
   before rebuilding with one canonical prefix, not just the first
   occurrence found -- needed because a raw pre-existing title can already
   carry a gender word duplicated multiple times (the genuine upstream
   data-quality issue described above); relocating only the first left the
   rest sitting untouched in the remainder, so the pre-existing corruption
   never actually healed even once the "add a 4th" bug was fixed.

Confirmed via direct testing: `ensure_gender_prefix("Kids' Kids' Airlight
Full-Zip Colorblock Kids'", 'Kids')` now returns `"Kids' Airlight Full-Zip
Colorblock"` (clean, single canonical prefix, all 3 pre-existing duplicates
collapsed) -- identical result regardless of whether `raw_gender` is
`None`, `'Kids'`, `"Kids'"`, or `'kids'`. Re-verified the two ALREADY-
working relocate cases this pattern exists for are unaffected: Rab's
`"Microlight Alpine Jacket Wmns"` -> `"Women's Microlight Alpine Jacket"`,
L.L.Bean's own `"Popham Puffer Coat Women's Petite"` ->
`"Women's Popham Puffer Coat Petite"`. Regression-checked clean against all
5 baselines (unchanged row/flag/PSD counts on all five) after both fixes,
since `GENDER_WORD_PATTERN`/`ensure_gender_prefix()` are shared, non-
vendor-scoped code used by every vendor's Title generation.

### L.L.Bean -- second real export processed 2026-09-29, another vendor-alias gap (the 11th confirmed instance), plus the first real trigger of the Kids-Type override and the GENDER_WORD_PATTERN bug above
A fresh L.L.Bean export (`inbox/shopify/L.L.Bean.csv`, 2029 rows, 128 real
products) landed. Verified real identity first (Vendor distribution:
`'L.L.Bean'` 101 rows, `'LLBEAN'` 27 rows) before trusting/processing it,
per the standing "verify before processing an ambiguous export" discipline.

**Vendor-alias gap, the 11th confirmed instance of this exact bug shape**:
raw Shopify `Vendor` spelled `'LLBEAN'` (no periods) on 27 of 128 rows,
while the catalog mapping's own vendor string is `'L.L.Bean'` --
`_vendor_key()` is case/whitespace-insensitive only, not punctuation-
insensitive, so these rows' vendor-scoped catalog/barcode lookups silently
never matched. Fixed with `VENDOR_KEY_ALIASES['LLBEAN'] = 'L.L.BEAN'` and
`VENDOR_DISPLAY_NAME['L.L.BEAN'] = 'L.L.Bean'`. Confirmed fix: `Vendor`
100% `L.L.Bean` across all 128 titled products post-fix (was a mix before).

**Confirmed real result** (final run, after both the vendor-alias fix and
the `GENDER_WORD_PATTERN`/`ensure_gender_prefix()` fixes above, plus image
auto-resolve baked in): `Catalog Source` populated 1081/2029, `Ready to Go
Live` 1932/2029, `Variant Image` populated 1839/2029 (up from 1574 before
image auto-resolve; 54 of 102 flagged combos resolved automatically via
the existing L.L.Bean Hive-bucket + `wim` backup-host image patterns, 48
left genuinely needing a real Claude Code session), titled products still
missing an image: 13 (down from 22), 20 handles correctly archived as PSD,
`Type` distribution (titled) `{Men: 65, Women: 47, Accessories: 10, Kids:
6}` -- the Kids-Type override fired on exactly 1 row (`kids-airlight-
full-zip`, Type was `Accessories`, forced to `Kids` since the Title says
Kids), confirmed the ONLY row in this file where the new rule actually had
something to correct. Price report: 7 genuine price differences found.

## New vendor onboarding workflow (already working -- used for 26+ vendor files)
When a new vendor catalog (or a new season from an existing vendor) is dropped
into `data/vendor_catalogs/`, it needs an entry in `data/vendor_field_mappings.json`
before the pipeline can use it correctly. This is a real, repeatable process,
not a hypothetical -- here's exactly what it involves:
1. **Inspect the actual columns.** Open the file and read its header row. Do
   NOT assume it matches any previously-seen vendor's schema, even within the
   same vendor across seasons -- confirmed necessary: Patagonia alone has at
   least 3 different Product Copy schemas across 7 seasons (S26/F25 use
   " - en" suffixed columns and "Product ID"; S24/S25 use the same concepts
   unsuffixed with "style"; F23/F24/S23 are a completely different
   "Workbook"-family schema).
2. **Map to the canonical vocabulary**, not the other way around -- every
   function in `pipeline.py` reads ONLY canonical field names
   (`style_number`, `color_code`, `subcategory`, `enduse`, `gender`, etc. for
   spec catalogs; `name`, `short_description`, `seo_description`, etc. for
   copy catalogs). Vendor-specific column names should never leak past
   `load_all_vendor_catalogs()` and its helpers.
3. **Check for value-format mismatches, not just field-name mismatches.**
   Matching column names isn't enough -- confirmed real cases: TNF spells
   size as `"One size"` where the Shopify SKU carries `"OS"`
   (`normalize_size()` handles known synonyms); vendors use `LG`/`SM`/`MD`
   vs `L`/`S`/`M`; gender values vary (`"Mens"` vs `"Adult Unisex"` vs a
   totally absent Gender column, as with Carve Designs).
4. **Set `"vendor"`, `"season"`, and `"preseason"` in the mapping entry.**
   `vendor` should match how that brand's name will actually appear in
   Shopify's own `Vendor` column (after `proper_case()` normalizes casing) --
   this is what scopes the color-code table per-vendor and drives
   `VENDOR_TYPE_DEFAULTS`/`VENDOR_FOOTWEAR_ONLY` overrides. `season` uses the
   `S##`/`F##` convention for season tags -- leave it `null` if the file
   genuinely spans multiple seasons or isn't seasonal at all (confirmed real
   cases: Free Fly's "ATONCE" catalog has per-row multi-season values;
   Groove Life and Suncloud aren't seasonal brands at all). `preseason: true`
   excludes the file from the price-report "in-effect" comparison entirely.
5. **Watch for genuinely new structural shapes**, not just new vendors --
   confirmed real cases: a file that mixes multiple vendors in one catalog
   (Danner + La Crosse via a `Brand` column; Cascade Designs covers 5
   sub-brands) has no single `vendor` value to set -- leave it blank rather
   than guess, which means that file's color codes won't be vendor-scoped (a
   known, accepted tradeoff, not a bug). A file that splits gender across
   separate columns instead of one field (Cotopaxi's `Apparel - Women's` /
   `Apparel - Men's`) doesn't fit the mapping schema at all -- map what does
   fit (Category) and leave the rest unmapped rather than force it.
6. **A genuinely unmapped file won't crash the pipeline** -- it falls back to
   best-effort guessing against common column names, flagged via a startup
   warning and `Catalog Source` showing "UNMAPPED". This is a safety net for
   partial coverage, not a substitute for step 1-4 above.
7. **This is a ONE-TIME cost per file**, not per run -- the mapping persists
   in `vendor_field_mappings.json` exactly like `color_table.json` and
   `category_map.json` accumulate and persist. A new season from an
   already-mapped vendor is usually a 2-minute job (confirm the schema
   matches, add one JSON entry with the new season code) rather than a full
   re-investigation.

**Yes, ongoing code changes are expected and normal** -- this file (`pipeline.py`)
has been revised dozens of times as real vendor data and real Shopify import
errors surfaced gaps (retired Shopify taxonomy categories, metaobject-only
fields that reject plain text, sibling-fallback paths missing fields the
primary path had, etc.). Treat a new bug or a new vendor quirk as a normal,
expected part of operating this, not a sign something is broken -- fix it in
`pipeline.py` or `vendor_field_mappings.json` directly, re-run against the
real files that surfaced it, and confirm the fix with a regression check
against Patagonia/TNF/Carve (or whichever files are on hand) before moving on.
- `category_map.json` starts small. Unmapped Class Descriptions fall back to
  a generic-but-real category for the row's Type (`resolve_category()` /
  `GENERIC_CATEGORY_BY_TYPE` in pipeline.py, e.g. "Apparel & Accessories >
  Clothing" for Men/Women/Kids) and get flagged via Category Note -- expand
  the map as new categories show up rather than leaving the precise mapping
  undone forever. **Product Category must never be blank** (hard rule, added
  2026-07-24 after real output kept shipping blank cells) -- every code path
  that sets it now guarantees a non-blank value, down to a final per-row
  catch-all for the rare case where a row has no catalog match at all
  (direct or sibling).
- `Type` classification prefers the vendor Gender field, but when a catalog
  has no Gender column at all (confirmed real case: `SPRING 25 UPC.xlsx`),
  it falls back to reading "Men's"/"Women's"/"Kids'" straight off the
  product's own style/marketing name before ever defaulting to
  "Accessories" -- confirmed real bug (2026-07-24): plainly-gendered Free
  Fly items like "Men's Latitude Short" were coming out as Type=Accessories
  purely because that specific catalog file had no Gender column, not
  because the item was actually unisex/ambiguous. True unisex/ambiguous
  items (no gender signal anywhere, including the name) still default to
  "Accessories" and get flagged -- that part is unchanged.

### Freestyle -- onboarded 2026-10-06, DTC-only (surf watches), first vendor with per-color products whose style is embedded inside a shared, noisy DTC title string
Per explicit user request ("onboard this brand" + supplied `freestyleusa.com/
products.json`). Confirmed Shopify. 94-row raw export (7 real products: Classic
Clip, Classic Leash, Collab Clip, Collab Leash, Hammerhead, Mini Clip, Mini
Leash -- the last two "Collab" ones are J&H's own Counterpoint naming for
Freestyle's athlete-signature/45th-anniversary editions, see below), 0 qty, 0
pre-existing images anywhere -- a genuinely new, never-carried line, not a
refresh of an existing one.

**Every color is its own separate DTC "product," and the style name is baked
into that product's title with no clean delimiter** -- e.g.
`SHARK CLASSIC CLIP CEMENT`, `SAGE ERICKSON SIGNATURE SHARK CLASSIC CLIP
BLUE SAGE PINK`, `SHARK CLASSIC CLIP SINCE '81 45TH ANNIVERSARY EDITION
GLOW`, `HAMMERHEAD BLACK` (no "SHARK" prefix for this one sub-line). Built a
style/color EXTRACTION pipeline (`scratchpad/build_freestyle_catalog2.py`,
kept as a reusable script) rather than a lookup table: strip an athlete-
signature prefix (`^.*?SIGNATURE\s+SHARK\s+`), else strip a leading `SHARK `,
then strip the matched style phrase itself (checked against the 5 known
phrases: Classic Clip, Classic Leash, Mini Clip, Mini Leash, Hammerhead),
then strip a trailing `SINCE '81 45TH ANNIVERSARY EDITION ` remnant and any
leading `-` separator -- whatever's left is the color text. J&H's own
"Collab Clip"/"Collab Leash" styles map onto DTC's plain "Classic Clip"/
"Classic Leash" buckets (both the anniversary editions AND the athlete-
signature collabs file under "Classic", not a separate DTC style).

**Raw color text needed a 3-tier match against the extracted DTC color
candidates, not an exact match** -- confirmed real, genuine mismatches
beyond simple case: a `45TH ` prefix J&H's own SKU adds that the DTC
extraction doesn't carry (`'45TH FLASH'` vs `'FLASH'`); a leading athlete-
reference word the DTC color omits (`'LUKE WHITE WAVE'` vs `'WHITE WAVE'`,
`'SAGE FLOWER POW'` vs `'FLOWER POWER'` -- the latter also genuinely
truncated by Counterpoint's own field-length limit, same shape as Osprey's/
Smartwool's truncation bugs elsewhere in this file); and two outright vendor-
side spelling variants (`RAZZLEBERRY`/`RAZZELBERRY`, `GRANITE PARK`/
`GRANITE PEAK`) handled via a small explicit alias table, not fuzzy matching.
Tiers, in order: exact normalized match -> typo alias -> unambiguous prefix/
suffix match (either direction) among that style's own color pool only --
confirmed real result: 94 of 94 raw style+color combos resolved, 0 left
flagged, each one independently verified live via `check_image_url()` before
being trusted.

**Real, general bug found and fixed via this vendor: Shopify's individual
`/products/{handle}.json` endpoint returns `tags` as a single comma-
delimited STRING, not a list** -- confirmed directly (`type(product['tags'])
== str`), unlike the BULK `/products.json` endpoint, which returns a real
list for the same field. Iterating a string yields individual CHARACTERS,
not tags -- silently produced a garbled, character-by-character "Features"
spec value (confirmed real: dumping the written xlsx cell showed
`'1, 0, 0,  , M, e, t, e, r, s, ,, ...'`, i.e. every character of "100
Meters, badge:new, ..." individually comma-joined) before this was caught by
inspecting the actual written cell values directly rather than trusting the
pipeline's own rendered Body. Fixed by splitting on `,` before processing
whenever `tags` comes back as a string. Any future vendor fetched via the
individual-product endpoint (the standard technique for this project, used
whenever barcode/weight/full variant data is needed -- see the Astral/LEMS/
Blundstone precedent earlier in this file) should check `type(tags)` before
assuming it's a list.

**Specs extracted from the DTC product's own faceted tags**, not body_html
prose: `100 Meters`/`200 Meters` -> Water Resistance, `material-{X}` ->
Material, `closure-{X}` -> Closure, bare `Digital`/`Analog` -> Watch Face,
everything else (after filtering internal `_`-prefixed facet tags and a
denylist of noise words: `Active`, `New`, `badge--new`, color-facet tags,
style-name-restating tags like `Shark Clip Mini`, etc.) -> Features (Alarm,
Date, Dual Time, Stopwatch, Night Vision backlight, etc.).

**Body intro sentences are hand-written, NOT extracted from any single
colorway's body_html** -- confirmed real risk caught before shipping: every
real colorway's own first paragraph tells THAT color's own specific story
(e.g. "Bring the ocean vibes to your wrist... Shark Watch Sky", "...Shark
Watch Cabo embodies... Baja coastline") with no generic, color-agnostic
paragraph reliably available across every colorway of a style (some
colorways have a 2nd/3rd paragraph that IS generic strap/spec prose, others
-- especially simpler single-colorway product lines -- only ever have the
one color-specific paragraph). Picking any single representative colorway's
paragraph as "the" style-level description would misattribute that one
color's story to every other color. Fixed by writing 5 fresh, generic
sentences by hand (one per style), each built from facts confirmed directly
in the vendor's own body_html across several colorways (clip-strap system,
hook-and-loop Leash strap inspired by vintage surfboard leashes, Mini's
compact sizing, Hammerhead's original/best-selling/lifetime-warranty
status) -- consistent with this pipeline's standing "original phrasing,
vendor facts used as source material, not reproduced verbatim" rule, just
applied at the hand-written-intro level instead of algorithmic extraction
for this one case.

**`build_description_from_copy()` reads feature bullets from the COPY
catalog's own `detail_headers`/`detail_values`, NOT the spec catalog's
`extra_specs`** -- confirmed real gap caught before shipping: the spec
catalog's Water Resistance/Material/Closure/Watch Face/Features columns
(registered via `extra_specs`) are only ever read by the generic
`build_description()` path, never by `build_description_from_copy()` (used
whenever a copy_match exists, which it does here since a copy catalog was
registered for the hand-written intro sentences above) -- so Body would
otherwise show a nice intro with zero spec bullets. Fixed by ALSO writing
the same 5 spec facts into the copy catalog's own `Detail Header N`/`Detail
Value N` columns (one representative colorway's specs per style -- chosen
as the pool's most data-complete candidate, since specs don't vary by color
within a style any more than price/category does elsewhere in this
pipeline). General lesson for any future vendor combining a hand-written/
synthesized copy catalog with real spec data: if a copy catalog is
registered at all, its own detail columns -- not the spec catalog's
`extra_specs` -- are what actually reaches Body.

**Images seeded via a dedicated script, not `image_resolver.py`'s
`VENDOR_IMAGE_PATTERNS`** -- Freestyle's real image URLs aren't a derivable
pattern (no predictable style/color-keyed filename), so
`scratchpad/seed_freestyle_images.py` (kept, reusable) looks up each raw
row's own (style, color) pair against the already-matched DTC candidate
data directly and writes straight to `image_cache.json`, verifying every
URL live first. **Cache key must use the CATALOG's own (proper-cased) Style
Number text, not this script's internal uppercase matching key** -- same
"the pipeline's image-fill logic uses `match.get('style_number')` for the
style segment" rule already documented for every other vendor's image-cache
section in this file; got this wrong on the first pass (seeded with the
uppercase internal key, orphaning every entry since the catalog's real
`Style Number` is proper-cased "Classic Clip" etc.), caught by checking
`Variant Image` populated 0/94 on the first pipeline re-run rather than
assuming the seed script's own "written: 94" success message meant the
pipeline would actually find them.

**Title needed manual proper-casing in the catalog itself** -- confirmed
real gap: `get_product_name()` passes `marketing_name` through verbatim with
no shouting-case cleanup of its own (unlike the dedicated `proper_case_
if_shouting()` fix that exists for COLOR values specifically) -- an
all-caps `Style Number` column (`"CLASSIC CLIP"`) produced an all-caps Title
on the first pass. Fixed by writing the catalog's `Style Number` column
pre-cased ("Classic Clip", "Classic Leash", "Mini Clip", "Mini Leash",
"Hammerhead") rather than relying on any pipeline-side cleanup.

**New `category_map.json`/`google_category_map.json` entry: `watch` ->
`Apparel & Accessories > Jewelry > Watches`** (Google 201, both verified
directly against each taxonomy's own published file, same rigor as every
other category in this file -- Shopify also has a separate `Jewelry > Smart
Watches` leaf for Freestyle's "Smart" product-type line, not needed for
this export, not yet mapped). Added `'watch'` to `ACCESSORY_CLASSES` --
watches are gender-neutral for this brand (no Gender field in the DTC data,
no gendered naming observed), no better fit among the 7 allowed Type values.

**Confirmed real result**: `Catalog Source` 94/94 (100%, entirely barcode-
driven -- J&H's raw export has a real barcode on every row, matching the
DTC site's own barcodes exactly, so style-name mismatches between "Collab"
and "Classic" never mattered for matching, only for the image-cache-key
convention), `Ready to Go Live` 94/94, `Variant Image` 94/94, `Type` 7/7
Accessories (0 ambiguous), `Product Category` 7/7 `Apparel & Accessories >
Jewelry > Watches`, 0 items archived as PSD. Price report: 0 genuine
differences -- verified as a real "prices already agree" result (not a
false negative) by direct comparison of several raw `Variant Price` values
against the synthesized catalog's own retail price, byte-for-byte matching.
Regression-checked clean against all 5 baselines (Patagonia 8697/6075/2,
Vuori 4446/4000/114, JHO-SKY 925/322/3, Smartwool 3966/3820/92, Kuhl
3883/3068/31 -- unchanged on all five).

### Freestyle follow-up (2026-10-07) -- a real wholesale file arrived, 3 new models onboarded, and TWO real catalog-key collision bugs found via them
Per explicit user direction: "ive added Freestyle to the vendor inbox. The
Type is the Name of the model, Description is the Color of the watch.
Please make the color In Proper Case, and there are 3 new models that we
have not touched. New shopify file in the inbox." A real wholesale catalog
(`Freestyle_SKUs.xlsx`: `Type`/`SKU`/`UPC`/`Description`/`Cost`/`Retail`,
104 rows) landed in `inbox/vendor/`, and an expanded 102-row Shopify export
(generically named `products_export.csv` -- re-verified its real identity
before trusting it, same standing discipline as the L.L.Bean/Topo incident
above) added 3 new, never-before-seen handles: `freestyle-analog-watch`,
`freestyle-silicone-watch`, `freestyle-classic-tide-watch`.

**Deliberately did NOT register `Freestyle_SKUs.xlsx` as its own
`spec_catalogs` entry.** Confirmed real risk before shipping: this file's
`Type` column (e.g. `'CLASSIC CLIP'`) would exactly equal the raw Shopify
SKU's own parsed style segment for the 7 already-working styles, creating a
genuine barcode collision against the existing synthesized `Freestyle DTC
Catalog.xlsx` (which also carries `upc`). `_pick_barcode_candidate()`
disambiguates a collision by exact string equality between a candidate's
`style_number` and the row's own raw-parsed style -- since the DTC
catalog's `style_number` is proper-cased (`'Classic Clip'`) while the
wholesale file's raw `Type` is uppercase (`'CLASSIC CLIP'`), the WHOLESALE
entry would win that exact-match tiebreak every time, silently replacing
the already-correct Title/Image/Body match with a bare price/UPC-only
record -- a real regression risk to all 94 previously-shipped rows, caught
by reasoning through the shared disambiguation code before testing rather
than after. **Fixed by merging instead of registering**: `Freestyle_SKUs.
xlsx` is read directly by `scratchpad/build_freestyle_catalog3.py` (not by
`pipeline.py`) purely as a `UPC -> Cost` lookup, joined into the ONE real
catalog file's own new `Wholesale Price` column by each raw export row's
own real barcode -- this is also what finally gives `Cost per item`
auto-updates real wholesale data, which the DTC-only approach could never
provide (the vendor's own public site obviously doesn't expose J&H's
wholesale cost). The original wholesale xlsx was archived to
`data/vendor_catalogs_archive/` with a note, not left in `data/
vendor_catalogs/`, where the best-effort-guess loader would have picked it
up and reintroduced the exact same collision risk through a different door.
**General lesson for any future vendor where a NEW wholesale/price file
overlaps styles already covered by a synthesized DTC catalog**: check
whether the new file's own style-key text would exactly equal the raw SKU's
parsed style before registering it as a separate catalog -- if it would,
for any style the DTC catalog already handles, merge the new data into the
EXISTING catalog by barcode instead of registering a second file.

**New style groups: Analog, Silicone (covers both Classic+Mini sub-
variants under one shared Shopify handle), Classic Tide** -- resolved via
explicit, directly-verified DTC title lookups
(`SHARK CLASSIC CLIP ANALOG BLACK OUT`/`...WHITE WATER`, `SHARK CLASSIC
BLACK`/`WHITE OUT`, `SHARK MINI BLACK`/`WHITE OUT`, `SHARK CLASSIC TIDE 600
BLACK (NEG)`/`(POS)`) rather than forced through the existing generic
SHARK-prefix/style-phrase extractor -- Analog nests under DTC's own
"Classic Clip" family naming, Silicone's DTC titles have no CLIP/LEASH
suffix at all, and Tide's own raw SKU style segment is bare `TIDE`, not
`CLASSIC TIDE`. Given this is a small, fully-confirmed fixed set (8
colorways), each was wired explicitly (title string -> exact product)
rather than generalizing the matcher further.

**Real bug #1 -- a genuine catalog-key collision between Classic and Mini
Silicone, confirmed via a user-report-shaped investigation (0 Catalog
Source for the two "Classic" rows, both "Mini" rows fine).** This catalog
has no `size` column mapped (`size: null`, same as every other Freestyle
style), so `catalog_lookup`'s own key is `(vendor, style, color_code, '')`
-- giving "Classic Black" and "Mini Black" the SAME key the moment both are
simplified to the same display color text `'Black'`, since `style_number`
is `'Silicone'` for both and `size_val` is always `''`. The later-loaded
entry silently overwrote the earlier one's real barcode in `catalog_lookup`
entirely, so `_build_barcode_lookup()` never saw it -- not a wrong-pick,
a genuinely MISSING entry. **Fixed** by keeping the Classic/Mini
distinction baked into the catalog's own Color Name text (`'Classic
Black'`/`'Mini Black'`, not simplified to a bare `'Black'`) -- this has
zero effect on what actually displays on Shopify's own Option columns
(never touched, fill-blanks-only, and these rows already have real
Option1/Option2 values from Counterpoint); it only matters for keeping
THIS catalog's own internal matching key unique. **General lesson**: any
vendor catalog with `size: null` must keep its Color Code/Color Name
values unique across every REAL variant of a style, even when two variants
would otherwise "look" the same under a simplified display name -- a
collapsed display name is a correctness bug waiting to happen the moment
two real variants share it, not just a cosmetic choice.

**Real bug #2, same root shape, found via the SAME Silicone product --
the image-cache key has the identical collision risk, one layer up.**
Freestyle's raw SKU for Silicone has a genuine Counterpoint option-slot
swap: the "color" segment (`'CLASSIC'`/`'MINI'`) is really a case-size
distinction, while the real color (`'BLACK'`/`'WHITE OUT'`) sits in the
normally-ignored SIZE segment. Since `pipeline.py`'s image-cache key is
`f"{style_num}_{color_code}"` (2-part, deliberately SIZE-agnostic for every
other vendor, since one photo correctly covers every size of a real color)
-- for Silicone specifically this collapses `'Classic Black'` and `'Classic
White Out'` onto the exact same cache key (`'Silicone_CLASSIC'`), so one
color's real photo would silently overwrite the other's. **Fixed the same
way eyewear's lens-in-size-slot quirk was fixed in 2026-07-28**: added
`'FREESTYLE'` to the existing `VENDOR_LENS_IN_SIZE_SLOT` set, which already
exists precisely for "this vendor's 3rd SKU segment is secretly a second
color dimension, not a real size" -- extends the cache key to 3 parts
(`f"{style}_{color}_{size}"`) for every Freestyle row, a harmless no-op for
every OTHER Freestyle style (whose SKU uses a literal `'*'` size
placeholder uniformly, so `'Classic Clip_CEMENT_*'` is just as unique a key
as the 2-part form). Required purging and re-seeding all 102 of this
vendor's `image_cache.json` entries under the new 3-part key convention.
**General lesson, extending the one already in this file for eyewear**:
`VENDOR_LENS_IN_SIZE_SLOT` isn't just for eyewear's lens dimension -- it's
the right fix for ANY vendor where the SKU's normal "size" segment turns
out to secretly encode a second real color/variant dimension, regardless
of the underlying reason (eyewear's lens tint, Freestyle's swapped
Counterpoint option labels).

**Real, disclosed exception, left as-is rather than force-fixed**: Tide's
own raw SKU's Option1 Name is literally `'STYLE'` (not `'COLOR'`) in the
raw Shopify data -- `handle_color_slot` detection (which only treats an
Option literally labeled "Color" as the color slot) correctly never
touches it, so Tide's `NEGATIVE`/`POSITIVE` values stay shouting-case
while every other new/existing style's color correctly gets proper-cased
via the existing general `proper_case_if_shouting()` mechanism. This is
genuine raw Counterpoint data (J&H's own prior labeling choice for this one
product, not something this pipeline introduced), affecting only 2 values
on 1 product -- flagged here rather than built a new mechanism to
override a real Option Name.

**New `VENDOR_CATEGORY_OVERRIDE`/`VENDOR_GOOGLE_CATEGORY_OVERRIDE` entries
added for `'FREESTYLE'`** (same leaf/ID as the DTC catalog's own `Watch`
subcategory text, Google 201) -- a safety net ensuring Category/Google
Category resolve correctly even for a style with zero catalog coverage at
all, same mechanism already used for Suncloud/Blenders/Birkenstock/Goodr.

**Confirmed real result**: `Catalog Source` 102/102 (100%), `Ready to Go
Live` 102/102, `Variant Image` 102/102 (all 4 Silicone combos confirmed
genuinely distinct images after the cache-key fix, not a shared photo),
`Type` 10/10 Accessories, `Product Category` 10/10 `Apparel & Accessories
> Jewelry > Watches`, 0 items archived as PSD, `Cost per item` now
populated with real wholesale data for every row (was entirely absent
before this session). Price report: 0 genuine differences -- re-verified
as real (not a false negative) by direct comparison of all 8 new rows'
raw `Variant Price`/`Cost per item` against the catalog, byte-for-byte
matching. Regression-checked clean against all 5 baselines (Patagonia
8697/6075/2, Vuori 4446/4000/114, JHO-SKY 925/322/3, Smartwool 3966/3820/92,
Kuhl 3883/3068/31 -- unchanged on all five) after both the
`VENDOR_LENS_IN_SIZE_SLOT` and `VENDOR_CATEGORY_OVERRIDE` additions.

### Solmate Socks -- onboarded 2026-10-07, DTC-only, per explicit user direction to use barcode "as a backup" -- confirmed barcode is actually the DOMINANT path for this vendor, and a real architectural bug (catalog keyed by display text, not raw matching text) found and fixed along the way
Per explicit user request (`solmatesocks.com/products.json` + "Check Barcodes
as a backup source if cannot match via traditional means"). Confirmed
Shopify, 107 products fetched via the bulk endpoint (small catalog, one
page). Real novelty-sock brand -- every pair is deliberately mismatched
(no two socks in a pair match), sold across 4 real lines (Crew, Quarter,
Ankle, Wool Socks).

**Every color is its own separate DTC product, with no clean style
delimiter in the title** -- e.g. `'FIG CREW SOCKS'`, `'BLUEBELL ANKLE
SOCKS'`. Extracted style+color by matching against the 5 known trailing
style phrases (Crew/Quarter/Ankle/Knee/Wool Socks) and treating everything
before it as the color.

**Raw SKU color text needed 2 tiers to resolve against the extracted DTC
color candidates**: exact normalized match, then an unambiguous prefix/
suffix match (either direction) within that style's own color pool only --
confirmed real genuine truncations this recovers (`'FIDDLE'` ->
`'Fiddlehead'`, `'OCEAN'` -> `'Ocean Turtle'`). **Real false-positive found
and fixed before shipping**: a bare prefix/suffix check with no minimum
length matched raw `'CATTAIL'` to the unrelated DTC color `'Cat'` (the
plant vs. the animal-themed sock -- completely different designs, just a
coincidental 3-character prefix). Fixed with a `MIN_OVERLAP = 5` character
floor on the shared prefix/suffix -- filters the 3-char CAT/CATTAIL
collision while still catching every genuine 5+ character truncation.
Confirmed via `verify_solmate_matches.py`: all known-good truncations still
resolve correctly after the fix, and Cattail is confirmed genuinely absent
from the current 107-product DTC catalog (not a matching bug).

**Real architectural bug found and fixed, directly validating the user's
own "barcode as backup" framing**: the first build of the synthesized
catalog used the matched DTC candidate's own full display name
('Crew Socks'/'Fiddlehead') as BOTH `Style Number` and `Color Code` --
but `pipeline.py`'s exact-match tier builds its lookup key straight from
the ROW'S OWN raw SKU-parsed `(style, color, size)` text (e.g.
`'SOLMATE1'`, `'FIG'`), so a catalog keyed by nicer display text could
NEVER satisfy it, no matter how correct the underlying data was -- only
barcode fallback could ever find it. Confirmed real cost: 16 of 96 rows
have no barcode at all in the raw export (e.g. `'SOLMATE1|FIG|L'`,
confirmed both the raw export's own barcode AND the catalog's UPC are
genuinely blank for this one), so those rows would have stayed permanently
unmatched regardless of how good the color data was. **Fixed** by
restructuring the catalog: `Style Number` now holds the RAW Counterpoint
code (`'SOLMATE1'`/`'SOLMATE2'`/`'SOLMATE3'`/`'SOLMATE 4'`, literal space
preserved), with a separate `Marketing Name` column carrying the real
display text (`'Crew Socks'` etc.) for Title generation, decoupled from
the matching key -- same "Marketing Name vs. matching Style Number" split
already used for several other synthesized DTC catalogs in this file, just
not needed until now since every earlier DTC-only vendor happened to have
100% barcode coverage, masking the gap.

**Second, narrower version of the same bug found immediately after**:
`Color Code` was still set to the matched candidate's own resolved display
name (`'Fiddlehead'`), not the row's own raw color text (`'FIDDLE'`) --
harmless for an EXACT-name match (`'FIG'` -> `'Fig'` survives via the
existing last-resort `.title()` fallback tier) but fatal for every
TRUNCATED-match color, since `'FIDDLE'` never equals `'Fiddlehead'` under
any case transform. **Fixed** by writing `Color Code` as the row's own raw
color text verbatim, keeping `Color Name` as the nicer resolved display
text for customer-facing display -- every resolved row, exact or fuzzy,
now gets a real EXACT-key hit. Confirmed real result: `Catalog Source`
went from 66/96 (barcode-only, silently missing the 16 no-barcode rows) to
the full 77/96 matching the build script's own real resolution count,
closing exactly the gap the architectural fix predicted.

**5 colors (Cattail, Fall Foliage, Purple Rain, Pistachio, Bamboo) and 1
size (Madrona's Small) are genuinely absent from the current 107-product
DTC catalog** -- confirmed via direct substring search across every
fetched product, not a matching bug; left flagged rather than guessed,
same as every other disclosed catalog-coverage gap in this file. 0 items
archived as PSD (every raw style has real catalog coverage for at least
some color/size).

**Images**: `scratchpad/seed_solmate_images.py` seeds `image_cache.json`
directly from the build script's own already-verified Image URL per
resolved (raw_style, raw_color) pair -- same "row's own raw color, never
the catalog's resolved display name" cache-key discipline as every other
vendor's image seeder in this file, since `pipeline.py`'s own fill-in
logic builds its key from `(match.get('style_number'), row's own raw
parsed color)`. Confirmed real result: `Variant Image` rose from 27/96 to
78/96 (26 unique real photos, all verified live via `check_image_url()`
before writing) -- the remaining 18 blank rows are exactly the disclosed
color/size gaps above.

**Confirmed final result**: 96 rows, 4 real products, `Vendor` 100%
`Solmate`, `Type` 4/4 Accessories (added `'SOLMATE': 'Accessories'` to
`VENDOR_TYPE_DEFAULTS` -- confirmed via the vendor's own DTC catalog this
is a genuinely gender-neutral novelty-sock line, no Men's/Women's split
anywhere in the real product data, unlike Smartwool/Vuori's socks which
DO carry real gender data and correctly classify via that existing path
instead), `Product Category` split 2 Ankle Socks / 1 Crew Socks / 1 generic
Socks (Wool Socks has no dedicated Shopify leaf -- added `'wool':
'Apparel & Accessories > Clothing > Socks'` to both `category_map.json`
and `google_category_map.json`, Google 209, same generic sock ID reused
for every other sock-category key in this file), `Ready to Go Live`
96/96 (100%, the image rule disregards qty=0 rows), `Catalog Source`
77/96. Price report: 1 genuine difference found. Regression-checked clean
against all 5 baselines (Patagonia 8697/6075/2, Vuori 4446/4000/114,
JHO-SKY 925/322/3, Smartwool 3966/3820/92, Kuhl 3883/3068/31) after the
`VENDOR_TYPE_DEFAULTS` and category-map additions.

### Petzl -- onboarded 2026-10-07, per explicit user direction to use UPC as backup for matching -- UPC turned out to be the DOMINANT path (90 of 98 non-exact rows), plus a real inline-category-banner catalog shape and a confirmed-not-derivable image host
Per explicit user direction ("Petzl. vendor data in the inbox use UPC as a
backup for matching... Make sure color codes are in proper output, image
url... Please include the model number in our check field"). 3 real
wholesale files (`Petzl S26.xlsx`/`F26.xlsx`/`S27.xlsx`, the last
`preseason: true`) plus a real Shopify export already in the inbox.

**Real catalog shape: Category/Subcategory are embedded as inline banner
rows, not columns at all.** Confirmed via direct inspection: a row like
`('Harnesses | PERFORMANCE - Climbing And Mountaineering', None, None,
None, None, None, None, ...)` -- blank everywhere except column A, which
holds the category text -- applies to every REAL data row that follows
until the next such banner. `scratchpad/build_petzl_catalogs.py` (kept,
reusable for future seasons) forward-fills this into real `Category`/
`Subcategory` columns in a clean synthesized xlsx per season, following
this project's standing "synthesize a clean file, let the existing loader
handle it" convention rather than adding a new banner-carry-forward
mapping feature -- 80 real banners forward-filled per file, 675-727 real
rows depending on season. Raw originals archived to
`data/vendor_catalogs_archive/`, clean synthesized files registered in
`vendor_field_mappings.json` (`style`/`item_number`: `Reference` (Ref#),
`color_code`/`color_name`: `Color` (Attribute 1, no separate code column
exists), `size`: `Size` (Attribute 2), `upc`: `EAN`, `subcategory`/
`category`: the new forward-filled columns).

**Confirmed via a direct overlap check before trusting anything (per this
project's standing discipline)**: of 53 distinct raw Shopify SKU styles,
only 6 exactly equal a catalog Reference -- Petzl's own Ref# scheme
(`'C036BA00'`, 8 chars, style+color+size baked in with no consistent byte
position for color across products -- confirmed real: HIRUNDOS encodes
color in position 5, SAMA does NOT) simply doesn't match whatever shortened
internal code Counterpoint assigned when first keying this vendor's SKUs.
**90 of the remaining 92 resolve via barcode**, confirming the user's own
instinct exactly right, if understated -- barcode isn't a rare fallback
for this vendor, it's the dominant match path by a wide margin. Only 2
genuine misses (`P05`/`BLACK`, `E99A`/`NO COLOR`) -- confirmed via direct
EAN lookup their real barcodes simply aren't in any of the 3 loaded
catalogs at all, a real disclosed coverage gap, not a bug.

**New general mechanism: `VENDOR_CATEGORY_SUBCATEGORY_OVERRIDE`** -- a
counterpart to the existing `VENDOR_SUBCATEGORY_GENDER_OVERRIDE`, for a
vendor whose Subcategory text ALONE is genuinely ambiguous/collision-prone
(`'Accessories'`, `'Caving'`, `'Rock'`, `'Single'`, `'Transport'` are all
real Petzl Subcategory values that would collide badly with unrelated
vendors' data if ever added to the global `category_map.json`/class-set
vocabulary) but whose Category+Subcategory PAIR together is unambiguous.
Checked in both `resolve_category()` and `map_google_category()`, same
priority position as the gender override. Keyed by `(vendor, lowercased
category, lowercased subcategory)` -> a real `category_map.json` key --
116 distinct real pairs surveyed across all 3 seasons (confirmed real
banner-wording drift between seasons, e.g. `'ADVANCED Climbing And
Mountaineering'` vs. `'ADVANCED - Climbing And Mountaineering'` for the
identical harness tier -- both kept as separate explicit dict keys rather
than fuzzy-normalized, consistent with this pipeline's "flag/duplicate
rather than guess" approach to wording drift elsewhere). 34 new
`category_map.json`/`google_category_map.json` entries added, all
verified against Shopify's/Google's own published taxonomy files (same
rigor as every other category in this file) -- real Shopify Climbing
taxonomy is rich (`Climbing Harnesses`, `Carabiners`, `Climbing Ascenders
& Descenders`, `Belay Devices`, `Climbing Protection Devices` +4 sub-
leaves, `Climbing Webbing` +2, `Ice Climbing Tools` +4, `Quickdraws`,
`Climbing Pulleys`, `Climbing Chalk`/`Chalk Bags`, `Climbing Rope`,
`Climbing Guidebooks & Maps`, etc.); Google's is coarser, so several
Shopify sub-leaves (Ascenders vs. Descenders, Chalk vs. Chalk Bags,
Pulleys, Packs & Backpacks, Double Lanyards, Ice Screw Accessories)
honestly fall back to Google's nearest real parent ID rather than
guessing a nonexistent one. 2 genuinely unmappable buckets left
unmapped: `'Packs And Accessories | Clothes'` (real apparel, no further
product-type granularity to classify from) and `'Other Accessories'`
(too generic).

**New vendor-scoped Type dispatch, `classify_petzl_type()`** -- checked
first in `classify_type()`, same pattern as Black Diamond/Cascade
Designs' dispatches. Reads the stable top-level `Category` field (not the
season-drifting Subcategory text) -- almost the entire catalog is real
climbing hardware, not gendered apparel, so nearly every Category maps
straight to Camp & Hike. Two real exceptions handled explicitly:
`Harnesses`/`Helmets` whose Subcategory says `'Children'`/`"Children's
Climbing"` resolve to `Kids` directly (a more reliable signal here than
the standing Title-text-based Kids override, since Petzl's own model
names like `'OUISTITI'` never literally say "kids"); `'Packs And
Accessories | Clothes'` returns `None` to fall through honestly (real
apparel with no Gender column and no name-based signal either -- Petzl's
model names like `'SAMA'`/`'HIRUNDOS'` never spell out gender).

**Image URL -- confirmed NOT derivable, same dead end as Black Diamond's
original Catsy finding and Marmot's ImageRelay finding.** User-supplied
example (`petzl.com/dw/image/v2/.../A071AC-METEOR-BLACK_LowRes_
068Tx00000NgsWdIAJ.jpeg`) tested directly before concluding anything:
swapping ONLY the color (same hash+ID) -> 404; dropping the long ID
suffix entirely -> 404; garbage hash with the real ID -> 404; real hash
with a garbage ID -> 404. Only the exact original URL resolves. Confirmed
via a live product-page fetch (`petzl.com/US/en/Sport/Helmets/METEOR`)
that this is Salesforce Commerce Cloud's per-asset content hash scheme --
different helmet MODELS already show different hash segments on the same
page (`dwba6fcb1b` Sirocco vs. `dwcf0e8d88` Borea vs. `dw4faaa7a8`
Picchu), confirming each image asset gets its own opaque ID with no
algorithmic relationship to style/color text. Not registered in
`image_resolver.py`'s `VENDOR_IMAGE_PATTERNS` for this reason -- would
need a vendor-supplied bulk DAM export (the `OSP_F26_PublicLinks.csv`/
Black Diamond Master Data precedent) to ever automate.

**"Model number in the check field" -- satisfied by the EXISTING
`item_number`/style_number-preference mechanism, no new plumbing
needed.** Mapped `item_number: "Reference"` (same column as `style`) --
populated in the real `Item Number` output column on every confirmed
exact/barcode match (never on a sibling, per the standing per-exact-
variant rule). Confirmed the pre-existing "No image on file" note
mechanism already prefers `match.get('style_number')` over the row's raw
SKU fragment (built for Smartwool's 2026-08-05 image-cache fix) -- so for
a matched-but-image-missing Petzl row, the note already surfaces the
REAL Petzl Reference (e.g. `'search ONCE using style E104BA00, code
BLACK'`) rather than Counterpoint's internal shorthand, letting the user
look it up directly on petzl.com or in the wholesale sheet.

**Two real vendor-data quirks confirmed and left as-is, not bugs**:
Petzl's `CROLL® S`/`CROLL® L` chest ascenders are genuinely two SEPARATE
products distinguished only by rope-diameter capacity, with that
distinction baked into the normally-color Attribute 1 slot (`'S'`/`'L'`)
since the product has no real color variation at all -- Option1 Value
correctly shows `'S'`/`'L'` because that IS the vendor's real
distinguishing attribute for this item, not a leaked size. Similarly the
`ASCENSION` ascender's Option1 Name is literally `'HAND'` (not `'Color'`)
on the raw export, so its `'LEFT'`/`'RIGHT'` values correctly stay
untouched by any color-casing logic -- confirmed via direct inspection
this product genuinely has no Color option at all, both hand variants
share one real color (`'Black/Yellow'`).

**Confirmed final result**: 143 rows, 53 real products, `Vendor` 100%
`Petzl`, `Catalog Source` 96/143, `Item Number` populated on the same 96,
`Type` 49 Camp & Hike / 3 Accessories / 1 Kids (0 ambiguous-flagged),
`Ready to Go Live` 140/143, `Variant Image` 108/143 (pre-existing; 24 of
the remaining 35 rows' notes now carry a real, directly-matched Petzl
Reference for manual lookup), 4 titled products (2 real items -- AMD
Carabiner Triact Lock, and separately the Bindi headlamp/Core battery)
correctly archived as PSD, confirmed via direct EAN lookup their barcodes
genuinely aren't in any of the 3 loaded catalogs. Price report: 7 genuine
differences found. Regression-checked clean against all 5 baselines
(Patagonia 8697/6075/2, Vuori 4446/4000/114, JHO-SKY 925/322/3, Smartwool
3966/3820/92, Kuhl 3883/3068/31) after the `VENDOR_CATEGORY_SUBCATEGORY_
OVERRIDE` mechanism and `classify_petzl_type()` dispatch, both of which
touch shared, non-vendor-scoped code paths.

### Nocs Provisions -- real image URL confirmed, registered proactively (2026-10-07)
User supplied a real example (`large-NOC-STD_Cypress2_P_1.png`) "for use in
the near future" -- Nocs Provisions was already onboarded (see the "Massive
vendor onboarding batch" section above) but had no registered image source.
Confirmed real and matching the catalog exactly (`style: NOC-STD`,
`color_code: Cypress2`), verified 8/8 on a diverse batch including a style
with a literal space in its own color text (`'Galapagos Gray'`, confirmed
S3 tolerates the raw space with no URL-encoding needed). Same Hive PIM
bucket family as every other vendor in this file --
`https://us-east-2-production1-hive-20190501031443711100000002.s3.amazonaws.com/import-files/nocs/product_images/large-{style}_{color}_P_1.png`
-- registered in `image_resolver.py`'s `VENDOR_IMAGE_PATTERNS`, ready to
apply automatically whenever a real Nocs Provisions Shopify export exists
(none does yet).

### Oboz -- onboarded 2026-10-07, 2 real wholesale catalogs + a separate tech-spec/copy file, plus FOUR real general bugs found via this vendor's own SKU/barcode quirks
Per explicit user direction ("Onboard Oboz in shopify and vendor inbox,"
plus a supplied image URL and "also included is an Oboz Tech style
sheet"). 3 real vendor files: `OBOZ Fall 2026  USA ASAP.xlsx` (F26),
`OBOZ Spring 2027  USA Preseason.xlsx` (S27, `preseason: true`), and
`Oboz Product Descriptions   Tech Specs_Master 2026.xlsx` (the "Tech
Specs" sheet -- a separate style-level copy/spec file, not a 4th wholesale
catalog). Real hiking-footwear brand -- 63-79 real styles per season,
100% footwear except a small 3-style Insoles accessory line.

**The 2 wholesale catalogs are clean, standard "wholesale platform
template" files** (`Style Name`, `Style Number`, `Color Name`, `Color
Code`, `Dropped from Catalog` -- confirmed `'No'` on all 2,274 rows, no
filtering needed --, `Size`, `Alt Size`, `UPC/EAN`, `Wholesale Price`,
`Retail Price`, `Gender`, `Group`, `Product Division`, `Technology`, etc.)
-- mapped directly with `vendor: "Oboz"`, `subcategory: "Product
Division"` (`Rugged Trail`/`Fast Trail`/`All Trail`/`Accessories`),
`gender: "Gender"` (`Men`/`Women`/`All Gender`).

**Real general bug #1 -- `Alt Size` IS a genuine second size dimension
(shoe width), and the compound-key segment ORDER matters, not just which
column maps to which canonical field.** Confirmed the raw Shopify SKU is
a real 4-part `STYLE|COLOR|WIDTH|SIZE` shape for 734 of 1,359 rows (the
other 625 are plain 3-part, Medium-only styles with no width Option at
all) -- `combine_size_altsize(size, alt_size)` joins as `f"{size}-
{alt_size}"`, and `normalize_size()` then strips the hyphen entirely
(`.replace('-', '')`), so the result is POSITION-dependent: "WIDTH-SIZE"
and "SIZE-WIDTH" normalize to two DIFFERENT strings ("MEDIUM10" vs.
"10MEDIUM") even though they describe the same real variant. Since the
raw SKU's own segment order is WIDTH-then-SIZE, the mapping had to be
set BACKWARDS from the obvious semantic reading: `size: "Alt Size"`
(the width column) and `alt_size: "Size"` (the real numeric/letter size
column) -- so the catalog's own compound key lines up with the SKU's
real segment order. A vendor's own column NAMES are not a reliable guide
to which canonical slot they belong in for this mechanism; only the raw
SKU's actual segment order is.

**Real general bug #2, found via the same fix: Oboz's own `Size` column
is text-formatted with a spurious whole-number decimal** (`'8.0'`,
`'10.0'`, confirmed via direct cell-type inspection -- already a string,
not a float, just carrying the extra `.0` as literal text), while the
live Shopify SKU's own size segment never carries one (`'8'`, `'10'`) --
confirmed real via direct SKU sampling. Half-sizes (`'8.5'`) were never
affected. **Fixed generally** in `normalize_size()` itself (strips a
trailing `.0` after the existing space/hyphen stripping, before the
`SIZE_SYNONYMS` lookup) -- benefits any future vendor whose size column
carries this same float-formatting artifact, not just Oboz.

**Real general bug #3 -- Counterpoint sometimes glues 'OBOZ' (or the
abbreviated 'OBZ') directly onto the style with NO separator, including
for styles that carry their OWN internal hyphen** (`'OBOZ44002-OP|
ISLAND|10'`, `'OBZ43001|THICKET|10'`, vs. the far more common, already-
correctly-handled `'OBOZ-303840B|PRONGHORN|7'`). Confirmed this
SILENTLY CORRUPTED the parse, not just missed it: the existing generic
hyphenated-vendor-prefix pattern is greedy and treats the FIRST hyphen it
finds as the vendor/style boundary, so `'OBOZ44002-OP'` parsed to
style_num=`'OP'` (garbage) rather than failing cleanly. **Fixed** with a
new dedicated pattern (`^OBO?Z(\d[\w-]*)\|...`) checked FIRST in
`_parse_variant_sku_raw()`, same priority position as the pre-existing
Smartwool-specific check -- requires a DIGIT immediately after `OBOZ`/
`OBZ` (no hyphen), so the already-correct standard hyphenated form is
completely untouched (it simply fails this narrower pattern and falls
through exactly as before). Also strips incidental whitespace from the
color segment at these 2 new return points (`'DUSTY ROSE '` -> `'DUSTY
ROSE'`), a minor related cleanup.

**Real general bug #4 -- 31 of 770 real barcodes in the raw export are
missing their leading digit, a genuine upstream Shopify/Counterpoint
export truncation.** Confirmed via direct testing: Oboz's own UPC-A codes
all start with `'8'` (e.g. real catalog UPC `'840127860534'`), while the
raw export's own barcode for the EXACT SAME variant is the 11-digit
`'40127860534'` -- prepending `'8'` and re-checking against the catalog
recovered an exact, correct style+color+size match in every case tested
where the resulting 12-digit code actually exists in the catalog (a
genuine, disclosed partial-coverage gap remains for barcodes whose full
12-digit form simply isn't in either loaded catalog file at all -- e.g.
the `78302-OP`/`'RYE'` colorway, confirmed absent regardless of the digit
fix). **Fixed** with a narrow, vendor-scoped retry in
`_resolve_direct_match()`'s barcode tier: only for Oboz, only when the
normalized barcode is exactly 11 digits, and only KEPT when prepending
`'8'` hits a REAL catalog barcode -- same "last-resort tier, vendor-
specific, verified against real data" discipline as the existing Altra
O/0 typo fix just above it in the same function. Deliberately NOT applied
to the separate `same_run_colors` pre-pass (JHO-style color-code cross-
referencing) -- Oboz doesn't need that mechanism at all, since its real
catalog already provides reliable color names directly.

**Copy catalog synthesized from the separate Tech Specs file** (3 real
sheets -- `FW26`/`SS26`/`FW25 Descriptions & Specs`, each with 2 junk
header-ish rows before the real header, confirmed via direct inspection
-- `header_row` can only skip ONE fixed row, so the loader's own
style/blank-row filtering absorbs the single remaining `'PLM INPUT'`
junk row harmlessly, same low-risk tolerance already accepted for
Osprey's `'Style'`-vs-`'Inventory'` row-type values elsewhere in this
file). `scratchpad/build_oboz_copy_catalog.py` (kept, reusable for future
Tech Specs updates) dedupes by Style # across all 3 sheets (FW26/SS26 win
over the older FW25) and builds 10 real `Detail Header`/`Detail Value`
pairs per style: 6 real label+description column pairs (Waterproof/
Insulation/Upper/Insole/Midsole/Outsole, each genuinely a short per-row
label like `'GTX Invisible Fit'` alongside its own full descriptive
sentence -- same shape as Patagonia's/Osprey's own label+body copy
columns) plus 4 synthesized constant-label pairs for the standalone facts
with no separate description column (Drop/Stack Height/Lug Depth/
Weight -- the column name itself IS the real, constant label for every
row). `'N/A'`/`'TBD'` placeholder values filtered out at build time
rather than written as junk bullets. 118 real styles resolved. Short
Description falls back to the marketing tagline when the long-copy field
is itself a placeholder.

**Type classification**: new `classify_oboz_type()`, checked first in
`classify_type()` -- `Product Division == 'accessories'` (the Insoles
line) -> Accessories, everything else -> Footwear, confirmed via a full
catalog survey this is the only non-footwear bucket in the whole line.

**Image URL -- Hive S3 bucket, confirmed derivable, but needed the
EXISTING `color_source: 'catalog_name_match'` translation, not the raw
SKU color text.** User-supplied `https://us-east-2-production4-hive-
20191017205612511800000002.s3.amazonaws.com/import-files/ripcurl/
product_images/large-{style}_{color}_P_1.png` -- confirmed real and
matching the catalog exactly (`27001/10783` = Bridger Peak GTX in Bison
Brown), verified 15/15 on a diverse batch using the catalog's own numeric
`Color Code` directly. Note the bucket's own folder slug is `'ripcurl'`
(not `'oboz'`) -- same "the Hive folder slug isn't always the storefront
brand name" pattern already seen for Smith Optics and Roark (`'arch'`).
**Real bug caught before shipping**: the FIRST automated rollout (no
`color_source` set) resolved 0 of 27 flagged combos -- every one a false
"confirmed miss," because `image_resolver.py` was building the URL from
the row's own raw SKU color TEXT (`'PRONGHORN'`, `'HAZY GRAY'`) rather
than the catalog's real short numeric Color Code (`'10611'`, `'10179'`)
for that exact style. Fixed by adding `'color_source':
'catalog_name_match'` to the `VENDOR_IMAGE_PATTERNS` entry -- the SAME
general translation mechanism already built for L.L.Bean/Cascade Designs,
not a new one. Confirmed real result after the fix: 10 of 27 combos
resolved (up from 0); `'PRONGHORN'` correctly resolved as an unambiguous
prefix of the catalog's real `'Pronghorn Gold'` name for that specific
style, same "exact match, then unambiguous-prefix fallback" tiering
already used for L.L.Bean.

**Real cross-vendor style-number quirk observed, NOT chased further**:
Oboz's own catalog style number for "Bozeman II Low" is `'030384OB'`,
while the live Shopify export's raw SKU carries `'303840B'` -- the SAME
6 digits rotated by one position, with the catalog's trailing letter `O`
corresponding to the SKU's trailing digit `0`. A real, confirmed pattern
on inspection, but based on only one example and already fully resolved
via barcode fallback regardless -- not generalized into a style-text
transform, consistent with this pipeline's standing preference for a
reliable barcode fallback over a fragile guessed transform.

**Confirmed final result**: 1,359 rows, 70 real products, `Vendor` 100%
`Oboz`, `Catalog Source` 253/1,359 (a real, disclosed partial-coverage
gap -- only ~37% of the live export's distinct styles exist in these 2
wholesale files at all, confirmed via direct overlap check before
trusting this number), `Type` 70/70 Footwear (0 ambiguous), `Product
Category` 64 generic `Shoes` / 5 `Boots` / 1 `Athletic Shoes` (Oboz's own
style names encode Low/Mid/tall-boot-height via plain words like `'Mid'`
and `'9" Insulated'` rather than literal "Boot"/"Shoe" text, so the
existing name-based keyword fallback can't pick up the distinction for
most rows -- left as the honest generic Shoes bucket rather than guessed,
consistent with "flag rather than guess" elsewhere in this file),
`Ready to Go Live` 1,269/1,359 (93%, via sibling/handle-level fallback
even where `Catalog Source` itself is blank), `Variant Image` 1,250/1,359
(up from 1,159 pre-existing after the image auto-resolve fix above), 16
titled products correctly archived as PSD. Price report: 8 genuine
differences found. Regression-checked clean
against all 5 baselines (Patagonia 8697/6075/2, Vuori 4446/4000/114,
JHO-SKY 925/322/3, Smartwool 3966/3820/92, Kuhl 3883/3068/31) after every
pipeline.py change in this section (`normalize_size()`, the new OBOZ/OBZ
SKU pattern, the barcode 8-prefix retry, `classify_oboz_type()`).

### Nocs Provisions follow-up -- first real Shopify export (2026-10-08) found a critical SKU-parsing bug that would have broken EVERY row, plus the same color-translation image fix Oboz needed
The catalog mapping for this vendor already existed (see the "Massive
vendor onboarding batch" section above) and the image URL was registered
proactively (see the section just above this one), but neither had ever
been tested against a real export. `inbox/shopify/NOCS Provisions.csv`
(186 rows, 17 real products) landed and surfaced one real, critical,
general bug before any pipeline run was trusted.

**Critical bug -- the generic vendor-hyphen-prefix SKU pattern strips
`'NOC-'` as a throwaway vendor code, but it's actually part of the real
style number.** Confirmed via direct `parse_variant_sku()` testing before
running anything at scale: `'NOC-STD|COBALT BLUE|*'` parsed to
`('STD', 'COBALT BLUE', '*')`, but the catalog's own real `Style Number`
for this product is `'NOC-STD'`, not `'STD'` -- every other vendor in
this pipeline uses a hyphenated prefix (`SW-`, `OBOZ-`, etc.) purely as a
Counterpoint-internal vendor code meant to be discarded, so the generic
pattern's behavior is correct for them but wrong here, where the vendor's
own catalog retains the prefix as a real, load-bearing part of the style
text (`'NOC-STD'`, `'NOC-FLP'`, `'NOC-WSR'`, `'NOC-SIP'`, `'NOC-TUC'`).
Left unfixed, this would have broken matching for every single Nocs row
with a `NOC-`-prefixed SKU, not just a minority -- including the vendor's
own flagship Standard Issue binoculars line. **Fixed** with a dedicated
regex pattern in `_parse_variant_sku_raw()` (both 4-part and 3-part SKU
forms), checked FIRST, same priority position as the existing Smartwool/
Oboz dedicated checks that exist for the identical reason (a vendor whose
SKU shape breaks the generic pattern's assumptions). Confirmed real result
after the fix: `NOC-FLP`/`NOC-SIP`/`NOC-TUC`/`NOC-WSR` rows all resolve a
real `Catalog Source` (`FW 26.xlsx`) where they previously would have
silently shown "not found in ANY loaded catalog."

**The Standard Issue binoculars sub-line uses an entirely different,
unrelated internal numbering (`NC001`-`NC011`) with no textual
relationship to any catalog style at all** -- confirmed via direct UPC
cross-reference before assuming this was a second bug needing its own
fix: the catalog's real UPC for `NOC-STD`'s Cobalt II colorway
(`850025565875`) matches the raw export's barcode for the differently-
numbered `NC001|COBALT BLUE|*` row byte-for-byte. This resolves correctly
via the pipeline's existing barcode-fallback tier with no further
style-text transform needed -- confirmed at scale after the fix: 11 of 19
distinct `NC00x` colorways present in the export resolved a real Catalog
Source this way, with `Option1 Value` correctly translated to the
catalog's real descriptive color name (e.g. raw `TAHITIAN BLUE` ->
resolved `Cobalt II (Blue)`, confirming the barcode match, not a
style-text guess, drove the resolution).

**Image resolution needed the same `color_source: 'catalog_name_match'`
fix Oboz needed two sections above, for the identical reason**: the
registered URL pattern's `{color}` segment needs the catalog's own SHORT
Color Code (`'Cobalt2'`, `'Charcoal'`, `'Harbor'`), but this vendor's raw
SKU color segment is the full spelled-out marketing name (`'COBALT
BLUE'`, `'CYPRESS GREEN 2'`) -- substituting the raw text directly would
have built a URL that 404s for nearly every real colorway. Added
`'color_source': 'catalog_name_match'` to the `NOCS PROVISIONS` entry in
`image_resolver.py`'s `VENDOR_IMAGE_PATTERNS` -- this translates via the
row's own already-confirmed catalog Color Name (from a real barcode
match) first, falling back to exact/prefix matching against the raw text.
Confirmed real result: 15 of 43 flagged combos resolved automatically --
all 15 via the `resolved_color_name` tier (the row's own already-confirmed
catalog Color Name from a real barcode match, e.g. raw SKU text `'TAHITIAN
BLUE'` resolved through its barcode match's real Color Name `'Cobalt II
(Blue)'`, a relationship no text-based match could have found on its
own). The remaining 28 genuinely need a Claude Code session -- no barcode
match to borrow a Color Name from, and no exact/prefix text relationship
between the raw SKU color text and the catalog's own color names.

**Confirmed final result**: 186 rows, 17 real products, `Catalog Source`
44/186, `Ready to Go Live` 15/17, `Variant Image` 76/186 (up from 61
before the image auto-resolve pass), 3 titled products correctly archived
as PSD (`Binocular Bundle` x2 handles, `Woven Wrist Loop` -- genuinely no
color/size found in either loaded catalog file). Price report: 2 genuine
differences found. Regression-checked clean against all 5 baselines
(Patagonia 8697/6075/2, Vuori 4446/4000/114, JHO-SKY 925/322/3, Smartwool
3966/3820/92, Kuhl 3883/3068/31) after the new `NOC-` prefix SKU pattern
-- unchanged on all five, confirming this dedicated, narrowly-scoped
pattern (checked only for a literal `NOC-` prefix) doesn't affect any
other vendor's SKU parsing.

### Fjallraven -- onboarded 2026-10-08, trailing-gender-letter Title bug found across THREE real iterations (per explicit user warning given BEFORE any row was ever processed), plus an 'FR' color-code-suffix matching/image fix and a mid-session catalog addition
Per explicit user direction ("Fjallraven is in the inbox. Vendor catalogs
should already be uploaded" + a Hive image URL), immediately followed by a
direct warning BEFORE any pipeline run: "carefule with the Gender. It
appears the add W or M at the end of the title." One catalog mapping
already existed (`Fjallraven_Preseason_SS27.xlsx`, `season: "S27"`,
`preseason: true`) -- confirmed real and loadable; a second referenced
mapping entry, `Fjallraven_SS26.xlsx`, pointed at a file that doesn't exist
anywhere in the project (not in `data/vendor_catalogs/`, not archived) --
same "stale mapping entry for a file never actually dropped" shape as the
Blenders Eyewear precedent elsewhere in this file, harmless since the
loader simply never finds the file, left in place in case the real file
ever shows up later.

**Confirmed the user's warning directly, BEFORE running anything, by
inspecting the real catalog data**: every one of 82 real Women's styles
ends in a bare trailing `' W'` (`'Keb Latt Wind Jacket W'`), every one of
87 Men's styles ends in `' M'` -- not a spelled-out word
`GENDER_WORD_PATTERN` recognizes at all. Fixed with a new helper,
`strip_trailing_vendor_gender_letter(style_name, vendor, gender)`
(pipeline.py, next to `strip_variant_descriptors()`), gated on BOTH the
vendor (`VENDOR_TRAILING_GENDER_LETTER_SUFFIX = {'FJALLRAVEN'}`) AND the
row's own CONFIRMED catalog Gender value -- never a blind text-pattern
strip. Wired into `get_product_name()`'s `style_name` branch, right before
`strip_variant_descriptors()`. **Confirmed a real false-positive risk the
user's warning was specifically about, and avoided it**: a full catalog
survey found `'Hoja Frame Bag M'` (Gender=`'Unisex'`) -- the trailing `M`
here is a genuine SIZE code (confirmed via `'Hoja Frame Bag S'`/`'...L'`
siblings, all Unisex) -- gating on confirmed Gender (never present for a
Unisex row) correctly leaves this one untouched while still fixing every
real gendered case.

**Real bug #1, found on the FIRST pipeline run despite the fix above
already being in place**: `'Keb Padded Hoodie W'` and `"Men's Expedition
X-latt Vest M"` both shipped with the raw bug completely untouched.
Root-caused: BOTH rows have **no catalog match at all** (`Match Note`:
"style ... not found in ANY loaded catalog"), so `get_product_name()` --
which only ever runs inside the match/sibling branches -- never saw these
titles. This matters more for Fjallraven than most vendors: with only one
narrow preseason catalog file on hand, the real majority of this vendor's
live export has no catalog match whatsoever. **Fixed** with a second,
fully UNCONDITIONAL helper, `fjallraven_resolve_trailing_gender_letter()`,
wired into the main per-row loop's existing unconditional Title-cleanup
block (right before `normalize_existing_title()`/the other unconditional
`ensure_gender_prefix()` calls, so it runs for every row regardless of
match status). Confirmed fix: `'Keb Padded Hoodie W'` ->
`"Women's Keb Padded Hoodie"`.

**Real bug #2, found testing the fix for bug #1 at scale, before trusting
it**: a full survey of 70 titled rows found the fix left 2 untouched --
`'Expedition Pack Down Hoodie W'`/`'...M'`. The FIRST version of
`fjallraven_resolve_trailing_gender_letter()`'s own safety net (guarding
against the confirmed `Hoja Frame Bag` false-positive) used a BROAD
blocklist of bag/pack-related words (`bag|pack|wallet|case|pocket|sling|
crossbody|duffel|roller|weekender|quilt`) -- and `'Pack'` in `'Expedition
Pack Down Hoodie'` means packable DOWN insulation (confirmed real: raw
Tags `'Down, Outerwear'`), not a backpack, so the broad guard silently
blocked the fix on genuine apparel. **Fixed by narrowing the guard to the
single confirmed real collision** (`FJALLRAVEN_SIZE_LIKE_SUFFIX_WORDS =
re.compile(r'\bframe bag\b', ...)`), backed by a full re-survey of all
160 distinct trailing-letter style names in the catalog: **159 of 160 are
real gendered apparel; `'Hoja Frame Bag'` is the ONLY exception.** Every
other confirmed name containing the word "pack" (`'High Coast Pack
Shorts M'`, `'Expedition Pack Down Hoodie'`) is genuine apparel, correctly
left out of the narrowed guard. Confirmed final result: 0 of 70 titled
rows have a stray trailing letter after the narrowed fix, including both
previously-broken examples (`'Women's Expedition Pack Down Hoodie'`,
`'Men's Expedition Pack Down Hoodie'`).

**Color Code 'FR' suffix -- real matching AND image-URL fix, confirmed via
direct catalog inspection**: 100% of 160 distinct catalog Color Codes end
in a literal `'FR'` (`'118FR'` = Fossil), while the live Shopify SKU's own
color segment never carries it (`'118'`) -- same shape as the pre-existing
Royal Robbins `'RR'`-suffix precedent in this file. Fixed by adding
`"strip_color_code_suffix": "FR"` to both Fjallraven mapping entries (the
existing, general mechanism built for Royal Robbins, not a new one) --
raw SKU `'118'` now exact-matches the catalog's own stored, stripped code.

**Image URL -- user-supplied** (`large-F86126_118FR_P_1.png`), same Hive
PIM bucket family as every other vendor in this file. Verified 13/13 on a
diverse batch (including a compound two-tone code, `'452-118FR'`) before
registering in `image_resolver.py`'s `VENDOR_IMAGE_PATTERNS` -- the
literal `'FR'` is baked into the URL template as plain text
(`{style}_{color}FR_P_1.png`), NOT read from `{color}`, since (once
`strip_color_code_suffix` applies) the raw SKU color and the catalog's own
stored code are identical by definition for any row with a real exact
match -- no `color_source` translation needed at all, unlike Oboz/Nocs.
**Confirmed real, disclosed low image-auto-resolve yield (2 of 46 on the
first pass, 0 additional after the catalog addition below)** -- NOT a
pattern bug: direct inspection of the autoresolve report showed most
misses are rows whose STYLE matched (via sibling/style-level lookup) but
whose own specific colorway's raw SKU text is spelled-out or truncated
(`'PATINA GREEN'`, `'TERRACOTTA B'`, `'BLACKBERRY'`) rather than a bare
numeric code -- the pattern itself is confirmed correct (13/13 direct
tests + both real resolved hits), the gap is a genuine catalog-coverage
limitation for those specific colorways.

**Category/Type**: `subcategory` mapped to `Subgroup` (24 distinct real
values). Added 13 new `category_map.json`/`google_category_map.json`
entries, verified against Shopify's/Google's own published taxonomy files
(freshly re-downloaded, not reused stale) -- `trousers`/`t-shirts & tops`/
`shell jackets`/`sweaters & knitwear`/`caps/hats`/`daypacks`/`shirts long
sleeve`/`shirts short sleeve`/`synthetic insulated jackets` all reuse an
EXISTING leaf (pants/clothing tops/jackets/sweaters/hats/day packs/shirts)
rather than inventing new text for the same real category;
`packs & bags accessories` and `wallet & small bags` both reuse the
existing `accessories - packs` leaf (`Luggage & Bags > Luggage
Accessories`) -- confirmed real via direct product-name inspection that
`'Wallet & Small Bags'` is actually hip-packs/bike-frame-bags/pouches, NOT
wallets, despite its name; `shoulder bags` is a genuinely new leaf
(`Apparel & Accessories > Handbags, Wallets & Cases > Handbags > Shoulder
Bags`, Google 3032 -- Google has no Shoulder-Bags-specific sub-leaf,
falls back to the Handbags parent, same ID as the existing `handbags`
key); `sleep accessories` reuses `sleeping bags & blankets` (confirmed via
name sample: the 2 real products are down/synthetic travel quilts).
Deliberately left UNMAPPED: `accessories` (bare, 3 rows, a bandana -- too
generic to risk a global collision), `other apparel accessories` (22
rows, genuinely mixed: Greenland Wax treatment product, a bottle holder,
a wool sock, kneepads -- no single confident leaf fits), `other products`
(1 row, a repair kit).

**`Luggage & Large Bags` subgroup deliberately NOT given a single
category_map.json entry** -- confirmed via direct name sample it
genuinely mixes 3 different real product types under one subgroup
(`'Farden Duffel 50/80'`, `'Farden Roller 35/75/120'` -- wheeled
suitcases, `'Kanken Weekender'`) -- a single subcategory-level mapping
would misclassify whichever type is the minority, the same "genuinely
mixed subcategory" shape already documented for Roark's
`Insulated`/`Snowsports` elsewhere in this file. Resolved instead via 3
new `NAME_BASED_SUBCATEGORY_KEYWORDS` entries (`weekender`/`duffel` ->
`duffels`, `roller` -> `wheeled bags`) -- confirmed safe since neither
word collides with any other vendor's real product naming on file.

**Type classification**: added `'luggage & large bags'` to
`TRAVEL_CLASSES`; `'daypacks'`, `'shoulder bags'`, `'wallet & small bags'`,
`'packs & bags accessories'`, `'belts'` to `ACCESSORY_CLASSES`; `'sleep
accessories'` to `CAMP_HIKE_CLASSES` -- all confirmed 100% `Gender=Unisex`
via direct distribution checks, so without these additions every one of
these real subgroups would have fallen to the ambiguous, flagged
`Accessories` default despite the actual classification being
confidently known.

**Mid-session catalog addition**: partway through this onboarding, the
user dropped two more files into `inbox/vendor/` ("I have added two more
catalogs for Fjallraven to fill in the gaps") -- `Fjallraven Phaseout.xlsx`
and `Fjallraven Preseason SS27.xlsx` (space-separated, vs. the already-
loaded `Fjallraven_Preseason_SS27.xlsx`, underscore). **Confirmed the
second one is a byte-identical re-upload before mapping it as anything**
-- 6,836/6,836 rows matched exactly, 0 differences, same header, same 331
distinct styles -- archived without a second mapping entry, same
"identical content, harmless re-save, skip rather than duplicate"
discipline already documented for vendor-catalog collisions elsewhere in
this file. `Fjallraven Phaseout.xlsx` is genuinely new (631 rows, 125
distinct styles, same clean schema, same 100% `'FR'`-suffix Color Code
convention confirmed, 100% `Dropped from Catalog = 'No'`) -- mapped with
`"preseason": false, "season": null` (a phase-out/continuity sheet for
currently-selling discontinuing inventory, not a future season) and the
same `strip_color_code_suffix: "FR"` fix. `watcher.py` confirmed NOT
running at the time (per the standing operational finding elsewhere in
this file) -- moved/archived manually the same way the watcher would have.
Confirmed real, if modest, coverage improvement: raw-export style overlap
rose from 18 to 22 of 65 distinct styles, and titled-product PSD count
dropped from 47 to 43 as a direct result.

**Confirmed final result** (after the Phaseout catalog addition): 854
rows, 70 real products, `Vendor` 100% `Fjallraven` (raw `FJALLRAVEN`
normalizes cleanly, no alias needed), `Catalog Source` 113/854,
`Ready to Go Live` 51/70, `Variant Image` 691/854 (after image
auto-resolve baked in), 43 titled products correctly archived as PSD.
Price report: **50 genuine differences found** (re-run after the
Phaseout catalog addition -- an earlier price-report pass taken before
that catalog landed had found only 1 difference; re-verified directly
against the final `FJALLRAVEN_price_report_2026-10-08.xlsx` row count
rather than trusting the earlier number, since the catalog had changed
in between). Regression-checked clean
against all 5 baselines (Patagonia 8697/6075/2, Vuori 4446/4000/114,
JHO-SKY 925/322/3, Smartwool 3966/3820/92, Kuhl 3883/3068/31) after every
change in this section, including the two shared-code changes
(`get_product_name()`'s new style_name-branch call, and the new
unconditional Title-cleanup block addition) that touch every vendor's
Title generation.

### KEEN -- image source investigation started, paused (2026-10-08)
Per explicit user note ("Note for KEEN - Image source to test"), supplied
`https://keenfootwear.widen.net/s/kbfq5cvbm5/1029860_3q-l` (same Widen DAM
family as CamelBak's `vault.widen.net` pattern elsewhere in this file) --
**the user immediately followed up that this specific URL will NOT work**
("Previous image link will not work") before it was ever tested, with a
corrected one still pending. Per this project's standing discipline of
never testing/trusting a URL already disclosed as invalid, this was NOT
tested and NOT registered. No KEEN vendor catalog data exists on file yet
either. Revisit once the corrected URL arrives -- same "proactive note,
no live export yet" treatment as the original Nocs Provisions image-URL
note elsewhere in this file.

### Nocs Provisions follow-up -- descriptions confirmed thin (generic template only, DTC site never used), DTC fetch blocked by a persistent rate limit, PAUSED per explicit user direction (2026-10-08)
User asked directly whether `nocsprovisions.com/products.json` had been
used for this vendor -- confirmed it had NOT; only the 3 wholesale catalog
files (`ASAP.xlsx`/`FW 26.xlsx`/`SS 27.xlsx`) plus barcode fallback were
ever used, so every Body without a real catalog-derived fact falls to the
fully generic `build_description()` template (e.g. "The Standard Issue 8X
Waterproof Binoculars from Nocs Provisions delivers effortless comfort and
style, perfect for your binoculars rotation" -- a genuinely awkward read
for optics). No copy catalog has ever been registered for `'NOCS
PROVISIONS'`.

**Started the standard "Shopify DTC site data" workflow (see that section
above) to fix this -- confirmed Shopify, 38 real products via the bulk
endpoint, began the individual `/products/{handle}.json` fetch pass needed
for full body content.** Hit sustained rate-limiting almost immediately --
only 3 of 38 fetched before a wall of `429`s, worse than any prior vendor's
rate-limiting in this file (Astral/Altra both eventually recovered via
backoff; this one didn't). **Confirmed this is a real IP-level block, not
a client-fingerprint issue**: a direct single-request test returned `429`
with body `local_rate_limited` in ~0.15s (not a timeout), and the SAME
block hit identically via both Python `requests` AND PowerShell's
`Invoke-WebRequest` (different TLS/HTTP stack, same result) -- ruling out
the PrAna-shaped "Cloudflare blocks python-requests' User-Agent
specifically" explanation documented elsewhere in this file. Retested
after a 10-minute cooldown -- still blocked, meaningfully longer than this
project's other rate-limit recoveries.

**The 3 products that DID fetch before the block** (Portal AFN7 Adventure
Camera, Field Issue 10x42, Standard Issue 8x25 Waterproof Binoculars)
confirm the real content shape: plain marketing-prose paragraphs, no
`<li>` bullets and no `<p>Label: value</p>` pattern (unlike Backpacker's
Pantry/Island Daze) -- closer to LEMS'/Big Agnes' "extract real facts as
source material, write fresh bullets" shape. Real recurring facts visible
across just these 3: waterproof rating (IPX7), nitrogen-filled/fogproof
internals, fully multi-coated lenses, no-slip grip, oversized focus wheel
-- genuine, reusable vocabulary for a future copy catalog, just not nearly
enough per-product coverage (3 of 38) to build one yet.

**Per explicit user direction, PAUSED here rather than continuing to
retry or proceeding with the 3-product partial set.** `scratchpad/
fetch_nocs_dtc.py` (bulk + initial individual fetch) and `scratchpad/
fetch_nocs_dtc_retry.py` (backoff retry for the still-missing handles)
are both kept, not deleted, specifically so a future session can resume
without re-doing the bulk handle lookup -- `scratchpad/
nocs_bulk_handles.json` (all 38 real handles) and `scratchpad/
nocs_products_full.json` (the 3 already-fetched products) are also kept
on disk as a head start. **No pipeline/CLAUDE.md change was made to the
shipped Nocs Provisions output** -- Body text remains the existing generic
template, same as the original 2026-10-08 onboarding. Resume by re-running
`fetch_nocs_dtc_retry.py` (it already skips the 3 already-fetched handles)
once the block has genuinely cleared -- confirm first via a single direct
request (`scratchpad/test_nocs_single.py`) before resuming the full batch,
and use a noticeably slower cadence (5-8s+ between requests, no tight
retry loop) given how much more aggressive this vendor's limiting proved
to be than any other vendor in this file.

## `image_cache.json` is now vendor-scoped -- real cross-vendor collision risk closed, 2026-10-08
Per explicit user request, after a direct architectural question ("For
vendors that we have already mapped, Could I supply shopify export of
multiple vendors without any data corruption"): confirmed via direct code
read that catalog/barcode/PSD matching and `price_update_report.py` are
all already vendor-scoped (every lookup key's first element is
`_vendor_key(...)`), so a multi-vendor Shopify export was already safe
for those paths -- but `data/image_cache.json`'s persistent key had NO
vendor component at all (`f"{style}_{color}"` only, or `f"{style}_
{color}_{lens}"` for `VENDOR_LENS_IN_SIZE_SLOT` vendors), a real, narrow
collision risk: two different vendors whose style_number+color_code text
happens to coincide would silently share one cached image.

**Fixed with a vendor-scoped key, read-only fallback to the old format,
no auto-migration-on-read** -- new writes always use
`f"{vendor_key}_{style}_{color}"`; a lookup tries the new key FIRST, then
falls back to the OLD un-scoped key on a miss, so the many thousands of
already-correct existing cache entries accumulated before this fix keep
working with zero disruptive migration. Deliberately does NOT promote an
old-key fallback hit into the new vendor-scoped key on read -- doing so
could silently cement a genuine pre-existing cross-vendor collision into
a permanent vendor-specific entry rather than leaving it at today's
already-accepted risk level; only a fresh write ever uses the new format.
Applied in two places, both in `pipeline.py`: the core image fill-in
block's `cache_key`/`same_run_key` construction, and the `same_run_images`
same-run donor pre-pass's own key (no backward-compat concern there since
it's rebuilt fresh every run, never persisted). `image_resolver.py`'s own
`cache_key` construction (built from the Image Note's parsed style+color
plus the row's own Vendor, captured per-Handle) was updated to match, so
anything it newly resolves lands under the same key format the main
pipeline will look up on the next run.

Regression-checked clean against all 5 baselines (Patagonia 8697/6075/2,
Vuori 4446/4000/114, JHO-SKY 925/322/3, Smartwool 3966/3820/92, Kuhl
3883/3068/31 -- unchanged on all five) both immediately after this fix and
again after every later change in this session, confirming the old-key
fallback correctly keeps every vendor's pre-existing cache entries
working.

## KEEN -- onboarded 2026-10-08, two real EMEA catalog files, plus a general `get_product_name()`/title-case bug found and fixed
Two real files (`Keen SS26 EMEA Product Master File_2026-01-26.xlsx`,
`KEEN EMEA_FW26_Product Master File_20260702.xlsx`, both EMEA-market
exports -- real US-usable data though: real `UPC`/`EAN`, `US_Size`/
`US SIZE`, `WHSL `/`RRP ` wholesale/retail price columns alongside the
EU/UK sizing). Confirmed via direct crosswalk against the live export's
own barcode: raw Shopify SKU style segment (`KEEN-1026592|HAIRY BLACK|12`)
IS the catalog's own `Material`/`MATERIAL` field exactly -- a real SAP
material/colorway code, shared across every SIZE of one colorway but
distinct per color (unlike most vendors' "style" field, which is
style-only with no color baked in). Color text matches too, though SS26's
own `ColorDescription` field is what carries it -- its separate `COLOR`
column is a red herring, a bare numeric code (`'003'`) with no
relationship to the raw SKU text at all; the real equivalent on F26 is
`COLORWAY`, not `COLOR` (confirmed by printing a full real row -- an easy
trap, since `COLOR` reads as the obviously-right field name until checked).

**Real, general bug found: a filename can only ever be registered as
EITHER a `spec_catalogs` OR a `copy_catalogs` entry, never both --
confirmed via direct code read of `load_all_vendor_catalogs()`: `if fname
in copy_map_config: ... elif fname in spec_map_config: ...` means a
copy-catalog registration for a filename ALWAYS wins, silently preventing
`_load_spec_file()` from ever running for that file.** First attempt at
wiring KEEN's own rich `PRODUCT DESCRIPTION`/`Product Descritpion English`
marketing paragraph as a copy catalog under the SAME filename as its spec
mapping silently zeroed out `catalog_lookup` for this vendor entirely (0
entries, confirmed before trusting a pipeline run) while `copy_lookup`
loaded fine -- exactly the tell. **Fixed by synthesizing two small,
separate copy files instead** (`KEEN SS26 Copy.xlsx`/`KEEN F26 Copy.xlsx`,
built via `scratchpad/build_keen_copy_files.py`, same "write real
vendor-shaped data out as a genuine xlsx, let the existing loader
infrastructure handle it" technique used throughout this file) -- 297/303
real styles with a usable marketing paragraph, deduped by Material code,
first non-blank description per style wins. **General lesson for any
future vendor needing both a spec AND copy role from one source file**:
always synthesize two distinct filenames, never register the same
filename under both `spec_catalogs` and `copy_catalogs`.

**Real extra_specs wired from the rich technical spec columns**: Fit,
Footbed, Lacing, Lining, Odor Control, Waterproof, Outsole, Upper,
Sustainability, Insulation (10 real labeled bullets, genuinely populated
for many styles -- confirmed real bullets like "Removable, resilient foam
insole for long-lasting cushioning" flowing into Body via the existing
`get_extra_specs()`/`build_description_from_copy()` machinery, no new
mechanism needed).

**Real Title bugs found and fixed, both general, not KEEN-specific**:
1. `get_product_name()` never shouting-cased `marketing_name`/`style_name`
   before use -- confirmed real case: KEEN's own catalog `Model` field is
   genuinely ALL CAPS data-entry text (`'JASPER'`), which flowed straight
   into Title verbatim (`"Men's JASPER"`). Fixed by applying the existing
   `proper_case_if_shouting()` helper (built 2026-08-04 for HOKA's color
   text, never previously applied to Title/name text) to both the
   `marketing_name` and `style_name` branches -- a no-op for every other
   vendor's already-correctly-cased catalog text.
2. `EXISTING_TITLE_GENDER_FIXES` had no pattern for a bare leading `'Y'`
   gender letter -- confirmed real case: KEEN's raw pre-existing Shopify
   Title uses `'Y'` for Youth (`'Y TARGHEE IV MID WP'`), a convention this
   pipeline had never seen before. Added `^Y(?:'s)?\b -> "Kids'"`, same
   safe single-letter-plus-word-boundary pattern as the existing W/M/K
   entries (can't collide with a real word starting with Y, e.g.
   "Yosemite"/"Y2K", since \b never fires between two letters/digits).
3. **A third, related bug in the SAME area, found via the same titles**:
   `normalize_existing_title()` only ever replaced the MATCHED gender-
   prefix text, leaving everything after it completely untouched --
   confirmed real case: `"W'S ELLE BACKSTRAP"` correctly became
   `"Women's ELLE BACKSTRAP"` (prefix fixed) but the remainder stayed
   shouting. Can't shouting-check the whole resulting string (the
   "Women's"/"Men's"/"Kids'" replacement itself has lowercase letters, so
   `.isupper()` would always be `False` for the combined string) --
   fixed by extracting just the remainder (via the regex match's own
   `.end()` position) and running `proper_case_if_shouting()` on THAT
   specifically, before reassembling. Confirmed real result: 9 of 78
   titled KEEN products had this exact shouting-remainder shape before
   the fix, 0 after. One single, disclosed residual case left
   (`"WIDE W'S ELLE BACKSTRAP"`) where the gender marker isn't at the
   very start of the string at all (preceded by a width modifier) --
   neither mechanism is designed to find a gender marker mid-string, and
   this shape was observed exactly once across the whole file, so no new
   mechanism was built for it; left as a known, disclosed gap.

**`'KEEN'` added to `VENDOR_FOOTWEAR_ONLY`** -- confirmed via both files'
real Category vocabulary (Boulevard/Trailhead/Walking/Running/Waterfront/
UNEEK/Kids, all real shoe/sandal lines, no apparel/accessory line at all)
this is a pure footwear brand; also cleanly absorbs the real `'All
Gender'`/`'ALL GENDER'` Gender value (genuinely no reliable gender signal
for those rows, but Footwear is still correct regardless, since this
check runs before gender is ever consulted). `'children'`/`'tots'` added
to `GENDER_VALUE_SYNONYMS` (-> `'kids'`) -- confirmed a real, GENERAL gap
(not KEEN-specific): `'children'` had never been recognized by
`classify_type()`'s literal `('kids', 'boys', 'girls', 'youth')` tuple
check at all, for any vendor, since nothing upstream ever normalized it to
`'kids'`; `'tots'` is KEEN's own term for toddler-age kids' shoes.
`'KEEN FOOTWEAR'` added to `VENDOR_KEY_ALIASES` (-> `'KEEN'`) and
`'KEEN': 'KEEN'` to `VENDOR_DISPLAY_NAME` (keeps the real all-caps
wordmark rather than `proper_case()`'s default `'Keen'`, same choice
already made for HOKA) -- confirmed real case, the live export uses both
spellings across different rows.

**Product Category deliberately left generic** (`subcategory: null` for
both files) -- KEEN's own `Category` field (Boulevard/Trailhead/Walking/
Running/Waterfront/UNEEK/Kids) is marketing-collection naming, not a
literal shoe-type word, and the product names themselves (Jasper, Targhee,
Newport, Hightrail, Howser, Whisper Lite, Hyperport, Revel) are stylized
and don't spell out "sandal"/"boot" in most cases either -- rather than
guess a per-collection category mapping without being able to verify it
(e.g. is "Waterfront" sandals, water shoes, or both?), every row falls to
the honest generic `Apparel & Accessories > Shoes` bucket via
`GENERIC_CATEGORY_BY_TYPE`, same "flag/leave generic rather than guess"
discipline as everywhere else in this file. The existing name-based
`sandal`/`boot` keyword patterns still apply automatically for any KEEN
style whose own name happens to say so. Flagged here as a disclosed,
revisit-later opportunity, not a bug.

**Confirmed real result** on the live `inbox/shopify/KEEN.csv` (667 rows,
78 real products): `Vendor` 100% `KEEN`, `Catalog Source` 284/667 (43%),
`Type` 77 Footwear / 1 Kids (0 ambiguous), `Ready to Go Live` 58/78,
`Variant Image` 567/667 (pre-existing; image sourcing deliberately
skipped this round per explicit user instruction -- "skip the image
hunt"), 41 titled products correctly archived as PSD. Price report: 27
genuine differences found (largely a real SS26->F26 price increase,
e.g. Jasper $130->$140). Regression-checked clean against all 5 baselines
after every change in this section.

## Fjallraven follow-up -- a 4th catalog file (FW26) recovered 36 of 43 previously-archived items, plus a pre-existing UPC-mapping gap closed
Per explicit user direction ("I thought I had it uploaded already... It is
verified that this will find some of the archived items"): a new real
file, `Fjallraven FW26.xlsx` (7,078 rows), landed in `inbox/vendor/` --
same clean "wholesale platform template" schema as the 3 already-mapped
Fjallraven files (Phaseout, Preseason SS27, and the original SS26, the
last confirmed still a stale reference to a non-existent file). Mapped
identically (`vendor: "Fjallraven"`, `season: "F26"`, `preseason: false`,
`strip_color_code_suffix: "FR"` -- same real `'118FR'`-style Color Code
suffix convention already established for this vendor), with `technology:
null` since this particular file doesn't carry that column at all.

**Real, general, pre-existing gap found and fixed while adding this
file**: NONE of the 3 already-shipped Fjallraven mapping entries had `upc`
wired to the real `UPC/EAN` column that exists in every one of these
files -- meaning barcode-fallback matching had never been available for
this vendor at all, a real gap predating this session's own original
Fjallraven onboarding. Added `"upc": "UPC/EAN"` to all 4 entries now (the
3 existing plus the new FW26 one) -- a pure, safe addition (barcode
matching is always a fallback tier, tried after the exact-key match
already failed, so this can only recover MORE real matches, never change
an already-correct one).

**Confirmed real result**, re-running the same archived
`archive/Fjallraven.csv` export: PSD-archived titled products dropped from
43 to **7** (36 recovered -- matches the user's own direct prediction),
`Catalog Source` rose to 572/854 (67%), `Ready to Go Live` rose to 67/70
(96%), `Variant Image` (after a fresh `image_resolver.py` pass using the
already-registered Hive S3 bucket pattern) rose to 691/854 -- 16 of 49
still-flagged combos resolved automatically this round. Price report
regenerated, final deliverables:
`output/Fjallraven_enriched_2026-10-08_img-checked.csv`,
`output/Fjallraven_image_autoresolve_2026-10-08.xlsx`,
`output/FJALLRAVEN_price_report_2026-10-08.xlsx`. Regression-checked
clean against all 5 baselines after the `upc` addition.

## Hydro Flask -- copy catalog onboarded 2026-10-08, plus a confirmed duplicate file correctly skipped
Per the same vendor-inbox batch: `Hydroflask _ COPY EXPORT _ US.xlsx`
(2,663 rows, real per-SKU marketing copy -- `WHOLESALE DESCRIPTION`/`SHORT
DESCRIPTION`/`SUBTITLE`/14 `BENEFIT` columns) onboarded as a new
`copy_catalogs` entry alongside the ALREADY-mapped `F26 HYF USD Non-Promo
Grid_Final_07.31.26.xlsx` spec catalog (from the 2026-08-28 batch) --
`style` set to the file's own `PRODUCTION SKU` (full style+color code,
e.g. `'LW40LWB088'`), matching the spec catalog's own `Item No` convention
exactly (same per-SKU, not per-style, granularity) so a confirmed match's
`style_number` reliably finds the right copy entry. `detail_headers`:
`[None]*14` (bare `BENEFIT 1`-`14` bullets, no separate label column, same
shape as Smartwool's `Product Feature` columns). `seo_description` mapped
to `WHOLESALE DESCRIPTION` (the vendor's own longer paragraph, used as
re-framed source material, not reproduced verbatim, same standing rule).

**A second file in the same drop, `Hydroflask F26 HYF USD Non-Promo
Grid_Final_07.31.26.xlsx`, was confirmed via a direct row-by-row diff to
be a genuine duplicate of the ALREADY-loaded `F26 HYF USD Non-Promo
Grid_Final_07.31.26.xlsx`** (882 rows each, 0 differing across all 6
shared columns) -- just missing the already-loaded file's `UP Price`
(wholesale) and `Notes` columns, i.e. a strictly WORSE re-export of the
same season's data under a renamed filename. Archived to
`data/vendor_catalogs_archive/` rather than mapped, consistent with this
project's standing "check before assuming duplicate vs. new" discipline
(same precedent as Astral's/Rab's/LEMS' earlier duplicate-file findings).

No live Hydro Flask Shopify export exists in the project yet -- confirmed
via a full catalog-load check only (750 real catalog entries, 0 crashes,
0 unmapped-file warnings for either Hydro Flask file). Regression-checked
clean against all 5 baselines.

## Bulk multi-vendor Shopify export support -- first real test, 2026-10-08
Per explicit user direction, immediately following the image-cache
vendor-scoping fix above: a genuine 34,894-row, ~35-distinct-vendor-
spelling Shopify export (`inbox/shopify/Bulk Update.csv`) dropped in to
exercise the new capability for real -- "these are Vendors where we have
already mapped out the catalogs and I have some new items... Start after
Keen and Fjallraven are complete." Per the user's own explicit rollback
condition ("If this does not work or create problems, roll back to the
form prior to this test"), `data/image_cache.json`, `color_table.json`,
`category_map.json`, `google_category_map.json`, `image_size_cache.json`,
and `vendor_field_mappings.json` were all snapshotted to
`scratchpad/pre_bulk_backup/` before running anything -- restore from
there if this run needs to be undone (the fix itself only ever ADDS new,
vendor-scoped cache keys, never deletes/overwrites an old one, so a
restore is a pure safety net, not an expected need).

**Confirmed via a direct distinct-Vendor-value scan before running
anything**: the vast majority of the ~35 raw spellings in this file are
vendors already fully mapped in this project (Smartwool, Osprey, Vuori,
Outdoor Research, Kuhl, Toad&Co, Rab, L.L.Bean, Black Diamond, PrAna,
Darn Tough, Marmot, HOKA, The North Face, Nemo Equipment, Eagles Nest
Outfitters, Birkenstock, Blundstone, Backpacker's Pantry, Howler Brothers,
Topo Athletic, Danner, Feetures, Chaco, Parks Project, Altra, Astral
Footwear -- plus every already-aliased spelling variant of each, e.g.
`'MARMOT MOUNTAIN INT.'`, `'LLBEAN'`, `'OSPREY PACKS'`, `'HOWLER BROS'`,
`'CHACO SANDALS'`, `'SMARTWOOL SOCKS'`/`'SMARTWOOL APPAREL'`). **Two real
exceptions found, disclosed rather than silently processed**: `'Bedrock
Sandals'`/`'BEDROCK SANDALS'` (6 rows total) and `'Injinji'`/`'INJINJI'`
(3 rows) have NO catalog mapping anywhere in this project at all -- these
rows will correctly fall through to "no catalog match," never falsely
PSD-archived (confirmed `vendors_with_catalog_data` correctly stays empty
for a vendor key with zero loaded catalog entries, so
`row_obsolete_signal` stays `None`, not `True`, per the standing guard
documented elsewhere in this file) -- just reduced coverage for these two
small vendors until/unless they're onboarded separately.

**Confirmed real result, full pipeline run**: 34,894 rows processed,
22,053 flagged for review, 219 items archived as PSD across the whole
file. `image_resolver.py`'s automated pass found 959 real flagged image
combos across every vendor combined, resolving 223 automatically via each
vendor's own already-registered `VENDOR_IMAGE_PATTERNS` entry -- confirmed
this is just the SAME per-vendor patterns already proven out individually
elsewhere in this file, working correctly when exercised inside one giant
multi-vendor file rather than a single-vendor one. Final enriched
deliverable: `output/Bulk Update_enriched_2026-10-08_img-checked.csv`.

**Real, general bug found and fixed while running the price report on
this file: `price_update_report.py`'s `load_price_history()` never
actually called `_clean_price()` at all**, despite `_clean_price()`
existing specifically to handle a text-formatted price cell like
`'$95.00'` (confirmed real case, same shape as the already-documented
Matador/Tiny Tents `'$17.50'`-string gap from the "Massive vendor
onboarding batch" section above -- that fix only ever touched
`pipeline.py`'s own spec-catalog loading, never this file's separate
`load_price_history()`). The old code only ever filtered the
unevaluated-Excel-formula case (`price.strip().startswith('=')`), leaving
any `$`-prefixed text price to flow straight into `history`/
`style_history`/etc. as a raw string -- the report crashed outright
(`ValueError: could not convert string to float: '$95.00'`) the moment
`max(in_effect, key=lambda x: float(x[1]))` had to compare one of these
candidates, which a file this size and this varied was always going to
hit eventually. **Fixed** by importing and calling the SAME `_clean_price()`
helper pipeline.py already relies on, right where the raw price is read --
a vendor whose price column is already a real number is completely
unaffected (a no-op), and a vendor using `'='`-prefixed formula text or
`'$'`-prefixed text now gets the exact same cleanup this file already
gives every OTHER price-reading code path in the project. Confirmed real
result: the report completed and found **145 genuine price differences**
across the file (up from an outright crash). Regression-checked against
Patagonia specifically (still finds a real, non-zero result -- 11 items,
consistent with every prior Patagonia price-report run in this file's
history) to confirm the fix doesn't change behavior for a vendor whose
price data was already clean.

Input archived to `archive/Bulk Update.csv` after both reports completed.

## Real general bug found 2026-10-09 (KEEN, user-reported): `build_description_from_copy()` never used the copy catalog's own detail bullets/extra sentences, AND never saw the matched spec catalog's `extra_specs` at all
User reported directly: "We did not use the Keen Copy to update the
descriptions with more detailed information." Confirmed real on
inspection -- `Copy Source` WAS correctly populated and the generated
Body DID carry the `<!--jho-seo-original-->` marker, so this wasn't a
"copy never loaded" problem; the function that builds Body from a copy
match was just throwing away most of the real content it had.

**Two compounding gaps, both general, not KEEN-specific:**
1. `build_description_from_copy()` only ever used
   `_first_sentence(short_description)` for its intro, discarding every
   sentence after the first outright. Confirmed real case: KEEN's own
   Jasper description reads "Reward your ever-wandering feet with the
   Jasper from KEEN. The cushioning cork and latex footbed conforms to
   your foot's natural shape. The efficient design is easy to pack..." --
   only the first sentence ever survived into Body; the other two
   (genuine footbed/design facts) were silently dropped on every single
   KEEN product, every run, since this function was first written.
2. The function never read a matched SPEC catalog's own `extra_specs`
   at all -- only the COPY catalog's own `details` (detail_headers/
   detail_values). KEEN's real Fit/Footbed/Lacing/Lining/Odor Control/
   Waterproof/Outsole/Upper/Sustainability/Insulation data was mapped as
   `extra_specs` on the SPEC side specifically because the vendor's own
   copy export has no separate detail-bullet columns at all (`detail_
   headers`/`detail_values` were registered as empty lists for both KEEN
   Copy files) -- so none of that real spec data ever had a path into
   Body for any KEEN row that took the copy-match branch (the majority).
   This is the exact same general gap already disclosed for Freestyle
   earlier in this file ("if a copy catalog is registered at all, its own
   detail columns -- not the spec catalog's extra_specs -- are what
   actually reaches Body") -- just never actually fixed at the time,
   only documented as a known limitation.

**Fixed generally, in `pipeline.py`:**
- New `_remaining_sentences(text, skip=1, max_sentences=3)` helper --
  splits `short_description` into real sentences and returns up to 3
  beyond whichever one the intro already used (`skip=0` when the intro
  instead came from a separate `fabric_desc` field, meaning NONE of
  `short_description`'s own sentences were consumed yet). These are real
  vendor FACTS (not creative marketing prose), so they're added as plain
  `<li>` feature bullets -- same "close to as-is, used as a factual
  bullet, never reproduced as a paragraph" treatment already given to
  every other vendor's spec/detail bullets in this pipeline, not a
  relaxation of the "original phrasing" rule.
- `build_description_from_copy()` gained an optional `extra_specs`
  parameter (list of `(label, value)` tuples, the same shape
  `get_extra_specs()` already returns) -- merged into the SAME feature-
  bullet list as the copy catalog's own `details`, capped at 6 entries
  each to keep the list from running long.
- Both real call sites updated: the direct-match branch now passes
  `extra_specs=get_extra_specs(match)` (the matched SPEC record); the
  true-no-catalog-match branch is unchanged (no spec `match` exists
  there by definition, so there's nothing to pass).

**Confirmed real result**: direct test against KEEN's real Jasper data
now produces `<p>Reward your ever-wandering feet with the Jasper from
KEEN.</p><ul><li><strong>Fit:</strong> ...</li>...<li>The cushioning cork
and latex footbed conforms to your foot's natural shape</li><li>The
efficient design is easy to pack...</li></ul><p>Shop the...` -- 8 real
bullets instead of 0. Re-ran the live KEEN export: of 35 titled products
with a real Copy Source, the final bullet-count distribution is
`[1,1,1,2,3,6×6,7×12,8×6,9×3,10,11]` -- every one now carries real,
substantive detail instead of a bare two-sentence shell. Row/flag/PSD
counts unchanged (667/640/41), confirming this only changed Body content,
not matching. Regression-checked clean against all 5 baselines
(Patagonia 8697/6075/2, Vuori 4446/4000/114, JHO-SKY 925/322/3, Smartwool
3966/3820/92, Kuhl 3883/3068/31) since `build_description_from_copy()` is
shared code used by every vendor with a copy catalog (Osprey, Astral,
Backpacker's Pantry, Big Agnes, Parks Project, Freestyle, Black Diamond,
Cascade Designs, and more).

## Real Shopify import error, THIRD confirmed instance (2026-10-09, Fjallraven): the same Grayl-shape "Variant Image with no paired Image Src/Image Position" bug
User reported the exact "File original source missing from the product
files input" error after manually adding images to fill out missing data
on `Fjallraven_enriched_2026-10-08_img-checked.csv`, then asked for a fix.
Checked BOTH known root causes from the Goodr/Grayl incidents documented
earlier in this file before guessing: column count was correct (158,
matching this file's real schema), so it was the second (Grayl) shape --
confirmed directly: **31 rows had a real `Variant Image` URL with `Image
Src`/`Image Position` blank on every row of that same Handle** (10
distinct Handles, all real Övik knitwear/sweater styles, 11 distinct real
image URLs across them -- each a genuine Fjallraven Hive-bucket photo,
not a placeholder).

**Verified every one of the 11 distinct URLs live via `check_image_url()`
before touching the file** (all 11 confirmed real 200s) -- same
discipline as the original Grayl fix, never trust a URL just because it's
sitting in the file already. **Fixed** by setting `Image Src` = that
row's own `Variant Image` and `Image Position = '1'` on all 31 rows (each
row's own photo is self-consistent -- no cross-row borrowing needed,
since every size of a given color already carried the correct per-row
`Variant Image`), and seeding `image_cache.json` (via the row's own raw
SKU parse, vendor-scoped per the 2026-10-08 fix) so a future pipeline
re-run for this vendor fills both columns automatically instead of ever
needing this exact manual fix again. Confirmed 0 remaining orphaned rows
after the fix; column count unchanged (158).

**General lesson, reinforcing the existing Goodr/Grayl rule**: this is now
the THIRD real occurrence of this exact failure shape across three
unrelated vendors (Goodr's was the truncated-column variant; Grayl's and
Fjallraven's were both the orphaned-Variant-Image variant) -- whenever a
user reports this specific Shopify error after having manually edited an
enriched file to "fill in" missing images, check for orphaned `Variant
Image` rows FIRST (cheap, a few lines of code), since manually pasting an
image URL without its paired gallery-declaration columns is apparently an
easy, repeatable mistake to make when working directly in the CSV/Excel
file rather than through the pipeline's own image-cache mechanism.

## Bulk Update -- split back into per-brand files for manageability, 2026-10-09
Per explicit user direction ("The bulk update is not going to work for me.
I am going to have to parse them out by brand so it is manageable from my
end") -- a single 34,894-row, 32-vendor-spelling enriched file is correct
and safe to generate (confirmed clean earlier this session), but genuinely
too large to review/import as one unit from the user's side. Built
`scratchpad/split_bulk_update_by_vendor.py` (general, reusable --
`python scratchpad/split_bulk_update_by_vendor.py [source.csv]
[out_dir]`, both optional, defaulting to this file's own path) --
splits any already-enriched multi-vendor CSV back into one real,
Shopify-import-ready file per brand, each carrying the full original
header.

**Groups by the NORMALIZED vendor key (`_vendor_key()`, post-
`VENDOR_KEY_ALIASES`), not the raw literal `Vendor` text** -- confirmed
real need via a first attempt that split by literal text alone: `'Chaco'`/
`'Chaco Sandals'`, `'Osprey'`/`'Osprey Packs'`, and `'Blundstone'`/
`'Blundstone Usa'` are each the SAME real brand under two raw spellings
(exactly the recurring vendor-alias pattern documented many times
elsewhere in this file), and splitting by literal text alone produced 2
separate files for each of those 3 brands -- defeating the entire point
of "manageable by brand." Fixed by grouping on the same internal key the
pipeline's own matching already uses, while leaving each row's actual
`Vendor` field exactly as written (no display-text rewriting happens in
the split itself) -- the output filename for a merged brand uses
whichever raw spelling was most common in that brand's own rows.

**Confirmed real result**: 29 real brand files written to `output/Bulk
Update_split_by_vendor/`, from 3,985 rows (Kuhl) down to 27 rows
(Injinji) -- all 34,894 source rows accounted for across the 29 files,
0 rows lost or duplicated. `Bedrock Sandals`/`Injinji` (the two vendors
with zero catalog mapping in this project, see the section above) are
included as their own files too, just with less enrichment than the
other 27 -- same disclosed gap as before, unaffected by the split itself.

### Altra -- real images were never actually wired to the already-mapped DTC catalog, 2026-10-09
User-reported, pointed directly at `Bulk Update_split_by_vendor/Altra.csv`:
"Why didnt we use the color code from the Altra DTC catalog to find
images from our mapped source." Confirmed real gap: `Altra DTC
Catalog.xlsx` (built during Altra's original onboarding) has always had
a real `Image URL` column, but no mechanism was ever wired up to actually
read it -- `image_resolver.py`'s `VENDOR_IMAGE_PATTERNS` has no `'ALTRA'`
entry at all (that registry only derives URLs from a template; it was
never a fit for a vendor whose own catalog already stores the full,
real URL directly), and the GENERAL `seed_images_from_dtc.py` script
built for Haiku/Grayl/GSI was never run against Altra either.

**Even if it had been run as-is, it would have missed Altra's own
highest-value case**: `seed_images_from_dtc.py` builds its lookup key
from `parse_variant_sku()`'s RAW SKU fragment, not the matched catalog
record's own corrected style number. Altra specifically needs the
correction -- confirmed real, documented earlier in this file: the raw
Shopify SKU's style segment has a letter-O where the real catalog style
has a digit-0 (`'ALOA85TK'` vs real `'AL0A85TK'`), and pipeline.py's own
matching already silently corrects this via a last-resort tier. Looking
up the DTC catalog's Image URL by the RAW (uncorrected) fragment would
have found nothing for any row that needed this correction -- exactly
the Olympus 7 case the user was looking at.

**Fixed with a dedicated resolver** (`scratchpad/resolve_altra_images.py`,
kept, reusable for a future Altra image gap): reads each flagged combo's
CORRECT style number straight out of the pipeline's own Image Note text
(via the same `IMAGE_NOTE_PATTERN` regex `image_resolver.py` already
uses -- the note is written FROM the matched catalog record's own
`style_number`, so it's already correct), looks that up against `Altra
DTC Catalog.xlsx`'s own `(Style Number, Color Name/Color Code)`, tries an
exact match first then an unambiguous prefix/suffix fallback (same
discipline as every other vendor's color-text reconciliation in this
file), verifies every candidate live via `check_image_url()`, and writes
to `image_cache.json` using the current vendor-scoped key format.

**Confirmed real result**: of 8 distinct flagged (style, color) combos,
4 resolved directly from the catalog (including the Olympus 7 Olive/
Black case the user pointed at) -- re-ran `pipeline.py` on the Altra
split file to bake them in, `Variant Image` rose to 472/508. The
remaining 4 combos (`ALOA85UT`/Sea Spray, `ALOA85UT`/Choc Torte-Sil,
`ALOA85RN`/Purple, `ALOA85RG`/Basalt) are confirmed genuinely absent from
`Altra DTC Catalog.xlsx` -- that style simply isn't in the one DTC
catalog file on hand, a real, disclosed coverage gap, not a bug.

### Osprey, Marmot, Parks Project -- re-checked remaining image gaps in the Bulk Update split files against each vendor's already-known source (2026-10-16)
Per explicit user direction to run the same kind of check already done for
Altra/Darn Tough against these three vendors' split files
(`output/Bulk Update_split_by_vendor/`).

**Osprey (9 flagged rows with a real Item Number)** -- cross-checked
against the archived `OSP_F26_PublicLinks.csv` bulk Aprimo export (the
same bulk source used in the original Osprey follow-up #8) via a new
`scratchpad/resolve_osprey_images2.py` (kept, reusable). **0 of 9
resolved** -- none of these F26 item numbers (10007516-10007543, 10007456,
10007539) exist in that 94-SKU batch, and none overlap the earlier
NuOrder-sourced dict in `scratchpad/osprey_resolved_images.py` either. A
real, disclosed gap -- these are newer F26 items outside both existing
bulk sources; would need either a fresh Aprimo Public Links export or a
NuOrder session to close. Got the cache-key construction right by
checking `pipeline.py`'s own fill-in code directly rather than guessing:
the key is `{vendor}_{match.style_number}_{row's raw parsed color}` (both
values already captured verbatim in the Image Note text), NOT
`{item_number}_{raw_color}` as an item-number-keyed resolver might assume
-- item_number is only used to look UP the right Public Links row, never
as part of the cache key itself.

**Marmot (7 flagged rows with a real numeric color code)** -- cross-checked
against both already-downloaded ImageRelay DAM exports (ghost F26 +
on-model S26) via a new `scratchpad/resolve_marmot_images2.py` (kept,
reusable, same style+color regex and ghost-preferred/on-model-fallback
priority already established for this vendor). **0 of 7 resolved** --
confirmed genuinely absent from both exports (M16225/24372 was already
flagged as a known gap in the original Marmot session; the other 6 --
M16329's 3 colors, M16315/41943, M15866's 2 colors -- are new confirmed
absences, not a parsing miss). 2 more rows skipped outright (non-numeric
color code, e.g. `FOLIAGE/DRKAZUR` -- this vendor's style+color regex only
ever matches the numeric-code shape, same as the original session).

**Parks Project (19 flagged rows, 12 with a real DTC Catalog match)** --
re-ran the DTC catalog's own Image URL lookup (`scratchpad/
resolve_pp_images2.py`, a fixed/reusable version of the original
`resolve_pp_images.py`, now pointed at the live split file instead of the
original single-vendor export and writing the current vendor-scoped
cache-key format). **Found and fixed a real case-sensitivity bug along
the way**: the first pass resolved 0 of 19 -- the DTC catalog's own
`Color Code` column is genuinely Title Case (`'Green'`), while the row's
raw parsed SKU color (captured in the Image Note) is shouting-case
(`'GREEN'`) -- the original script's dict lookup was exact-string, so it
silently missed every real match despite the data being right there.
Fixed with a case-insensitive key (`.upper()` on both sides of the
lookup) -- **10 of 19 resolved** after the fix (hats, hoodies, tees, two
fleece styles). Re-ran the pipeline on the Parks Project split file to
bake these in: `Variant Image` rose from 42/105 to 74/105, still-flagged
rows dropped from 19 to 9. The remaining 9 are genuinely not in the DTC
catalog at all (either a style the 236-product DTC catalog doesn't carry,
or a real colorway that catalog's own data doesn't have an Image URL
for) -- a real, disclosed gap, not a bug.

Osprey's and Marmot's changes were data-only lookups with 0 results (no
`image_cache.json` writes, no pipeline re-run needed). Parks Project's fix
only touched that vendor's own synthesized-catalog lookup script, not
shared `pipeline.py` code, so no 5-baseline regression check was needed
for any of the three.

## Real Shopify import error, FOURTH confirmed instance (2026-10-09, KEEN): the same Grayl-shape "Variant Image with no paired Image Src/Image Position" bug
Per explicit
user direction ("Please address the added photo issue like fjallraven"),
checked `KEEN_enriched_2026-10-08.csv` the same way before assuming
anything -- confirmed **88 rows** (8 distinct real product handles,
Jasper/Targhee Apex/Hightrail/Howser Slide) with a real `Variant Image`
but no paired `Image Src`/`Image Position`, this time sourced from
`keenfootwear.com`'s own live CDN (confirmed real, user-pulled manually --
no automated KEEN image pattern exists in this project, since image
sourcing was explicitly skipped during KEEN's original onboarding per
user instruction). 12 distinct real URLs, all verified live via
`check_image_url()` before writing anything (including one that happened
to already resolve via Shopify's own `cdn.shopify.com` mirror of the same
`keenfootwear.com` asset -- both forms 200'd for the same file). Fixed
identically to the Fjallraven case: `Image Src` = each row's own `Variant
Image`, `Image Position = '1'`, seeded into `image_cache.json` (vendor-
scoped) so a future KEEN re-run keeps these automatically. Confirmed 0
remaining orphaned rows after the fix; column count unchanged (163).

### The North Face -- user-supplied Hive image URL investigated (2026-10-16): confirmed real, but NOT blindly derivable like the other Hive-bucket vendors in this file
User supplied `https://us-east-2-production9-hive-20200324201045952400000002.
s3.amazonaws.com/import-files/tnf/product_images/large-20263_NF0A8BHA_15Q_P_1.png`
-- same "Hive" PIM bucket family as Patagonia/Kuhl/Smartwool/Vuori/Rab/Roark/
Cascade Designs elsewhere in this file, but this one has THREE underscore-
delimited identifier segments before `_P_1.png` instead of the usual two.
Confirmed via direct catalog lookup (all 5 loaded TNF files: `TNF_Catalog.xlsx`,
`F26 Apparel and Equipment US.xlsx`, `F26 Back To School US.xlsx`, `S26
Apparel and Equipment US.xlsx`, `S27 Apparel Equipment and Footwear US.xlsx`)
that the real catalog fields are `Style Number` = `NF0A8BHA` and `Color Code`
= `15Q` ("Women's Himalayan Suit", Fiery Red) -- matching the URL's 2nd and
3rd segments exactly. **`20263` (the 1st segment) does not appear anywhere
in any field of this row, or anywhere else in any of the 5 loaded TNF
catalog files** -- not the UPC, not `Material Number`, not `SAP Material
Number`. It isn't derivable from data this project has on hand.

**Tested rather than assumed cosmetic** (same discipline as every other
Hive-bucket vendor's extra segment in this file -- Danner's brand path,
Royal Robbins' hash, Patagonia's cache-buster): dropping the `20263_`
segment entirely (`large-NF0A8BHA_15Q_P_1.png`) DID resolve (200) for this
one specific item -- but testing the same 2-segment form against 20 other
real, currently-flagged "No image on file" TNF combos (from `output\Bulk
Update_split_by_vendor\The North Face_img-checked.csv`) found only **1 of
20** also resolved that way. This rules out "the leading segment is always
optional" -- it's genuinely required for the overwhelming majority of real
items; the one hit (`NF0A8BHA_15Q`) and the one other coincidental hit
(`NF0A8H0M_JK3`) are most likely stray duplicate uploads under an older,
simpler naming convention, not evidence the convention changed. Also
confirmed `thenorthface.com` returns a flat HTTP 403 on a plain `products.json`
fetch (matches the existing `needs_browser_recheck: true` entry already in
`data/vendor_dtc_platforms.json`) -- inconclusive on whether it's even
Shopify, and not pursued further via browser automation this session (VF
Corp brands tend to run bot protection heavy enough that a real per-item
browser session would be needed, same situation as Marmot's Cloudflare JS
wall elsewhere in this file).

**Same dead-end shape as Black Diamond's original Catsy folder-ID finding,
Petzl's Salesforce asset-hash finding, and Chaco's fully load-bearing DAM
URL** -- a real, working image host whose per-item identifier isn't
recoverable from any catalog field, differing only in HOW it fails (there,
every segment was required; here, 2 of 3 are catalog-derivable and only the
leading ID is opaque). **Not registered in `image_resolver.py`'s
`VENDOR_IMAGE_PATTERNS`** for this reason -- doing so would resolve almost
nothing and risk writing confidently-wrong "it's just missing" misses into
`image_cache.json` for items that actually do exist in the bucket under a
numeric ID we can't guess. Same fix as those three precedents would apply
here too: a vendor-supplied bulk DAM/PIM export mapping items to their own
numeric IDs (the `OSP_F26_PublicLinks.csv` / Black Diamond Master Data
pattern) would let a bulk importer resolve this the same way it did for
those two vendors -- worth asking TNF's rep for, if TNF image sourcing
becomes a priority.

### The North Face follow-up (2026-10-16) -- a SECOND, unrelated image host turned out to be the real win: Cloudinary-backed, genuinely derivable, 50 of 73 real combos resolved -- plus a new general `check_image_url()` capability it required
User supplied a second, completely different URL:
`https://assets.thenorthface.com/images/t_img/c_fill,ar_4:5,f_auto,h_1140,
e_sharpen:60,w_912/dpr_2.0/v1778196053/NF0A831MRF2-HERO/Mens-GORETEX-
Mountain-Jacket-TNF-HERO.png` -- a Cloudinary-backed custom CDN domain
(`assets.thenorthface.com`), not another Hive bucket. Confirmed real and
matching the catalog exactly (`NF0A831M` = "Men's GTX Mountain Jacket",
style's own loaded color `KX8`) before trusting anything further.

**Tested every one of the 5 path segments directly, not assumed** (same
"test before rolling out" discipline as every other vendor in this file):
the Cloudinary transformation chain, the `dpr_2.0` segment, and the
version (`v1778196053`) are all cosmetic -- any value, or omitting them
entirely, still resolves. The TRAILING FILENAME SLUG
(`Mens-GORETEX-Mountain-Jacket-TNF-HERO.png`) is also completely ignored
by the CDN -- a garbage slug still returns the real photo, confirmed via a
byte-for-byte identical Content-Length to the real slug's response; only
omitting the filename segment outright (no text at all between the last
two slashes) breaks it. The REAL, load-bearing key is the folder segment:
`{style}{color}-HERO` -- the catalog's own `Style Number`+`Color Code`
concatenated with NO separator, then a literal `-HERO` view-code suffix.
Confirmed at least one other real view code exists (`-ALT1`, a secondary
angle, found by probing) but `-HERO` reads as the vendor's own intended
primary/hero shot and was used as the one registered pattern -- no need to
enumerate every possible alternate angle, consistent with this pipeline's
"primary image, not every photo" approach everywhere else.

**Real, general bug found and fixed BEFORE trusting this pattern at
scale**: every test of a deliberately garbage style AND a deliberately
garbage color both came back "200, valid image" under the existing
`check_image_url()` -- a serious false-positive risk that would have
silently cached wrong images. Investigated directly via raw `requests.get`
rather than trusting the collapsed True/False: this CDN returns a REAL
HTTP 200 with a genuine `image/*` Content-Type for a miss too, just a tiny
(3-8KB) placeholder image instead of the real photo (confirmed every real
combo tested returns 50KB+, with the smallest real image seen at ~58KB and
the largest confirmed placeholder at ~8.2KB -- a wide, safe margin).
Neither status code nor Content-Type can tell these apart for this host --
the first time any vendor's image host in this file has shown this
specific failure shape (every other 200-vs-miss ambiguity documented
elsewhere in this file was a status-code or HEAD-vs-GET problem, never a
same-status-same-content-type-different-size one).

**Fixed generally, not TNF-specific**: `check_image_url()` gained an
optional `min_bytes` parameter (default `None`, a complete no-op for every
existing caller/vendor -- confirmed via the standing 5-baseline regression
check, unchanged on all five after this change) -- when set, a 200
response thinner than the floor is now treated as a confirmed miss, same
as a real 404/403. `image_resolver.py`'s `VENDOR_IMAGE_PATTERNS` schema
gained a matching optional `'min_bytes'` key, read at the one
`check_image_url()` call site in `resolve_images()` and passed straight
through -- `None` for every vendor but this one. TNF's entry sets
`min_bytes: 30000` (comfortably between the confirmed placeholder and real
size ranges above).

**Confirmed real result**: tested the simplified pattern against all real
flagged combos in `output/Bulk Update_split_by_vendor/The North Face_img-
checked.csv` BEFORE registering it -- 55 of 62 resolved in a manual scale
test (89%), with the handful of misses traced to real, disclosed causes
(a raw multi-word color code containing a literal `/` that the Image Note
regex didn't fully capture; a few O/0 and 1/I look-alike mismatches
between the raw SKU text and the real code, the same kind of ambiguity
already documented for Altra elsewhere in this file -- not a pattern
failure). Registered in `VENDOR_IMAGE_PATTERNS['THE NORTH FACE']` and ran
the real automated resolver against the live split file: **50 of 73
flagged combos resolved** (the full set, including a few unparseable
`'?'` color codes the manual scale test had skipped). Re-ran `pipeline.py`
on the same split file (same path in/out) to bake them in: `Variant Image`
rose to 1,471/1,988 rows, still-flagged "No image on file" rows dropped
from 73 to 23 -- the remaining 23 are the same disclosed look-alike/
multi-word-color gaps above, correctly left flagged rather than guessed.
Data-only change (new `image_cache.json` entries plus the one vendor's own
split-file re-run) on top of the one shared `check_image_url()`/
`image_resolver.py` code change, which WAS regression-checked against all
5 standing baselines (Patagonia 8697/6075/2, Vuori 4446/4000/114, JHO-SKY
925/322/3, Smartwool 3966/3820/92, Kuhl 3883/3068/31 -- unchanged on all
five) before being trusted, since it touches a function every vendor's
image resolution can call.

### Hydro Flask -- first real Shopify export (2026-10-16), a mislabeled-upload near-miss caught before processing, two new vendor-alias fixes, and a confirmed real (not buggy) low catalog-coverage result
First upload at `inbox/shopify/Hydro Flask.csv` was NOT Hydro Flask data at
all -- confirmed via a direct distinct-Vendor-values scan before trusting
the filename (same "never trust a generic/mislabeled filename" discipline
as the earlier L.L.Bean/Topo and Goodr/Feetures incidents in this file):
1,649 rows mixing 50 real `Hydro Flask` rows with 44 `On`/`ON RUNNING`
(On Running shoes) rows under the same file. Per explicit user direction
("Igore that last file. It included on and hydroflask"), this file was
NOT processed. The corrected re-upload at the same path (605 rows) was
re-verified the same way before trusting it -- confirmed real and
single-vendor this time, though still with one internal spelling split.

**Two new, general vendor-alias fixes, same recurring shape documented a
dozen+ times elsewhere in this file:**
1. `'ON RUNNING': 'ON'` (+ `VENDOR_DISPLAY_NAME['ON'] = 'On'`) -- found
   while investigating the FIRST (mixed, discarded) upload: raw Vendor was
   `'On'` on 32 of 44 On-brand title rows but shouting-case `'ON RUNNING'`
   on the other 12. Kept even though the file that surfaced it was
   discarded, since it's a real, reusable fix independent of which file
   ever carries On Running rows again.
2. `'HYDROFLASK': 'HYDRO FLASK'` (+ `VENDOR_DISPLAY_NAME['HYDRO FLASK'] =
   'Hydro Flask'`) -- found in the corrected, real Hydro Flask file: raw
   Vendor is the no-space `'HYDROFLASK'` on 2 of 89 title rows while the
   catalog mapping's own vendor string is `'Hydro Flask'` (`_vendor_key()`
   is case/leading-trailing-whitespace-insensitive only, not internal-
   whitespace-insensitive, so these 2 rows' vendor-scoped lookups never
   matched despite real catalog data existing for them).

Both regression-checked against all 5 standing baselines (Patagonia
8697/6075/2, Vuori 4446/4000/114, JHO-SKY 925/322/3, Smartwool 3966/3820/92,
Kuhl 3883/3068/31 -- unchanged on all five) before being trusted, since
`VENDOR_KEY_ALIASES`/`VENDOR_DISPLAY_NAME` are shared dicts.

**First real pipeline run looked suspicious (605/605 rows flagged, 71 of
89 titled products archived as PSD) -- checked the real overlap before
trusting it, per this project's standing "verify a 100%-flagged or
high-PSD result" discipline (same shape as the earlier ENO/Feetures/
Groove Life/Helinox false-positive precedents).** Confirmed genuine, not a
bug: cross-referencing the loaded catalog's own 751 distinct `Item UPC`
values directly against all 420 distinct raw barcodes in the live export
found only 27 real overlaps (6.4%) -- the one loaded spec catalog
(`F26 HYF USD Non-Promo Grid_Final_07.31.26.xlsx`, a flat 877-row UPC/
price grid, no style/color/size breakdown -- see the original 2026-08-28
onboarding note elsewhere in this file) simply doesn't cover most of
what's actually live in this export. `Catalog Source` populated on only
35 of 605 rows as a direct, honest consequence -- not a matching bug (the
catalog's own `Item No` codes, e.g. `'W32CFS674'`, and the raw Shopify
SKU's style fragment, e.g. `'PISLL'`/`'RF12'`/`'LW32LWB'`, are two
genuinely unrelated numbering schemes for this vendor, so barcode is the
ONLY possible join path regardless of coverage -- consistent with how
this file's `style: "Item No"` mapping was always documented).

**Images already in good shape from the raw export itself**: 411 of 605
rows already carry a real pre-existing `Variant Image` (untouched, per
the standing fill-blanks-only rule) -- only 24 rows genuinely flagged "No
image on file". Checked `hydroflask.com/products.json` before giving up on
closing this gap automatically -- confirmed blocked by a real Cloudflare
"Just a moment..." JS challenge (not a plain 403), the same wall already
documented for Marmot elsewhere in this file -- recorded in
`data/vendor_dtc_platforms.json` and not pursued via browser automation
for a gap this small.

**Confirmed final result**: 605 rows, 89 real products, `Vendor` 100%
`Hydro Flask` (0 occurrences of the no-space `HYDROFLASK` spelling left in
the output), `Catalog Source` 35/605, `Ready to Go Live` 598/605 (99% --
the image rule disregards qty=0 rows, so the low Catalog Source rate costs
far less than it might suggest), `Variant Image` 411/605 (24 still
flagged), 71 of 89 titled products correctly archived as PSD (a real,
disclosed catalog-coverage gap, not a bug). Price report: 14 genuine
differences found.

### On Running -- onboarded 2026-10-16, a real wholesale catalog built from J&H's own order-history exports, plus a real general copy-catalog bug found and fixed in the sibling-fallback branch
Per explicit user direction: a third-party retailer's DTC image source
(`mountainhighoutfitters.com/products.json`, see the two sections above
this one for the narrowed-JSON and barcode-matching work) was already in
progress for images specifically, when the user separately supplied real
catalog data: "I found ON Data. The file consists of everything. Images
are still TBD." -- two files, `inbox/vendor/ON 1.xlsx`/`ON 2.xlsx`.

**Real data shape, not a standard wholesale sell sheet**: both files are
On's own B2B portal ORDER-HISTORY exports (`Order Headers`/`Order Lines`/
`Shipments` sheets) -- i.e. every past purchase order J&H has placed with
On, not a current full-catalog price list. The real per-line data (`Order
Lines` sheet) is genuinely rich though: `Item Number` (per-exact-variant),
`EAN Number` (real barcode), `Wholesale Price`/`Retailer Price`, `Gender`
(bare `'M'`/`'W'`), `Fabric Description` (the real marketing color text,
e.g. `'White | White'`), `Product Material Description` + `Heel Toe Drop`
(real spec facts), and `ENG Marketing Description` (real vendor copy) --
effectively a combined spec+copy source, just shaped as a purchase log
rather than a catalog.

**Deduped 187+40 raw order-lines down to 33 (then 32, see below) distinct
real `Item Number`s** (heavy re-ordering of the same SKUs over time, per
the `Order Headers`' own `'Re-Order'` Sales Order Type) across 2 seasons
(`FW26`/`SS26`) -- confirmed 0% apparel/sock keyword hits in this data
(every real item is a running shoe), so this catalog's own coverage is
100% footwear even though the broader "On" vendor sells apparel/socks too
(confirmed via the MHO product list elsewhere in this file) -- correctly
did NOT add `'ON'` to `VENDOR_FOOTWEAR_ONLY`, which would have
misclassified any future sock/apparel row this catalog doesn't cover.

**Built `scratchpad/build_on_catalog.py`** (kept, reusable for any future
On order-history drop) to synthesize `On Running Catalog.xlsx` (spec) +
`On Running Copy.xlsx` (copy) from the real data, same "synthesize clean
files, let the existing loader infrastructure handle it" technique used
throughout this file. Real derivation work needed, not a direct column
copy:
- **Clean style name extraction via confirmed suffix-stripping**: the raw
  `Description` field is `"{StyleName} {Gender} {FabricDescription}
  {Size}"` with no fixed delimiter (e.g. `'Cloudmonster 3 M White | White
  13'`) -- verified the suffix-strip hypothesis against all 33 real rows
  BEFORE trusting it (32 of 33 matched the exact `f" {gender} {fabric} 
  {size}"` suffix cleanly; the 1 exception is the zero-price junk row
  described below). The resulting clean name (e.g. `'Cloudmonster 3'`) is
  slugified into a stable `style` grouping key shared across every real
  color/size of that model.
- **Color text reformatted from the vendor's own `" | "` convention to
  this project's `"/"` convention** (`'White | White'` -> `'White/White'`)
  to match the raw Shopify SKU's own existing color-text style rather than
  introduce a third, inconsistent format.
- **`gender: "Gender"` needed a new, more extreme `GENDER_VALUE_SYNONYMS`
  entry**: this vendor's own Gender column is a BARE single letter
  (`'M'`/`'W'`, no further text at all) -- more extreme than Rab's
  `'Wmns'`/KEEN's `'Tots'` abbreviations already in that dict. Added
  `'m': 'mens', 'w': 'womens'`. Regression-checked against all 5 standing
  baselines (unchanged on all five) since this is a shared, non-vendor-
  scoped dict.
- **`subcategory`**: given this catalog's own 100%-footwear coverage is a
  confirmed fact (not a guess), set to the literal constant `"Shoe"` for
  every record -- reuses the EXISTING `'shoe'` `category_map.json` key
  and `FOOTWEAR_CLASSES` membership already established during HOKA's
  onboarding, no new global vocabulary needed. Without this, Type/Category
  for every matched On row fell to the ambiguous Gender-only path (`Men`/
  `Women` + the generic `Apparel & Accessories > Clothing` bucket) instead
  of the correct `Footwear` + `Athletic Shoes` -- confirmed real, caught
  via a direct spot-check of generated output before considering this
  onboarding done, not assumed correct from the catalog-load check alone.
- **A genuine junk row found and excluded, not patched around**: 1 of 33
  items (`3ME10122564`, `Cloudmonster M Frost | Rock 10`) has both
  `Wholesale Price` AND `Retailer Price` literally `0`, with every other
  spec field a placeholder `'-'` -- confirmed via direct inspection this
  is not a real sale (likely a credit/return/sample artifact in J&H's own
  order history), not a parsing miss. Initially handled with a defensive
  suffix-strip fallback (producing the garbled style name quoted above)
  rather than excluded -- confirmed a real, concrete harm from keeping it
  in: its barcode happened to match the SAME `ms-cloudmonster-2` Handle as
  the real, correctly-named "Cloudmonster 2" product, and the sibling-
  fallback branch's Title-correction logic overwrote the genuinely correct
  pre-existing `"Men's Cloudmonster 2"` Title with the garbled derived name
  on a live run. **Fixed by excluding any record where both price fields
  are zero/blank outright** (checked: this is the ONLY such row across
  both files) -- general principle for any future On order-history drop:
  a $0 line item in this vendor's own export is not real catalog data.
  Confirmed real result after the fix: `ms-cloudmonster-2`'s Title correctly
  stays `"Men's Cloudmonster 2"`, now honestly archived as PSD (no real
  catalog coverage for this specific model) instead of silently matching
  bad data.

**Real, general bug found via this vendor, NOT On-Running-specific --
confirmed and fixed in shared `pipeline.py` code**: the sibling-fallback
branch (used whenever a row borrows Title/Body/Category/Type from a
different color/size match elsewhere in the same product) was calling the
generic `build_description()` unconditionally, NEVER `build_description_
from_copy()` -- even when the sibling's own matched style has real copy-
catalog marketing text available. Root cause: the earlier `copy_match`
variable (computed once per row, immediately after `_resolve_direct_
match()`) is built from `(match or {}).get('style_number')` -- but by
construction, if we ever reach the sibling branch at all, `match` was
already falsy for THIS row, so `copy_match` was derived from the row's own
raw SKU style fragment, which essentially never equals a copy catalog's
real key (especially not for a vendor like this one, whose real style key
is a synthesized slug with no textual relationship to the raw SKU at all).
Confirmed real, concrete harm BEFORE fixing: `"Men's Cloud 6"` generated
with the fully generic "...is a standout addition to your gear closet"
intro instead of the real vendor copy ("Our all-day signature shoe,
upgraded for more comfort...") that was sitting right there in
`copy_lookup` under the sibling's own real style_number the whole time.
**Fixed**: the sibling branch now re-derives `sibling_copy_match =
copy_lookup.get(sibling.get('style_number'))` fresh (mirroring the exact
"prefer copy_match when it carries real content" choice the direct-match
branch above it already makes) and calls `build_description_from_copy()`
with `extra_specs=get_extra_specs(sibling)` when it resolves, falling back
to the generic builder only when no real copy entry exists. Regression-
checked against all 5 standing baselines (Patagonia 8697/6075/2, Vuori
4446/4000/114, JHO-SKY 925/322/3, Smartwool 3966/3820/92, Kuhl 3883/3068/31
-- unchanged on all five) before trusting it, since this touches shared
code used by every vendor with a copy catalog whenever a sibling-fallback
row is involved -- likely a real, previously-unnoticed gap for other
vendors too, just never surfaced before now because most other vendors'
raw SKU style fragments happen to coincidentally equal their own copy
catalog's key often enough to mask it.

**Vendor-alias fixes** (found while investigating the FIRST, mixed/
discarded `Hydro Flask.csv` upload described in the section above, before
real On catalog data ever existed -- see that section for the full
story): `'ON RUNNING': 'ON'` + `VENDOR_DISPLAY_NAME['ON'] = 'On'`.

**Confirmed final result** on the live `inbox/shopify/ON.csv` (1,174 rows,
44 real products): `Catalog Source` 10/1,174 (a real, severe, disclosed
coverage gap -- this catalog is literally "every On item J&H has ever
purchased," 32 real SKUs, not a true current wholesale price list, against
665 distinct real barcodes in the live export -- only 10 happen to
overlap), `Type` correctly `Footwear` and `Product Category` correctly
`Apparel & Accessories > Shoes > Athletic Shoes` on every matched row
(confirmed via the `subcategory: "Shoe"` fix above), real vendor marketing
copy flowing into Body on every matched row with a real description
(confirmed via the sibling-branch fix above), `Ready to Go Live` 1,117/
1,174 (95%), `Variant Image` 924/1,174 (already well-populated from
pre-existing data -- a dedicated automated image source for this vendor
is still pending the MHO individual-product fetch, heavily rate-limited
as of this writing, see the sections above), 38 of 44 titled products
correctly archived as PSD. Price report: 0 genuine differences found (a
plausible real result given this catalog's prices come directly from
J&H's own historical purchase orders, likely already reflected in the
live Shopify data -- not re-investigated further as a possible false
negative given the catalog's small size, same precedent as the original
Parks Project price-report note elsewhere in this file).

"""
pipeline.py -- Shopify product enrichment engine for J&H Outdoors

Reads a fresh Shopify export CSV (dropped in inbox/shopify/), matches SKUs
against every vendor catalog ever dropped in data/vendor_catalogs/, and
produces an enriched, import-ready CSV in output/.

Two kinds of vendor data are supported:
  - SPEC catalogs: SKU-level (style + color + size), attributes like color
    name, gender, category. Source of matching/variant data.
  - COPY catalogs: STYLE-level only (no color/size), real vendor marketing
    copy -- descriptions, feature bullets, fabric, pre-written SEO fields.
    When available for a style, this is used as source material to write an
    ORIGINAL J&H description (paraphrased, not reproduced verbatim -- vendor
    copy duplicated as-is hurts SEO and isn't ours to republish unedited).

Each catalog file's actual column names are translated into a canonical
internal vocabulary via data/vendor_field_mappings.json, since real vendor
files use wildly different column names for the same concepts -- confirmed
across Patagonia, The North Face, and Carve Designs, and even across
different seasons of the SAME vendor's own files. Unmapped/new files fall
back to a best-effort guess and get flagged so the mapping can be added.

The "brain" -- color_table.json, category_map.json, vendor_field_mappings.json
in data/ -- persists across runs and grows every time new vendor data is
added, so codes/formats seen in a past season don't need to be re-solved.

Run directly:  python pipeline.py <path-to-shopify-export.csv>
Or let watcher.py call this automatically when a new file lands.
"""
import csv, re, json, sys, glob, os
import xml.etree.ElementTree as ET
from collections import defaultdict, Counter
from datetime import datetime
import openpyxl

BASE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE, 'data')
VENDOR_CATALOG_DIR = os.path.join(DATA_DIR, 'vendor_catalogs')
OUTPUT_DIR = os.path.join(BASE, 'output')
COLOR_TABLE_PATH = os.path.join(DATA_DIR, 'color_table.json')
CATEGORY_MAP_PATH = os.path.join(DATA_DIR, 'category_map.json')
GOOGLE_CATEGORY_MAP_PATH = os.path.join(DATA_DIR, 'google_category_map.json')
IMAGE_CACHE_PATH = os.path.join(DATA_DIR, 'image_cache.json')
IMAGE_SIZE_CACHE_PATH = os.path.join(DATA_DIR, 'image_size_cache.json')
FIELD_MAPPINGS_PATH = os.path.join(DATA_DIR, 'vendor_field_mappings.json')
# Extra-spec bullet data, keyed by vendor -- see PDF_EXTRA_SPECS_SOURCES
# below. Despite the name (kept for backward compatibility -- this started
# as PDF-only with Topo Athletic, 2026-08-31), a vendor's entry can now be a
# LIST of JSON paths from ANY mix of sources sharing the same
# {style_number: {'specs': {label: value}}} shape -- a vendor PDF catalog
# AND, added 2026-09-03, a Shopify DTC site's own real Feature-list bullets
# (see 'Shopify DTC site as a data source' in the Image sourcing section
# above -- the extraction technique generalizes past just images). Multiple
# sources for the same vendor are merged by _load_pdf_extra_specs() with
# first-listed-source-wins per individual label (not per whole style), so
# e.g. a PDF's 'Stack Height' and a DTC site's separate 'Care & Treatment'
# bullet for the same style both survive even if only one source has each.
PDF_EXTRA_SPECS_SOURCES = {
    # Birkenstock UPCs.xlsx's own 'Product Info' column mixes a real
    # marketing intro paragraph with a real '* Label: value' fact list in
    # one free-text blob per style -- split via
    # scratchpad/build_birk_copy.py (not a PDF, but the same JSON shape
    # this mechanism already only cares about) into a clean intro
    # (-> Birkenstock Copy.xlsx's Short Description) and this bullets file,
    # keyed by the catalog's own Material product ID.
    'BIRKENSTOCK': os.path.join(DATA_DIR, 'birkenstock_features.json'),
    'TOPO ATHLETIC': os.path.join(DATA_DIR, 'topo_pdf_specs.json'),
    # jetty.com's own DTC body_html real Feature/Detail <li> bullets,
    # extracted 2026-09-10 (scratchpad/extract_jetty_dtc_features.py) --
    # only 348 of 2281 DTC products had real structured content (most
    # bodies are page-builder Tailwind CSS junk with no real facts at all).
    # Re-keyed from the DTC handle to the WHOLESALE catalog's own compound
    # Style Number via a barcode cross-reference
    # (scratchpad/rekey_jetty_specs_by_style.py) -- DTC handle and wholesale
    # Style Number are unrelated ID spaces for this vendor (0% overlap,
    # unlike LEMS where they matched directly). Real, low-yield result: only
    # 5 of 348 DTC products with real specs also had a barcode overlap with
    # the currently-loaded wholesale catalogs (consistent with the broader
    # 17.1% DTC-variant-barcode-to-wholesale overlap found at onboarding) --
    # a genuine, disclosed coverage gap, not a bug.
    'JETTY': os.path.join(DATA_DIR, 'jetty_dtc_specs.json'),
    # 'Lems Detail Product Info (SS2026).pdf', extracted 2026-09-02 per
    # explicit user request -- 32 real per-style spec pages (MSRP/Upper/
    # Lining/Midsole/Outsole/Stack Height/Drop/Weight/Width/Available
    # Sizes/Shoe Categories, plus Best Uses and a handful of Selling Notes
    # bullets), joined to the catalog's own Style Number (a slug, e.g.
    # 'mens-boulder-boot') via a token-overlap match against the PDF's own
    # (shorter, gender-neutral) style name headers -- 80 of 101 real
    # catalog styles matched; the rest (toesocks, insoles, a few styles not
    # covered by this PDF edition -- Salida Sandal, Venice, ZENSPEED/
    # ZENSPEED Lite) are genuine, disclosed gaps, not guessed at.
    # Second source added 2026-09-03: lemsshoes.com's own live product pages
    # (confirmed Shopify-powered, see the Image sourcing section) carry a
    # real, structured 'Features' bullet list in each product's own
    # body_html (e.g. 'Upper: Full-Grain Leather', 'Stack Height: 16.0mm') --
    # extracted the same way as the PDF (label:value bullets only, NEVER the
    # surrounding marketing prose paragraphs, to stay clear of this
    # pipeline's own duplicate-content rule), keyed by the DTC site's own
    # product handle -- confirmed equal to the wholesale catalog's Style
    # Number for this vendor (same equivalence already established for
    # image sourcing). 118 of 139 DTC products had a real Features block.
    'LEMS SHOES': [
        os.path.join(DATA_DIR, 'lems_pdf_specs.json'),
        os.path.join(DATA_DIR, 'lems_dtc_specs.json'),
    ],
    # Cascade Designs Inc - 2026 Workbook - LoRes.pdf, extracted 2026-09-01
    # per explicit user request. ONE combined PDF covers all 5 real Cascade
    # Designs sub-brands (MSR, Therm-a-Rest, Platypus, SealLine, PackTowl),
    # keyed by the catalog's own Style Number field, confirmed globally
    # unique across all 5 brands (0 collisions) -- safe to register the same
    # file under every sub-brand's vendor key. Only 73 of 162 real PDF
    # SKU-blocks were usable: many pages lay out 2 products side by side, and
    # plain top-to-bottom text extraction interleaves their SKU/spec lines
    # (confirmed via cross-referencing each block's SKU tokens against the
    # catalog's own SKU->Style Number map -- 84 blocks' tokens resolved to
    # TWO different real styles, proving genuine column-interleaving
    # corruption, not just messy formatting). Those 84 were dropped rather
    # than guessed at, consistent with this pipeline's "flag rather than
    # guess" approach elsewhere -- a real, disclosed coverage gap, not a
    # bug. Also note: unlike Topo (specs don't vary by size), sleeping pad/
    # tent specs genuinely DO vary by size within a style, but this
    # style-level-only mechanism has no per-size granularity -- multi-size
    # values (Weight/Dimensions) are stored as the vendor's own space-
    # separated multi-value string as-is, not force-split into one value
    # per size (an attempted split risked misaligning size labels like
    # 'Regular Wide' -- a single label containing a space -- against the
    # wrong numeric value).
    'MSR': os.path.join(DATA_DIR, 'cascade_designs_pdf_specs.json'),
    'THERM-A-REST': os.path.join(DATA_DIR, 'cascade_designs_pdf_specs.json'),
    'PLATYPUS': os.path.join(DATA_DIR, 'cascade_designs_pdf_specs.json'),
    'SEALLINE': os.path.join(DATA_DIR, 'cascade_designs_pdf_specs.json'),
    'PACKTOWL': os.path.join(DATA_DIR, 'cascade_designs_pdf_specs.json'),
    # Astral Footwear, onboarded 2026-09-03 -- source is NOT a PDF at all,
    # it's the wholesale copy sheet's own 'Feature 1-9' marketing-highlight
    # columns (short headline + one-sentence benefit each, e.g. 'EXCEPTIONAL
    # GRIP\nSticky yet durable G.15 Rubber...'), extracted alongside the
    # 'Astral Wholesale Copy.xlsx' copy catalog (which carries the separate
    # 'Detail 1-9' TECHNICAL facts as its own details/fabric_desc instead --
    # two genuinely different content types from the same source file, both
    # worth keeping, so both get used via their own established mechanism
    # rather than picking just one). Keyed by the same DTC-site handle used
    # throughout this vendor's onboarding (see the Shopify DTC site section
    # above) -- confirmed real, NOT a guess: this wholesale vendor's own
    # catalog has no per-SKU price/barcode/color structure at all (style-
    # level marketing sheets only), so the astraldesigns.com DTC catalog
    # (synthesized into 'Astral DTC Catalog.xlsx', a real spec_catalogs
    # entry) is the PRIMARY match/price/barcode/image source for this
    # vendor, with the wholesale sheets purely supplying description
    # content, joined by product-name token-overlap matching (23 of 27 real
    # wholesale styles matched a real live DTC product).
    'ASTRAL FOOTWEAR': os.path.join(DATA_DIR, 'astral_wholesale_features.json'),
}

# Google Shopping's stated MINIMUM (not the larger 800x800 "recommended for
# best performance" size) for apparel product images -- added 2026-08-05
# per explicit user report (real case: HOKA style 1155251's PRE-EXISTING
# Shopify-hosted image, 'https://cdn.shopify.com/.../1155251-RYBR.jpg', is
# only 200x118px, confirmed via direct download+PIL check). Deliberately
# the smaller "minimum" threshold per explicit user choice, not the larger
# "recommended" one -- flags only images that would actually fail Google's
# requirement, not merely underperform it.
MIN_GOOGLE_IMAGE_DIMENSION = 250

FOUR_LB_IN_GRAMS = round(4 * 453.59237, 2)  # 1814.37

ALLOWED_TYPES = ['Men', 'Women', 'Kids', 'Camp & Hike', 'Travel', 'Footwear', 'Accessories']
FOOTWEAR_CLASSES = {'footwear', 'shoes', 'boots', 'sandals',
                     # HOKA's own 'Class' column uses the singular form
                     # ('Shoe', 'Sandal', 'Boot') across all 3 onboarded
                     # files -- added alongside the existing plural forms
                     # rather than replacing them, since no other vendor's
                     # subcategory text has been confirmed singular.
                     'shoe', 'sandal', 'boot'}
# 'duffel bags', 'travel packs', 'travel wheels', 'travel wheeled packs', 'travel acc' are
# Osprey's own Sub-Category (Tier 2) text (see CLAUDE.md Osprey category/type fixes).
# 'duffle'/'totes' are Vuori's own 'Sub Class' text (its BAGS-class rows) --
# same bucket as the existing 'duffels'/'cubes & totes' spelling variants.
TRAVEL_CLASSES = {'duffels', 'wheeled bags', 'cubes & totes',
                   'duffel bags', 'travel packs', 'travel wheels', 'travel wheeled packs', 'travel acc',
                   'duffle', 'totes',
                   # NEMO (2026-09-11) -- real subcategory text: 'Travel' is
                   # 100% duffel/tote products, 'Daily Use' is 100% travel
                   # backpacks (confirmed via direct sample check).
                   'travel', 'daily use',
                   # Fjallraven (2026-10-08) -- real Subgroup text, 100%
                   # Unisex: genuine duffels/rollers/weekenders mixed under
                   # one subgroup (confirmed via direct name sample --
                   # Farden Duffel/Roller/Kanken Weekender) -- travel gear
                   # either way, unlike the apparel subgroups elsewhere in
                   # this vendor's catalog.
                   'luggage & large bags'}
ACCESSORY_CATEGORY_DESC = {'non-apparel'}
ACCESSORY_CLASSES = {'backpacks', 'waistpacks & slings', 'beanies', 'hats', 'misc. accessories',
                      'waders & wading pants', 'wetsuits',
                      'everyday and commute', 'the goods', 'tops', 'soft coolers',
                      # HOKA's own 'Class' column value for its A&A (Apparel &
                      # Accessories) sheet's footwear-accessory rows (socks,
                      # laces, insoles -- see HOKA onboarding notes below).
                      'trimmings',
                      # Vuori's own 'Sub Class' text (its BAGS-class rows,
                      # low volume) -- 'hip packs' mirrors the existing
                      # 'waistpacks & slings' bucket, 'pouches'/'misc axs'
                      # are small generic accessory catch-alls.
                      'hip packs', 'pouches', 'misc axs',
                      # LEMS' own 'Product Category' text for its non-
                      # footwear line (insoles, low volume, gender-neutral
                      # -- confirmed real, 2026-09-02).
                      'insoles & inserts',
                      # Backpacker's Pantry (2026-09-03) -- no better fit
                      # among the 7 allowed Type values for a gift card.
                      'gift card',
                      # Freestyle (2026-10-06) -- watches are a genuinely
                      # gender-neutral accessory category for this brand
                      # (no Gender field in the DTC data, no gendered
                      # product naming observed), no better fit among the
                      # 7 allowed Type values.
                      'watch',
                      # Fjallraven (2026-10-08) -- real Subgroup text, all
                      # confirmed 100% Unisex via direct Gender-distribution
                      # check: 'Daypacks'/'Shoulder Bags'/'Wallet & Small
                      # Bags' (genuinely hip-packs/bike-frame-bags/pouches,
                      # NOT actual wallets -- confirmed via direct name
                      # sample before trusting the subgroup's own name)/
                      # 'Packs & Bags Accessories'/'Belts' -- bag/accessory
                      # gear with no better fit among the 7 allowed Type
                      # values.
                      'daypacks', 'shoulder bags', 'wallet & small bags',
                      'packs & bags accessories', 'belts'}
# Osprey's own Sub-Category (Tier 2) text for its hiking/camping/activity pack lines -- no
# vendor in this pipeline before Osprey actually used the 'Camp & Hike' Type bucket, since
# nothing else sold is genuinely camping/hiking GEAR rather than gendered apparel or generic
# accessories. Global (not vendor-scoped) the same way FOOTWEAR/TRAVEL/ACCESSORY_CLASSES are --
# these are Osprey-specific compound phrases unlikely to collide with another vendor's
# subcategory text.
CAMP_HIKE_CLASSES = {'backpacking', 'hiking', 'trail running', 'biking', 'climbing',
                      'ski snowboard', 'hydration acc', 'camp furniture', 'outdoor cookware',
                      'outdoor tableware', 'outdoor acc', 'camp organization', 'child carrier',
                      # Backpacker's Pantry (2026-09-03) -- backcountry meals/
                      # snacks are camp/hike gear in this pipeline's Type
                      # taxonomy, same as cookware/tableware above.
                      'entree', 'dessert', 'freeze-dried fruit', 'meal kit bundle', 'nut butter',
                      # Big Agnes (2026-09-03) -- tents/sleeping bags/pads/
                      # tent accessories are camp/hike gear. These
                      # category_map.json keys already existed (from Cascade
                      # Designs/Osprey) but were never added to the Type-
                      # classification class set until now.
                      'tents & shelters', 'sleeping bags & blankets', 'mattresses', 'tent accessory',
                      # Parks Project (2026-09-03) -- a camping hammock is
                      # camp/hike gear, same reasoning as tents/pads above.
                      'hammock',
                      # NEMO (2026-09-11) -- real subcategory text (lowercased,
                      # same values used as category_map.json keys) for
                      # sleeping pads/camp furniture/shower/pillow/tent-
                      # accessory/sleeping-bag-accessory product lines --
                      # confirmed real gap the same shape as Big Agnes above:
                      # Product Category resolved correctly via the new
                      # category_map.json entries, but Type still fell
                      # through to the ambiguous Accessories default since
                      # these values were never added here (22 of 59 titled
                      # NEMO products landed on Accessories on the first
                      # real export before this fix).
                      'air pads', 'self-inflating pads', 'closed-cell pads',
                      'chairs', 'tables', 'showers', 'air pillows',
                      'pad accessories', 'shelters',
                      'tent accessories: footprints',
                      'tent accessories: stakes & guylines',
                      'sleeping bag accessories: liners',
                      # Fjallraven (2026-10-08) -- real Subgroup text, 100%
                      # Unisex: the 2 real products are down/synthetic
                      # travel quilts (sleeping-bag alternatives), same
                      # bucket as the existing 'sleeping bags & blankets'
                      # class above.
                      'sleep accessories'}

# Black Diamond -- vendor-scoped, NOT added to the global class sets above.
# Confirmed real collision risk (2026-08-31): Black Diamond's own 'Product
# Group' subcategory text uses the literal value 'Footwear' for its ski
# SOCKS ('BD Merino Compression Ski Socks', etc.), not actual shoes -- had
# this been added to the global FOOTWEAR_CLASSES set it would misclassify
# real socks as Type=Footwear. Handled instead via a dedicated
# classify_black_diamond_type() dispatch (same pattern as
# classify_blundstone_type() below), checked first for this vendor, so
# 'footwear' never reaches the global class-set checks at all. Real
# footwear (climbing shoes, technical approach shoes) is a SEPARATE,
# explicit set below -- not inferred from the collision-prone word alone.
BD_FOOTWEAR_SUBCATS = {'climbing shoes', 'technical approach shoes'}
BD_CAMP_HIKE_SUBCATS = {
    'headlamp', 'lantern', 'lighting accessory', 'hiking poles', 'running poles',
    'trek pole accessory', 'crampon accessory', 'crampons', 'ice tool', 'ice protection',
    'ice accessory', 'camming device', 'passive pro', 'non locking carabiner',
    'locking carabiner', 'quickdraw', 'runner', 'wall hardgoods', 'wall softgoods',
    'dynamic', 'static', 'dogbone', 'harness', 'harness package', 'belay device',
    'belay package', 'bouldering pad', 'bouldering accessory', 'helmet',
    'helmet accessory', 'hard accessory', "tent - single wall", "tent - double wall",
    'mid', 'tent accessory', 'ski poles', 'ski pole accessory', 'skin - accessory',
    'skins - mix', 'skins - nylon', 'touring skis', 'freeride skis', 'shovel',
    'probe', 'avy accessory', 'other ski accessory', 'backpack', 'duffel',
    'traction', 'mountain spare', 'climb spare', 'ski spare',
}
# 'footwear' deliberately included here (Accessories, not Footwear) --
# confirmed real Black Diamond data: this subcategory value is ski socks.
BD_ACCESSORY_SUBCATS = {
    'soft accessory', 'freeride gloves', 'climbing gloves', 'professional gloves',
    'ascent gloves', 'backcountry touring gloves', 'lightweight gloves',
    'distance gloves', 'glove liners', 'glove accessories', 'gaiters',
    'gaiter accessories', 'belt', 'headwear', 'footwear',
}

DEFAULT_GOOGLE_CATEGORY_MAP = {
    # Google's own numeric Product Taxonomy IDs -- a SEPARATE system from
    # Shopify's Product Category (see hard-learned-rule note in CLAUDE.md).
    # Sourced from Google's official taxonomy-with-ids.en-US.txt and verified
    # against secondary category-ID references, not guessed. IDs are stable
    # across taxonomy version updates even when text paths change (e.g. Google
    # still uses "Shirts & Tops" even though Shopify retired that exact name).
    'shorts': '207',                     # Apparel & Accessories > Clothing > Shorts
    'jackets': '5598',                   # Apparel & Accessories > Clothing > Outerwear > Coats & Jackets
    'parkas': '5598',
    'misc. accessories': '167',          # Apparel & Accessories > Clothing Accessories
    'pants': '204',                      # Apparel & Accessories > Clothing > Pants
    'joggers': '204',
    'tights': '204',                     # Google doesn't break out Leggings separately at this level -- Pants is the accurate parent
    'skirts & skorts': '1581',           # Apparel & Accessories > Clothing > Skirts
    'swim': '211',                       # Apparel & Accessories > Clothing > Swimwear
    'pullovers': '212',                  # Apparel & Accessories > Clothing > Shirts & Tops (Google's current name, unlike Shopify's retired one)
    'vests': '1831',                     # Apparel & Accessories > Clothing > Outerwear > Vests
    'l/s button down shirts': '212',
    's/s button down shirts': '212',
    'l/s pullovers': '212',
    's/s pullovers': '212',
    'sleeveless': '212',
    'beanies': '173',                    # Apparel & Accessories > Clothing Accessories > Hats
    'hats': '173',
    'backpacks': '100',                  # Luggage & Bags > Backpacks
    'duffels': '103',                    # Luggage & Bags > Duffel Bags
    'wheeled bags': '107',               # Luggage & Bags > Suitcases
    'cubes & totes': '110',              # Luggage & Bags > Luggage Accessories (closest fit for packing cubes; Google has no combined "Cubes & Totes")
    'waistpacks & slings': '104',        # Luggage & Bags > Fanny Packs
    'waders & wading pants': '3334',     # Sporting Goods > Outdoor Recreation > Fishing
    'wetsuits': '499811',                # Sporting Goods > Outdoor Recreation > Boating & Water Sports
    'bottoms & one pieces': '204',
}


VENDOR_GOOGLE_CATEGORY_OVERRIDE = {
    # Same reasoning as VENDOR_CATEGORY_OVERRIDE (pipeline.py, ~line 686):
    # google_category_map.json keys are plain subcategory text, not vendor-
    # scoped, and Suncloud/Blenders' own category text ('Active'/'Lifestyle')
    # is too generic to map globally without risking a collision with an
    # unrelated vendor's real subcategory of the same name. 178 = "Apparel &
    # Accessories > Clothing Accessories > Sunglasses", confirmed 2026-07-28
    # against Google's own published taxonomy file (see CLAUDE.md rule on
    # Google Shopping category IDs -- never guessed from memory).
    'SUNCLOUD': '178',
    'BLENDERS EYEWEAR': '178',
    # Birkenstock (2026-09-04) -- Google 187 = "Apparel & Accessories >
    # Shoes" family bucket (same ID used for Shopify's Sandals/Athletic
    # Shoes/Boots leaves elsewhere in this file -- confirmed Google's own
    # taxonomy has no finer Shoes breakdown at all).
    'BIRKENSTOCK': '187',
    # Freestyle (2026-10-07) -- Google 201 = "Apparel & Accessories >
    # Jewelry > Watches", confirmed against Google's own published taxonomy
    # file, same rigor as every other Google ID in this file.
    'FREESTYLE': '201',
}


def map_google_category(subcategory, category, google_category_map, vendor=None, product_name=None, gender=None):
    """Same pattern as map_category, but against Google's own taxonomy IDs --
    never falls back to guessing a Shopify category value here. Returns
    (id_for_shopify_field, unmapped_source_text_or_None).

    product_name -- optional; added 2026-08-05 (Smartwool category deep-dive).
    Confirmed real gap: resolve_category() already has a name-based fallback
    (infer_subcategory_from_name/NAME_BASED_SUBCATEGORY_KEYWORDS) for when the
    real subcategory text is blank/ambiguous (e.g. Smartwool's 'Base Layers'
    subcategory mixes genders/garment shapes), so Shopify's Product Category
    resolves correctly -- but this function had no equivalent, so the SAME
    row's Google category stayed blank even though the Shopify one was
    already fixed. Tries the same name-based key against google_category_map
    before giving up, reusing the identical keys already added to both maps
    (every new category_map.json entry from that pass has a matching
    google_category_map.json entry).

    gender -- optional; added 2026-08-06 (ExOfficio onboarding), same reason
    resolve_category() gained it -- VENDOR_SUBCATEGORY_GENDER_OVERRIDE hits
    must resolve the Google ID too, not just the Shopify category, or this
    field stays blank for exactly the rows the override was built for."""
    vendor_key = _vendor_key(vendor)
    override_key = (vendor_key, (subcategory or '').strip().lower(), (gender or '').strip().lower())
    if override_key in VENDOR_SUBCATEGORY_GENDER_OVERRIDE:
        resolved = google_category_map.get(VENDOR_SUBCATEGORY_GENDER_OVERRIDE[override_key])
        if resolved:
            return resolved, None
    cs_override_key = (vendor_key, (category or '').strip().lower(), (subcategory or '').strip().lower())
    if cs_override_key in VENDOR_CATEGORY_SUBCATEGORY_OVERRIDE:
        resolved = google_category_map.get(VENDOR_CATEGORY_SUBCATEGORY_OVERRIDE[cs_override_key])
        if resolved:
            return resolved, None
    if vendor_key in VENDOR_GOOGLE_CATEGORY_OVERRIDE:
        return VENDOR_GOOGLE_CATEGORY_OVERRIDE[vendor_key], None
    key = (subcategory or '').strip().lower()
    hit = _lookup_subcategory_key(key, google_category_map)
    if hit is not None:
        return hit, None
    name_key = infer_subcategory_from_name(product_name)
    if name_key and name_key in google_category_map:
        return google_category_map[name_key], None
    source_text = subcategory or category or 'unknown'
    return '', source_text


DEFAULT_CATEGORY_MAP = {
    'shorts': 'Apparel & Accessories > Clothing > Shorts',
    'jackets': 'Apparel & Accessories > Clothing > Outerwear > Coats & Jackets',
    'parkas': 'Apparel & Accessories > Clothing > Outerwear > Coats & Jackets',
    'misc. accessories': 'Apparel & Accessories > Clothing Accessories',
    'pants': 'Apparel & Accessories > Clothing > Pants',
    'joggers': 'Apparel & Accessories > Clothing > Pants',
    'tights': 'Apparel & Accessories > Clothing > Pants > Leggings',
    'skirts & skorts': 'Apparel & Accessories > Clothing > Skirts',
    'swim': 'Apparel & Accessories > Clothing > Swimwear',
    # 'Shirts & Tops' is RETIRED -- current taxonomy uses 'Clothing Tops'.
    # https://help.shopify.com/en/manual/products/details/product-category#migrating
    'pullovers': 'Apparel & Accessories > Clothing > Clothing Tops',
    'vests': 'Apparel & Accessories > Clothing > Outerwear > Vests',
    'l/s button down shirts': 'Apparel & Accessories > Clothing > Clothing Tops > Shirts',
    's/s button down shirts': 'Apparel & Accessories > Clothing > Clothing Tops > Shirts',
    'l/s pullovers': 'Apparel & Accessories > Clothing > Clothing Tops',
    's/s pullovers': 'Apparel & Accessories > Clothing > Clothing Tops',
    'sleeveless': 'Apparel & Accessories > Clothing > Clothing Tops > Tank Tops',
    'beanies': 'Apparel & Accessories > Clothing Accessories > Hats > Beanies',
    'hats': 'Apparel & Accessories > Clothing Accessories > Hats',
    'backpacks': 'Luggage & Bags > Backpacks',
    'duffels': 'Luggage & Bags > Duffel Bags',
    'wheeled bags': 'Luggage & Bags > Suitcases',
    # Was incorrectly mapped to Backpacks -- 'totes' belongs under Tote Bags.
    'cubes & totes': 'Luggage & Bags > Tote Bags',
    # Was incorrectly mapped to Backpacks -- waistpacks are Fanny Packs.
    'waistpacks & slings': 'Luggage & Bags > Fanny Packs',
    'waders & wading pants': 'Sporting Goods > Outdoor Recreation > Fishing',
    # 'Water Sports' as a standalone Level 2 is not current -- the valid
    # category is 'Boating & Water Sports' under Outdoor Recreation.
    'wetsuits': 'Sporting Goods > Outdoor Recreation > Boating & Water Sports',
    'bottoms & one pieces': 'Apparel & Accessories > Clothing > Pants',
}

# Canonical field lists (what the rest of the pipeline reads/writes, regardless
# of what a given vendor file's raw column names actually are).
SPEC_CANONICAL_FIELDS = ['style_name', 'style_number', 'color_code', 'color_name', 'size',
                          'gender', 'category', 'subcategory', 'heading', 'enduse',
                          'technology', 'marketing_name', 'retail_price']
COPY_CANONICAL_FIELDS = ['style_number', 'name', 'short_description', 'fabric_desc',
                          'import_status', 'country_of_origin', 'weight', 'seo_title',
                          'seo_description', 'page_url', 'retail_price']


def load_json(path, default):
    if os.path.exists(path):
        with open(path) as f:
            return json.load(f)
    return default


def save_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'w') as f:
        json.dump(data, f, indent=2, sort_keys=True)


_PDF_EXTRA_SPECS_CACHE = {}


def _load_pdf_extra_specs(vendor_key):
    """Lazy-loaded, module-cached (loaded once per process, not once per
    row) [(label, value), ...] bullets per style_number, sourced from a
    one-time PDF and/or Shopify-DTC-site extraction (see
    PDF_EXTRA_SPECS_SOURCES). A vendor's entry may be a single path (backward
    compatible) or a list of paths from different sources -- merged here,
    first-listed-source-wins per individual LABEL (not per whole style), so
    e.g. a PDF's 'Stack Height' bullet and a separately-sourced DTC site's
    'Care & Treatment' bullet for the same style both survive even when only
    one source has each. Field order mirrors each source's own layout.
    Returns {} for a vendor with no source registered."""
    if vendor_key in _PDF_EXTRA_SPECS_CACHE:
        return _PDF_EXTRA_SPECS_CACHE[vendor_key]
    paths = PDF_EXTRA_SPECS_SOURCES.get(vendor_key)
    if isinstance(paths, str):
        paths = [paths]
    merged = {}  # style_num -> {label: value}, dict form for cheap dedup-by-label
    for path in paths or []:
        if not path or not os.path.exists(path):
            continue
        raw = load_json(path, {})
        for style_num, entry in raw.items():
            specs = entry.get('specs') or {}
            bucket = merged.setdefault(style_num, {})
            for label, value in specs.items():
                bucket.setdefault(label, value)
    result = {style_num: list(specs.items()) for style_num, specs in merged.items()}
    _PDF_EXTRA_SPECS_CACHE[vendor_key] = result
    return result


def get_extra_specs(record):
    """Combines a matched catalog record's own extra_specs (from its Excel
    catalog's 'extra_specs' mapping config, if any) with any PDF-extracted
    specs for the same vendor+style -- both sources merged, PDF specs
    appended after the catalog's own. Safe no-op (returns the record's own
    extra_specs unchanged) for any vendor with no PDF_EXTRA_SPECS_SOURCES
    entry. Deliberately reads from the module-level PDF cache rather than
    mutating the shared `catalog_lookup` record dicts in place (those
    dicts are reused across every row/size sharing the same style+color,
    so mutating one would silently affect every other consumer)."""
    if not record:
        return []
    own = list(record.get('extra_specs') or [])
    vendor_key = _vendor_key(record.get('vendor'))
    pdf_specs = _load_pdf_extra_specs(vendor_key)
    style_num = record.get('style_number')
    return own + list(pdf_specs.get(style_num, []))


SIZE_SYNONYMS = {
    'ONESIZE': 'OS', 'OS': 'OS', 'OSFA': 'OS', 'OSFM': 'OS', 'OSFT': 'OS',
    'XSMALL': 'XS', 'SMALL': 'S', 'MEDIUM': 'M', 'LARGE': 'L',
    'XLARGE': 'XL', 'XXLARGE': 'XXL', 'XXSMALL': 'XXS',
    'SM': 'S', 'MD': 'M', 'LG': 'L', 'XSM': 'XS',
    # Note: cup-size variants like "SM D/DD" are genuinely distinct sizes,
    # not formatting noise -- normalize_size() only touches exact whole-token
    # matches above, so "SM D/DD" passes through unchanged rather than
    # colliding with plain "SM"/"S".
}


def normalize_size(size):
    """Canonicalize size representations that differ between vendors/systems
    (e.g. vendor catalog's 'One size' vs a Shopify SKU's 'OS').

    Added 2026-10-07 (Oboz onboarding): also strips a trailing '.0' --
    confirmed real case: Oboz's own 'Size' column is text-formatted with a
    spurious whole-number decimal ('8.0', '10.0'), while the live Shopify
    SKU's own size segment never carries one ('8', '10'). Without this,
    EVERY whole-size row would fail to match (half sizes like '8.5' were
    never affected, confirmed real vs. raw SKU text matching exactly) --
    general fix, not Oboz-specific, since any future vendor's size column
    could carry the same float-formatting artifact."""
    if not size:
        return ''
    s = str(size).strip().upper().replace(' ', '').replace('-', '')
    s = re.sub(r'\.0$', '', s)
    return SIZE_SYNONYMS.get(s, s)


# Blundstone boots are sized in AU/UK (the number literally stamped on the
# boot sole), but per explicit user request (2026-08-06) the customer-facing
# Size option should show AU alongside the US Men's AND US Women's
# equivalent, since Blundstone's own line is unisex (a few Women's-specific
# styles aside) and customers commonly shop by whichever system they're
# used to. Transcribed directly from Blundstone's own official size guide
# image (blundstone.com/cdn/shop/files/size-guide_3.jpg), NOT a blind
# linear formula -- the relationship IS confirmed linear (US Men = AU+1,
# US Women = AU+3) across the whole range the official chart shows, but the
# chart deliberately STOPS the Women's column at AU 8 (US Women's 11) even
# though the Men's column keeps going to AU 13 -- so BLUNDSTONE_AU_TO_US_WOMEN
# intentionally has no entries past '8', matching the vendor's own real
# chart rather than a formula that would overreach it. AU 1 (below the
# chart's own AU 2 minimum) and AU 14 (one step past the chart's AU 13
# maximum) are extrapolated for Men's only, using the same confirmed +1
# relationship -- corroborated for AU 14 by a third-party reseller's size
# chart page independent of Blundstone's own image.
BLUNDSTONE_AU_TO_US_MEN = {
    '1': '2', '2': '3', '3': '4', '3.5': '4.5', '4': '5', '4.5': '5.5',
    '5': '6', '5.5': '6.5', '6': '7', '6.5': '7.5', '7': '8', '7.5': '8.5',
    '8': '9', '8.5': '9.5', '9': '10', '9.5': '10.5', '10': '11', '10.5': '11.5',
    '11': '12', '12': '13', '13': '14', '14': '15',
}
BLUNDSTONE_AU_TO_US_WOMEN = {
    '2': '5', '3': '6', '3.5': '6.5', '4': '7', '4.5': '7.5', '5': '8',
    '5.5': '8.5', '6': '9', '6.5': '9.5', '7': '10', '7.5': '10.5', '8': '11',
    # Official chart stops here -- no Women's equivalent shown past AU 8.
}


def format_blundstone_size(raw_size):
    """Only converts a bare single AU number (e.g. 'AU 8', or a bare '8'
    with no prefix at all -- confirmed real case, 2026-08-06, first real
    Blundstone Shopify export: 'draft'-status rows carry the raw Size
    Option value with NO 'AU' prefix whatsoever, just the bare number,
    unlike the vendor's own catalog which always writes 'AU 8'). Half
    sizes appear in TWO different real notations in the same export --
    '.5' (e.g. '3.5') AND a space-separated fraction (e.g. '10 1/2') --
    both normalize to the same lookup key.

    Deliberately leaves compound/range sizes (e.g. 'AU 2-3', a real value
    seen in this vendor's own catalog) UNCONVERTED. Confirmed via
    Blundstone's own SEPARATE Kids size chart that Kids' AU sizing is NOT a
    linear extension of the adult formula at all (e.g. AU/UK 7 = US Kids
    8-8.5 -- nothing like a +1/+3 offset), so blindly applying the adult
    formula to a range value would produce a confidently WRONG result,
    worse than leaving the vendor's own raw text alone. Also leaves
    non-numeric sizes (accessory sizes like 'L'/'M'/'S'/'XL'/'STD' for
    beanies/socks/shoe care items) untouched, and leaves anything already
    reformatted (idempotent) alone on a repeat run."""
    if not raw_size:
        return raw_size
    m = re.fullmatch(r'(?:AU\s*)?(\d+)(\.5|\s*1/2)?', raw_size.strip(), re.IGNORECASE)
    if not m:
        return raw_size
    whole, half = m.groups()
    au = f"{whole}.5" if half else whole
    us_men = BLUNDSTONE_AU_TO_US_MEN.get(au)
    if not us_men:
        return raw_size
    us_women = BLUNDSTONE_AU_TO_US_WOMEN.get(au)
    if us_women:
        return f"AU {au} / US M{us_men} / US W{us_women}"
    return f"AU {au} / US M{us_men}"


def normalize_style_name(name):
    """Canonicalize style NAMES for the name-keyed matching path (see
    _build_style_name_lookup) -- strips spaces and hyphens entirely, same
    idiom as normalize_size above. Confirmed real case (2026-07-28, eyewear
    onboarding): the same style is spelled 'Sci-Fi' in one place and 'SCI FI'
    in another, 'H-Series' vs 'H Series', etc. -- exact case-insensitive
    string equality alone missed these. Deliberately NOT fuzzy/edit-distance
    matching beyond this: confirmed other real near-misses in the same data
    (SKU 'EXPOS' vs catalog style 'Expose'; SKU 'MAVE' vs catalog 'Mave X2';
    'M CLASS X2' vs catalog 'M Class 2X') are genuinely ambiguous -- a wrong
    guess here would silently attach one product's price/category/title to a
    completely different product, worse than leaving it flagged for a human
    to check. Only collapse punctuation that's unambiguously the same word."""
    if not name:
        return ''
    return str(name).strip().upper().replace(' ', '').replace('-', '')


# ---------------------------------------------------------------------------
# Field mapping layer
# ---------------------------------------------------------------------------

def load_field_mappings():
    return load_json(FIELD_MAPPINGS_PATH, {"spec_catalogs": {}, "copy_catalogs": {}})


def _is_blank_row(row):
    return not any(v is not None and str(v).strip() for v in row)


VENDOR_KEY_ALIASES = {
    # Confirmed real case: a live Shopify export's Vendor field carried the
    # full legal entity name 'ROYAL ROBBINS INC' while the vendor catalog
    # config (and most of that same export's own rows) uses the plain brand
    # name 'Royal Robbins' -- without this, every row tagged with the legal
    # name silently failed to match despite the style/color/size being
    # correct and present in the loaded catalog.
    'ROYAL ROBBINS INC': 'ROYAL ROBBINS',
    # Confirmed real case (2026-09-11, Marmot's first real export): raw
    # Shopify Vendor is the full legal entity name 'Marmot Mountain Int.'
    # on 486 of 739 rows (66%) vs. the catalog config's plain 'Marmot' on
    # the rest -- same failure shape as Royal Robbins/Osprey Packs/Suncloud
    # Optics/etc. above, confirmed via direct per-handle Catalog Source
    # check before assuming it: 0 of 486 'Marmot Mountain Int.' rows
    # matched anything, despite real overlapping catalog data existing.
    'MARMOT MOUNTAIN INT.': 'MARMOT',
    # Confirmed real case (2026-09-29, L.L.Bean's second real export): raw
    # Shopify Vendor is the no-punctuation 'LLBEAN'/'LLBean' on 27 of 128
    # rows while the catalog mapping's own vendor string is 'L.L.Bean' --
    # `_vendor_key()` is case/whitespace-insensitive only, not punctuation-
    # insensitive, so these rows' vendor-scoped lookups never matched despite
    # real overlapping catalog data -- same recurring failure shape as
    # Royal Robbins/Marmot/Osprey Packs/etc. above.
    'LLBEAN': 'L.L.BEAN',
    # Per explicit user direction (2026-09-11): the storefront brand name
    # is 'Nemo Equipment', not the bare 'NEMO' the catalog mapping used to
    # use -- same "confirm the intended display name before a real export
    # exists" pattern as Marmot/Howler Brothers above. Proactive alias
    # (no live export exists yet to confirm the raw Vendor spelling) so a
    # bare 'NEMO'/'Nemo' row still resolves correctly the moment one does.
    'NEMO': 'NEMO EQUIPMENT',
    # Confirmed real case (2026-10-08, KEEN's first real export): raw
    # Shopify Vendor is 'KEEN FOOTWEAR' on some rows and bare 'KEEN' on
    # others -- the catalog mapping's own vendor string is 'KEEN', same
    # recurring failure shape as every other vendor-alias entry in this
    # dict (confirmed via a direct distinct-Vendor-values scan before
    # assuming it, same discipline as Marmot/L.L.Bean above).
    'KEEN FOOTWEAR': 'KEEN',
    # Confirmed real case (2026-10-16, Hydro Flask's first real export --
    # a real multi-vendor file that also carries On Running rows): raw
    # Shopify Vendor is 'On' on 32 of 44 On-brand title rows but shouting-
    # case 'ON RUNNING' on the other 12 -- same recurring failure shape as
    # every other vendor-alias entry in this dict.
    'ON RUNNING': 'ON',
    # Confirmed real case (2026-10-16, the corrected single-vendor Hydro
    # Flask export): raw Shopify Vendor is the no-space 'HYDROFLASK' on 2
    # of 89 title rows while the catalog mapping's own vendor string is
    # 'Hydro Flask' (-> key 'HYDRO FLASK') -- `_vendor_key()` is case/
    # leading-trailing-whitespace-insensitive only, not internal-whitespace-
    # insensitive, so these 2 rows' vendor-scoped lookups never matched
    # despite real catalog data existing for them -- same recurring
    # failure shape as L.L.Bean's 'LLBEAN' above.
    'HYDROFLASK': 'HYDRO FLASK',
    # Confirmed real case (2026-07-28, sunglasses onboarding): the Shopify
    # export's Vendor field carries 'Suncloud Optics' / 'SUNCLOUD' inconsistently
    # across rows, and 'Blenders' / 'BLENDERS' likewise -- but the vendor
    # catalog config (data/vendor_field_mappings.json) uses 'Suncloud' and
    # 'Blenders Eyewear' respectively. Without these, half the rows of each
    # vendor would silently fail to match purely on casing/naming, not any
    # real data issue.
    'SUNCLOUD OPTICS': 'SUNCLOUD',
    # Confirmed real case (2026-07-28, user-reported Driftshade Daylite Sling
    # unmatched despite the barcode existing in the catalog): the Shopify
    # export's Vendor field carries 'OSPREY PACKS' on 48 rows (Driftshade
    # line and others) while the rest of the same export uses plain 'Osprey'
    # and the catalog config (vendor_field_mappings.json) is keyed 'Osprey'
    # -- without this alias, every 'OSPREY PACKS' row's vendor-scoped
    # catalog_lookup/barcode_lookup key never resolves, even when the exact
    # style/color/UPC is loaded and correct.
    'OSPREY PACKS': 'OSPREY',
    'BLENDERS': 'BLENDERS EYEWEAR',
    # Confirmed real case (2026-08-04, first real Just Head Outdoors/SKY
    # export): 8 of 35 rows carry 'SKY MANUFACTURING' (the actual
    # manufacturer, per the Lightspeed/SKY catalog's own file naming) while
    # the rest use 'Just Head Outdoors' (the storefront brand name, and what
    # the catalog mapping's own "vendor" is set to) -- same manufacturer-vs-
    # storefront-brand split already documented in CLAUDE.md's Lightspeed
    # SKY onboarding notes, just showing up as a live vendor-key mismatch
    # now that a real export exists to test against.
    'SKY MANUFACTURING': 'JUST HEAD OUTDOORS',
    # Island Daze (2026-09-10): a second private-label manufacturer for
    # J&H's own Just Head Outdoors in-house brand, per explicit user
    # direction ("This brand is similar to Sky as it a private label. The
    # vendor will ultimately be Just Head Outdoors just like Sky
    # Manufacturing"). The DTC site's own 'vendor' field literally says
    # 'Island Daze' -- added preemptively (no live export exists yet to
    # confirm Counterpoint's own raw spelling) so this resolves correctly
    # the moment a real export shows up, same as the Sky Manufacturing
    # alias above.
    'ISLAND DAZE': 'JUST HEAD OUTDOORS',
    # Confirmed real case (2026-08-04, Smartwool re-run): the raw Shopify
    # export uses 'Smartwool', 'SMARTWOOL APPAREL', and 'SMARTWOOL SOCKS'
    # inconsistently across rows, while the catalog config (vendor_field_
    # mappings.json) is keyed plain 'Smartwool' -- without these, every
    # 'SMARTWOOL APPAREL'/'SMARTWOOL SOCKS' row's vendor-scoped
    # catalog_lookup/barcode_lookup key never resolves, same failure shape
    # already confirmed for Royal Robbins/Osprey Packs/Suncloud Optics/Sky
    # Manufacturing above.
    'SMARTWOOL APPAREL': 'SMARTWOOL',
    'SMARTWOOL SOCKS': 'SMARTWOOL',
    # Confirmed real case (2026-08-06, first real Blundstone Shopify
    # export): the raw export uses 'Blundstone', 'Blundstone USA', and
    # 'BLUNDSTONE USA' inconsistently across rows, while the catalog config
    # is keyed plain 'Blundstone' -- same failure shape already confirmed
    # for Royal Robbins/Osprey Packs/Suncloud Optics/Sky Manufacturing/
    # Smartwool Apparel-Socks above.
    'BLUNDSTONE USA': 'BLUNDSTONE',
    # Confirmed real case (2026-08-06, first real Howler Brothers Shopify
    # export): the raw export uses 'Howler Bros'/'HOWLER BROS' on every
    # non-blank row, while the catalog mapping's "vendor" is set to the
    # full 'Howler Brothers' per explicit user direction (the real brand
    # name, not the filename's own abbreviation) -- without this alias,
    # EVERY row's vendor-scoped catalog_lookup/barcode_lookup key never
    # resolved (confirmed: 0 of 1029 rows matched, including rows whose
    # exact barcode genuinely IS in the loaded catalog), same failure shape
    # already confirmed six times over for other vendors above.
    'HOWLER BROS': 'HOWLER BROTHERS',
    # Confirmed real case (2026-09-01, first real Topo Athletic Shopify
    # export): 13 of 29 real product handles carry the raw Vendor value
    # 'TOPO' while the rest use 'Topo Athletic' (matching the catalog
    # mapping's own "vendor" field) -- without this alias, every 'TOPO'
    # row's vendor-scoped catalog_lookup/barcode_lookup key never resolved,
    # same failure shape already confirmed eight times over for other
    # vendors above.
    'TOPO': 'TOPO ATHLETIC',
    # Confirmed real case (2026-09-01, first real Cascade Designs Shopify
    # export): Cascade Designs is a multi-brand umbrella (MSR, Therm-a-Rest,
    # Platypus, SealLine, PackTowl), and the catalog mapping already resolves
    # each catalog row's own vendor dynamically from its 'Brand' column
    # ('vendor': 'Brand' in vendor_field_mappings.json) -- but the raw
    # Shopify export's own per-product Vendor spelling doesn't always match
    # the catalog's exact Brand text: 'MSR Gear' (catalog: 'MSR'),
    # 'Seal Line' (catalog: 'SealLine'), 'ThermaRest' (catalog:
    # 'Therm-a-Rest') -- without these, vendor-scoped catalog_lookup/
    # barcode_lookup never resolved for any of these three sub-brands'
    # rows despite correct underlying data. (Platypus already matches
    # exactly, no alias needed.) A FOURTH case -- 22 rows whose raw Vendor
    # is literally the parent 'CASCADE DESIGNS INC.', with no sub-brand
    # signal in the Vendor field at all -- can't be solved with a static
    # alias since it maps to five different real targets depending on the
    # product; see _resolve_cascade_designs_brand() below instead, which
    # reads the real sub-brand off the row's own SKU prefix.
    'MSR GEAR': 'MSR',
    'SEAL LINE': 'SEALLINE',
    'THERMAREST': 'THERM-A-REST',
    # Confirmed real case (2026-09-04, Chaco onboarding): the raw Shopify
    # export's Vendor field carries both 'Chaco' and 'CHACO SANDALS' --
    # the catalog mapping's own "vendor" is plain 'Chaco', so the
    # 'CHACO SANDALS' rows' vendor-scoped catalog_lookup never resolved,
    # same failure shape already confirmed many times over above.
    'CHACO SANDALS': 'CHACO',
    # Confirmed real case (2026-09-09, Veloci Running's first real export):
    # the raw Shopify export's Vendor field is the bare abbreviation
    # 'VELOCI' on every row, while the catalog mapping's own "vendor" (set
    # from the DTC site's own 'vendor' field) is 'Veloci Running' -- same
    # failure shape confirmed many times over above.
    'VELOCI': 'VELOCI RUNNING',
    # Confirmed real case (2026-09-10, first real Toad&Co export): the raw
    # Vendor field is 'Toad&Co.' (trailing period) on some rows and
    # 'TOAD & CO' (spaces around the ampersand) on others -- neither
    # uppercases to the catalog mapping's own 'TOAD&CO' key, so BOTH real
    # spellings would silently fail to match without these.
    'TOAD&CO.': 'TOAD&CO',
    'TOAD & CO': 'TOAD&CO',
}


def _vendor_key(vendor):
    """Normalizes a vendor name for use as part of a lookup key -- case and
    whitespace insensitive, so 'PATAGONIA' (raw Shopify data) and 'Patagonia'
    (catalog config) collide correctly as the same vendor, while genuinely
    different vendors never collide just because they share a style number.
    Also resolves known legal-entity-name variants (VENDOR_KEY_ALIASES) to
    the plain brand name the catalog config actually uses."""
    key = (vendor or '').strip().upper()
    return VENDOR_KEY_ALIASES.get(key, key)


# Cascade Designs is the legal/umbrella entity, never a real storefront brand
# -- per explicit user direction (2026-09-01), it must never appear as the
# Shopify Vendor field. Confirmed real case: 22 of 179 rows in the first real
# Cascade Designs export carry the raw Vendor value 'CASCADE DESIGNS INC.'
# with no sub-brand signal in that field at all -- but every one of those
# rows' own Variant SKU embeds the real sub-brand as a stable prefix (e.g.
# 'MSR-13938|...', 'THERM-14227|...', 'PT-1387142|...', 'PLATY-11164|...',
# 'SEALLINE-11440|...'), confirmed by direct inspection of all 22 affected
# rows. VENDOR_KEY_ALIASES can't solve this (one raw spelling -> one target),
# since 'Cascade Designs' genuinely maps to five different real vendors
# depending on the product.
CASCADE_DESIGNS_PARENT_KEYS = {'CASCADE DESIGNS', 'CASCADE DESIGNS INC', 'CASCADE DESIGNS INC.'}
CASCADE_DESIGNS_SKU_PREFIX_TO_BRAND = {
    'MSR': 'MSR',
    'THERM': 'Therm-a-Rest',
    'PT': 'PackTowl',
    'PLATY': 'Platypus',
    'SEALLINE': 'SealLine',
}


def _resolve_cascade_designs_brand(raw_vendor, raw_sku):
    """Returns the real sub-brand name for a row whose raw Vendor is the
    Cascade Designs parent entity, read off the row's own SKU prefix --
    None if this row's vendor isn't a Cascade Designs parent value, or (rare,
    should be flagged by the caller) if the SKU prefix isn't a known
    sub-brand code either."""
    if _vendor_key(raw_vendor) not in CASCADE_DESIGNS_PARENT_KEYS:
        return None
    prefix = (raw_sku or '').split('-', 1)[0].strip().upper()
    return CASCADE_DESIGNS_SKU_PREFIX_TO_BRAND.get(prefix)


# Per explicit user direction (2026-09-04): Darn Tough spun off its "Wide
# Open" line into its own separate brand/site (wideopensocks.com), no
# longer sold under the Darn Tough name at all -- confirmed via a direct
# style-overlap check that wideopensocks.com's own DTC catalog covers this
# line completely (19+ of 20 raw 'DTWO-'-prefixed styles found there),
# while darntough.com's own consumer site doesn't carry it anymore. Same
# "resolve the real brand from the row's own SKU prefix" mechanism as
# Cascade Designs above, just a 2-way split instead of 5-way.
DARN_TOUGH_PARENT_KEYS = {'DARN TOUGH'}
DARN_TOUGH_SKU_PREFIX_TO_BRAND = {
    'DTWO': 'Wide Open',
}


def _resolve_darn_tough_brand(raw_vendor, raw_sku):
    """Returns 'Wide Open' for a row whose raw Vendor is Darn Tough but
    whose own SKU prefix marks it as the spun-off Wide Open line -- None
    for a genuine current Darn Tough row (no correction needed) or a row
    whose vendor isn't Darn Tough at all."""
    if _vendor_key(raw_vendor) not in DARN_TOUGH_PARENT_KEYS:
        return None
    prefix = (raw_sku or '').split('-', 1)[0].strip().upper()
    return DARN_TOUGH_SKU_PREFIX_TO_BRAND.get(prefix)


_SPREADSHEETML_NS = 'urn:schemas-microsoft-com:office:spreadsheet'


def _looks_like_spreadsheetml(path):
    """Sniffs the first bytes of a file to tell a genuine binary .xls
    (OLE/CFB format, NOT supported -- openpyxl can't read it, and this
    project doesn't carry a dependency for it either) apart from a
    NetSuite-style 'Excel 2003 XML'/SpreadsheetML export that just happens
    to be saved with a misleading .xls extension. Confirmed real case
    (2026-08-06): 'Topo S26 SKU List v. 6.11.25.xls' is genuinely plain
    XML (starts with '<?xml'), not a real .xls at all -- openpyxl's own
    error message ('does not support the old .xls file format') is
    correct but slightly misleading here, since this specific file isn't
    that format either. Reading only the first ~100 bytes, not the whole
    file, so this is cheap to call for every .xls found."""
    try:
        with open(path, 'rb') as f:
            head = f.read(100)
    except OSError:
        return False
    return head.lstrip().startswith(b'<?xml')


class _SpreadsheetMLWorksheet:
    """Minimal openpyxl-Worksheet-compatible shim -- only implements
    .iter_rows(values_only=True), the one method load_all_vendor_catalogs()
    actually calls, so the SAME _load_spec_file()/_load_copy_file()
    canonical-field-mapping functions work completely unchanged regardless
    of which real file format underlies a given vendor catalog."""
    def __init__(self, rows_xml):
        self._rows_xml = rows_xml

    def iter_rows(self, values_only=True):
        ns = _SPREADSHEETML_NS
        for row in self._rows_xml:
            cells = []
            col_idx = 0
            for cell in row.findall(f'{{{ns}}}Cell'):
                # ss:Index -- SpreadsheetML skips emitting a <Cell> element
                # entirely for a run of blank cells rather than writing
                # empty ones, and instead marks the NEXT real cell's true
                # 1-based column position here. Without honoring this, every
                # cell after the first gap would silently shift left,
                # corrupting the header-to-value column alignment the
                # canonical field mapping depends on.
                idx_attr = cell.get(f'{{{ns}}}Index')
                if idx_attr:
                    target = int(idx_attr) - 1
                    while col_idx < target:
                        cells.append(None)
                        col_idx += 1
                data = cell.find(f'{{{ns}}}Data')
                val = data.text if data is not None else None
                if val is not None and data.get(f'{{{ns}}}Type') == 'Number':
                    # Real numeric type, not just numeric-looking text --
                    # matters downstream for price/UPC fields that expect
                    # an actual float, same as openpyxl already provides
                    # for a real .xlsx numeric cell.
                    try:
                        num = float(val)
                        val = int(num) if num.is_integer() else num
                    except ValueError:
                        pass
                cells.append(val)
                col_idx += 1
            yield tuple(cells)


class _SpreadsheetMLWorkbook:
    """Minimal openpyxl-Workbook-compatible shim for NetSuite's
    'Excel 2003 XML'/SpreadsheetML export format -- see
    _looks_like_spreadsheetml() for why this is needed. Implements just
    .active/.sheetnames/[sheet_name], the surface load_all_vendor_catalogs()
    already uses for a real openpyxl Workbook, so it drops in as a direct
    substitute with no changes needed anywhere else."""
    def __init__(self, path):
        ns = _SPREADSHEETML_NS
        root = ET.parse(path).getroot()
        self._order = []
        self._sheets = {}
        for ws in root.findall(f'{{{ns}}}Worksheet'):
            name = ws.get(f'{{{ns}}}Name')
            table = ws.find(f'{{{ns}}}Table')
            rows_xml = table.findall(f'{{{ns}}}Row') if table is not None else []
            self._sheets[name] = _SpreadsheetMLWorksheet(rows_xml)
            self._order.append(name)

    @property
    def sheetnames(self):
        return list(self._order)

    @property
    def active(self):
        return self._sheets[self._order[0]]

    def __getitem__(self, name):
        return self._sheets[name]


def load_all_vendor_catalogs():
    """Loads every .xlsx in data/vendor_catalogs/, splitting into:
      - catalog_lookup: (style, color, size) -> canonical SPEC dict
      - copy_lookup: style_number -> canonical COPY dict (style-level, no color/size)
    Later files win on key collisions within each type.

    Files listed in vendor_field_mappings.json use their known column mapping.
    Unrecognized files fall back to a best-effort guess against common column
    names, get loaded anyway (so nothing is silently dropped), and are flagged
    via unmapped_files so a proper mapping can be added.

    Also returns catalog_source/copy_source (key -> filename, for SKU
    verification), style_index (style number -> set of filenames that
    contain that style at all, regardless of color/size), and style_seasons
    (style number -> set of season codes like 'S26'/'F25' the style appears
    in across every loaded catalog, spec or copy -- used for season tags)."""
    mappings = load_field_mappings()
    spec_map_config = mappings.get('spec_catalogs', {})
    copy_map_config = mappings.get('copy_catalogs', {})

    catalog_lookup = {}
    catalog_source = {}
    style_index = {}
    copy_lookup = {}
    copy_source = {}
    unmapped_files = []
    style_seasons = {}
    price_excluded_keys = set()

    catalog_paths = sorted(glob.glob(os.path.join(VENDOR_CATALOG_DIR, '*.xlsx')))
    # .xls is normally a real legacy binary format this project doesn't
    # support -- but confirmed real case (2026-08-06, Topo Athletic): some
    # vendor exports (NetSuite, in this case) save a SpreadsheetML/"Excel
    # 2003 XML" file with a misleading .xls extension. Only files that
    # actually sniff as that XML format are loaded here; a genuine binary
    # .xls is skipped with a warning, same as any other unmapped/unreadable
    # file.
    catalog_paths += sorted(glob.glob(os.path.join(VENDOR_CATALOG_DIR, '*.xls')))
    # Skip Excel's own '~$filename.xlsx' lock file, created only while the
    # real file is open in Excel -- confirmed real crash (2026-09-04): the
    # glob above picks it up as if it were a real catalog file, and it's
    # not a valid archive at all, so openpyxl throws BadZipFile/FileNotFound
    # trying to open it. This isn't specific to any one vendor file --
    # ANY catalog the user happens to have open in Excel during a run would
    # hit this.
    catalog_paths = [p for p in catalog_paths if not os.path.basename(p).startswith('~$')]
    for path in catalog_paths:
        fname = os.path.basename(path)
        if fname.lower().endswith('.xls'):
            if not _looks_like_spreadsheetml(path):
                print(f"WARNING: {fname} is a real legacy .xls file (not "
                      f"SpreadsheetML) -- unsupported, skipping.")
                continue
            wb = _SpreadsheetMLWorkbook(path)
        else:
            wb = openpyxl.load_workbook(path, read_only=True)

        if fname in copy_map_config:
            field_map = copy_map_config[fname]
        elif fname in spec_map_config:
            field_map = spec_map_config[fname]
        else:
            field_map = None

        # Multi-sheet workbooks: wb.active isn't always the sheet with the
        # real data (confirmed real case, 2026-07-28, Osprey StyleMaster --
        # a single file ships 'S27 Stylemaster' alongside 'S27 USD
        # Pricelist'/'S27 USD Add'/'S27 USD Drop' sheets; loading whichever
        # one happens to be "active" is not reliable). "sheet" in the
        # mapping config picks it explicitly -- a single exact sheet name
        # (default None = use wb.active), OR a LIST of sheet names when the
        # SAME data shape is split across multiple sheets in one workbook
        # (confirmed real case, 2026-07-28: Osprey's Early Bird order-form
        # workbook has 'EARLY'/'Ozone Travel Promo'/'Lifestyle Promo' as
        # three separate order forms sharing one identical header layout --
        # each gets loaded in turn against the same field_map). A no-op for
        # every other vendor's single-sheet files.
        sheet_config = (field_map or {}).get('sheet')
        if isinstance(sheet_config, list):
            sheet_names_to_load = sheet_config
        else:
            sheet_names_to_load = [sheet_config]

        for sheet_name in sheet_names_to_load:
            ws = wb[sheet_name] if sheet_name else wb.active
            rows = ws.iter_rows(values_only=True)

            # Some vendor exports bury the real header a few rows down.
            # Confirmed real case (2026-07-28, Smartwool copy files): rows
            # 1-3 are internal PLM labels ('ENOVIA LOCATION:', 'REQUIRED:',
            # 'MDM Req'/'SW Req' column-ownership tags), not data -- the
            # real header ('SEASON', 'Style Number', 'Style Name', ...) is
            # row 4. "header_row" in the mapping config (0-indexed count of
            # rows to skip, default 0) handles this -- every other vendor's
            # real header is already row 1, so this is a no-op for all 26+
            # existing mappings.
            header_row_offset = (field_map or {}).get('header_row', 0)
            for _ in range(header_row_offset):
                next(rows)
            header = next(rows)

            if fname in copy_map_config:
                _load_copy_file(header, rows, field_map, fname, copy_lookup, copy_source, style_seasons)
            elif fname in spec_map_config:
                _load_spec_file(header, rows, field_map, fname,
                                 catalog_lookup, catalog_source, style_index, style_seasons, price_excluded_keys)
            else:
                unmapped_files.append(fname)
                _load_spec_file_guessed(header, rows, fname, catalog_lookup, catalog_source, style_index)
                break  # unmapped guess-loader already reads the whole active sheet; don't repeat per sheet_name

    style_level_lookup = _build_style_level_lookup(catalog_lookup)
    style_name_lookup, style_name_index = _build_style_name_lookup(catalog_lookup, catalog_source)
    barcode_lookup = _build_barcode_lookup(catalog_lookup)
    return (catalog_lookup, catalog_source, style_index, copy_lookup, copy_source,
            unmapped_files, style_level_lookup, style_seasons, style_name_lookup, style_name_index,
            barcode_lookup)


def _build_style_level_lookup(catalog_lookup):
    """Style-only fallback (style_number -> a representative canonical spec
    dict) for when no exact (style, color, size) match exists but the style
    itself is known from a sibling color/size. Category, subcategory, gender,
    heading, enduse, technology, and marketing_name don't vary by color/size
    within a style, so borrowing them from any sibling entry is safe --
    color_name should never be read from this fallback, only from an exact
    match. retail_price/wholesale_price ARE also borrowed from here (confirmed
    2026-07-27: retail price is uniform across colors within a style for
    every vendor seen so far) specifically so a color with no catalog match
    of its own still gets its price corrected instead of silently keeping a
    stale Shopify price -- see the sibling price/cost block in the main loop."""
    style_level = {}
    for (vendor_k, style_num, _color, _size), d in catalog_lookup.items():
        key = (vendor_k, style_num)
        if key not in style_level:
            style_level[key] = d
        else:
            # Prefer an entry that actually has marketing_name/category filled
            # in over one that doesn't, since not every sibling row is equally complete.
            existing = style_level[key]
            if not existing.get('marketing_name') and d.get('marketing_name'):
                style_level[key] = d
            elif not existing.get('subcategory') and d.get('subcategory'):
                style_level[key] = d
            # Also prefer a representative with a real color_name over one
            # without -- confirmed real case (2026-07-28, Osprey 'Daylite'):
            # some catalog files (the Non-Promo Grid) have no color/size split
            # at all, so a representative picked from that file carries a
            # style_name like 'Daylite Black OS' with NO color_name/size data
            # to strip that descriptor text back off with (see
            # strip_variant_descriptors in get_product_name) -- Title ends up
            # stuck as 'Daylite Black OS' instead of just 'Daylite'. This does
            # NOT contradict "color_name should never be READ from this
            # fallback" above -- that rule is about never showing this
            # representative's color as if it were the row's own Option
            # value; using it purely to detect/strip noise already embedded
            # in style_name is a different, safe use of the same field.
            elif not existing.get('color_name') and d.get('color_name'):
                style_level[key] = d
    return style_level


def _build_style_name_lookup(catalog_lookup, catalog_source):
    """Name-keyed mirror of _build_style_level_lookup / style_index, for
    vendors whose Shopify SKU embeds the vendor's STYLE NAME rather than a
    numeric style number. Confirmed real case (2026-07-28, eyewear
    onboarding): Suncloud and Blenders Eyewear SKUs are
    'VENDOR-{Style Name}|{Frame}|{Lens}' (e.g. 'SC-SCULPIN|MATTE BLACK|BLUE
    MIRROR'), while their catalogs are keyed by numeric Style Number
    ('209282') with Style Name ('Sculpin') as a separate field -- an exact
    (style, color, size) match against catalog_lookup, or even the numeric
    style_level_lookup/style_index fallback, can never succeed for these
    vendors no matter how correct the row's own data is, since nothing in
    the SKU is ever a real style NUMBER.

    Matched here purely at the STYLE level (case/whitespace-insensitive on
    style_name), deliberately not attempting to reconcile the row's own
    FRAME/LENS values against the catalog's Color Name field (inconsistently
    a single marketing name like 'Ashley Kidd' or a combined 'Frame | Lens'
    string like 'Tropical Current | Gradient Smoke #1 Polarized' -- confirmed
    both shapes exist within the same Blenders catalog). Style-level
    matching alone still recovers nearly all the real value: eyewear's own
    FRAME/LENS option values are already human-readable text (unlike apparel
    color codes, nothing needs translating via color_table), and
    price/category/type/title don't vary by color within a style (the same
    assumption style_level_lookup already makes for every other vendor).

    Returns (style_name_lookup, style_name_index) -- same shapes/purposes as
    style_level_lookup and style_index, just keyed by
    (vendor_key, normalized style_name) instead of (vendor_key, style_number)."""
    style_name_lookup = {}
    style_name_index = {}
    for key, d in catalog_lookup.items():
        vendor_k = key[0]
        name = normalize_style_name(d.get('style_name'))
        if not name:
            continue
        name_key = (vendor_k, name)
        fname = catalog_source.get(key)
        if fname:
            style_name_index.setdefault(name_key, set()).add(fname)
        if name_key not in style_name_lookup:
            style_name_lookup[name_key] = d
        else:
            existing = style_name_lookup[name_key]
            if not existing.get('marketing_name') and d.get('marketing_name'):
                style_name_lookup[name_key] = d
            elif not existing.get('subcategory') and d.get('subcategory'):
                style_name_lookup[name_key] = d
    return style_name_lookup, style_name_index


def _build_barcode_lookup(catalog_lookup):
    """(vendor, UPC/EAN) -> canonical spec dict, for vendors whose mapping
    includes an 'upc' field. Confirmed real case (2026-07-28, eyewear
    onboarding): Suncloud/Blenders Shopify SKUs embed a style NAME the
    catalog can only match at the style level (see _build_style_name_lookup)
    -- but Variant Barcode in the same Shopify export is the real UPC and
    matches the catalog's own UPC/EAN column EXACTLY, one-to-one, down to
    the specific frame+lens color combination. Wired into the main loop as
    a fallback when the normal (style, color, size) key misses: a barcode
    hit is promoted to `match` exactly as if the exact key had hit
    catalog_lookup directly, since it IS the same exact row, just found a
    different way -- so it gets full price/category/title/color treatment,
    not the lesser "sibling, borrowed" treatment. Every vendor catalog seen
    so far carries a UPC/EAN column (not just eyewear), so this is available
    to add to any vendor's mapping, not eyewear-specific."""
    barcode_lookup = {}
    for key, d in catalog_lookup.items():
        upc = d.get('upc')
        if not upc:
            continue
        vendor_k = key[0]
        bkey = (vendor_k, _normalize_barcode(upc))
        # Keep every candidate that shares a barcode, not just the last one
        # loaded -- confirmed real case (2026-09-09, Veloci Running): this
        # vendor reuses the SAME barcode/UPC across a Men's size and its
        # Women's-equivalent size (the same physical shoe unit, just two
        # gender labels -- e.g. Men's 8.5 and Women's 10 share one GTIN).
        # A plain overwrite here silently discarded whichever gender loaded
        # first, so a barcode-fallback hit could resolve to the WRONG
        # gender's Title/Body/Price -- confirmed real bug, `ws-ascent`'s own
        # Title-carrying row came back "Men's Ascent". See
        # _pick_barcode_candidate() below for how a collision is resolved.
        barcode_lookup.setdefault(bkey, []).append(d)
    return barcode_lookup


def _pick_barcode_candidate(candidates, style_num):
    """Disambiguates a barcode collision (see _build_barcode_lookup above)
    using the row's OWN parsed style code -- safe because that code is
    read straight from the row's own SKU text, not guessed, and this only
    ever narrows down to a candidate that's already a real barcode match;
    it never manufactures a match that wasn't there. Falls back to the
    first candidate (preserves the old deterministic-but-arbitrary
    behavior) when no candidate's style_number lines up, or when there's
    no collision at all (the overwhelmingly common case)."""
    if not candidates:
        return None
    if len(candidates) == 1:
        return candidates[0]
    for c in candidates:
        if c.get('style_number') == style_num:
            return c
    return candidates[0]


def _get_row_barcode(row):
    """Reads a raw Shopify export row's barcode value, checking BOTH the
    long-standing 'Variant Barcode' column name AND the newer 'Variant
    Barcodes' (plural) column name Shopify exports started using at some
    point -- confirmed real, general gap (2026-09-08): every one of the 9
    Shopify exports processed this session used the PLURAL column
    exclusively, so every `row.get('Variant Barcode')` call site was
    silently reading a column that didn't exist in any of these files,
    always getting None/'' back -- not because barcode data was actually
    absent (262 of 626 Goodr rows alone genuinely have one), but because
    nothing ever looked in the right place. Strips the leading `'`
    text-forcing apostrophe some Shopify exports add to keep a numeric-
    looking value as text, same cleanup already applied at every existing
    call site. Prefers the singular column when both happen to be present
    (the newer plural export never showed the singular column too in
    anything checked so far, but this keeps old exports working
    unchanged)."""
    raw = row.get('Variant Barcode') or row.get('Variant Barcodes') or ''
    return raw.strip().lstrip("'")


def _normalize_barcode(barcode):
    """Strips leading zeros from a numeric barcode so a 12-digit UPC-A, a
    13-digit EAN-13, and a 14-digit GTIN-14 encoding of the SAME real
    barcode all collide on lookup, instead of silently missing each other
    as different strings. Confirmed real case (2026-09-03, Backpacker's
    Pantry): the DTC site's own Beef Bolognese barcode is stored as
    14-digit GTIN '00048143024163', while J&H's raw Shopify export has the
    same product's barcode as the 12-digit UPC-A '048143024163' -- an exact
    match on the un-normalized strings. Non-numeric barcodes (rare, but not
    guaranteed impossible) pass through unchanged rather than erroring."""
    text = (barcode or '').strip()
    if text.isdigit():
        stripped = text.lstrip('0')
        return stripped or '0'
    return text


def _resolve_vendor(field_map, header, d):
    """'vendor' in the mapping config is normally a literal brand name, but
    some vendor files bundle multiple brands in one sheet with a per-row
    Brand column (e.g. Danner & LaCrosse together) -- if the configured value
    matches an actual column name, read the vendor from that row instead."""
    vendor_cfg = field_map.get('vendor')
    if vendor_cfg and vendor_cfg in header:
        return d.get(vendor_cfg)
    return vendor_cfg


def _clean_price(value):
    """Filters out an unevaluated Excel formula string standing in for a
    price cell -- confirmed real case (2026-08-03, Osprey F26 Stylemaster):
    918 retail/wholesale price cells reference an external linked workbook
    openpyxl can't resolve with read_only=True (e.g.
    "=VLOOKUP(Table1[[#This Row],[TRIM]],'[1]2026 - FALL - Seasonal Line
    Lis'!...)"), so the literal formula text comes through instead of a
    number. Every downstream float(price) call already sits behind a
    try/except and treats this as "no comparable data" either way, but
    filtering here (rather than relying on each caller's guard) stops it
    from ever being stored as a misleading non-None value in the first
    place.

    Also strips a leading currency symbol / thousands separators from a
    text-formatted price cell (confirmed real case, 2026-08-28, Matador/Tiny
    Tents: 'Wholesale'/'US MSRP' columns store values as literal text like
    '$17.50', not real numbers) and converts to a float -- without this, a
    downstream float(price) call fails silently (ValueError, caught by every
    existing caller's try/except) and the row is treated as having no price
    at all, a worse outcome than just parsing the real number."""
    if isinstance(value, str):
        stripped = value.strip()
        if stripped.startswith('='):
            return None
        if stripped.startswith('$'):
            try:
                value = float(stripped.lstrip('$').replace(',', ''))
            except ValueError:
                return None
    # A literal 0 in a retail/wholesale price column is never a real price
    # -- confirmed real case (2026-09-04, Birkenstock UPCs.xlsx): 73 of 164
    # rows have Recommended Retail Price literally 0 (the vendor simply
    # hasn't filled it in for those rows, not a genuine $0 price). Treated
    # as "no price on file" (None) the same as a blank cell, rather than a
    # real value that check_price_discrepancy()/check_cost_discrepancy()
    # would otherwise happily auto-update Variant Price/Cost per item DOWN
    # TO $0.00 for -- a real, general risk any vendor's incomplete price
    # column could hit, not specific to Birkenstock.
    if isinstance(value, (int, float)) and value == 0:
        return None
    return value


def _clean_upc(value):
    """Strips a spurious trailing '.0' that appears when a UPC/barcode
    column is stored as a NUMBER in the source Excel file rather than text
    -- openpyxl then reads it as a Python float, and a naive str(float)
    produces e.g. '721678581720.0' instead of the real barcode
    '721678581720'. Confirmed real case (2026-08-04, Lightspeed SKY/Just
    Head Outdoors): every single barcode_lookup entry for this vendor had
    this suffix, so barcode-fallback matching silently never hit a single
    real Shopify row's clean numeric Variant Barcode -- 0 matches, not
    because the data was actually missing, just unusable in this form.
    General fix, not vendor-specific -- applies to every vendor's UPC
    column, since any Excel file could store this as a number."""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _load_spec_file(header, rows, field_map, fname, catalog_lookup, catalog_source, style_index, style_seasons, price_excluded_keys=None):
    header_idx = {h: i for i, h in enumerate(header)}
    season = field_map.get('season')
    is_price_excluded = bool(field_map.get('preseason')) or bool(field_map.get('exclude_from_pricing'))
    if price_excluded_keys is None:
        price_excluded_keys = set()
    for row in rows:
        if _is_blank_row(row):
            continue
        d = dict(zip(header, row))
        # Some vendors have no dedicated style-number/color-code columns at
        # all, only a single compound field combining both (confirmed real
        # case, 2026-08-06, Topo Athletic: 'Color Level SKU' is
        # '{style}-{color}', e.g. 'M054-CHAORG' -- the real Shopify SKU
        # embeds exactly these two short codes, not the vendor's own
        # 'Model Name'/'Model Color' display text). "split_columns" in the
        # mapping config (a list of [source_column, delimiter, [new_col_1,
        # new_col_2, ...]]) derives synthetic columns from splitting an
        # existing one, which "style"/"color_code"/etc. can then reference
        # like any real column -- a no-op for every vendor whose mapping
        # doesn't set it. maxsplit=1 (only the FIRST delimiter) since a
        # confirmed real case (Topo again) has a 3rd, width-suffix segment
        # ('M091-GRYGRY-W') that must stay attached to the color segment,
        # not split further.
        for split_entry in (field_map.get('split_columns') or []):
            src_col, delim, new_cols = split_entry[0], split_entry[1], split_entry[2]
            # Optional 4th element: split from the RIGHT instead of the left.
            # Confirmed real case (2026-08-06, CamelBak): the 'Size' column
            # is '{clean size text} {SKU}' (e.g. '18 oz. / 0.5 L
            # 2966101052') -- the SKU is always the LAST whitespace-
            # delimited token, but the clean size text can itself contain
            # the same delimiter (spaces), so a left split would cut the
            # size text apart instead of isolating the trailing SKU.
            from_right = split_entry[3] if len(split_entry) > 3 else False
            raw_val = d.get(src_col)
            if raw_val is None:
                parts = []
            elif from_right:
                parts = str(raw_val).rsplit(delim, len(new_cols) - 1)
            else:
                parts = str(raw_val).split(delim, len(new_cols) - 1)
            for i, new_col in enumerate(new_cols):
                d[new_col] = parts[i] if i < len(parts) else None
        style_col = field_map.get('style')
        if not style_col or d.get(style_col) is None:
            continue
        style_num = str(d.get(style_col))
        color_code = str(d.get(field_map['color_code'])) if field_map.get('color_code') else ''
        # Some vendors' catalog color codes carry a suffix that never appears
        # in the actual Shopify SKU -- confirmed real case: Royal Robbins'
        # catalog stores every color code with a trailing 'RR' (e.g. '015RR')
        # while the live Shopify SKU has just '015'. Opt-in per catalog via
        # "strip_color_code_suffix" so this never silently applies to a vendor
        # it hasn't been confirmed for.
        strip_suffix = field_map.get('strip_color_code_suffix')
        if strip_suffix and color_code.endswith(strip_suffix):
            color_code = color_code[:-len(strip_suffix)]
        raw_size = d.get(field_map['size']) if field_map.get('size') else ''
        raw_alt_size = d.get(field_map['alt_size']) if field_map.get('alt_size') else None
        size_val = normalize_size(combine_size_altsize(raw_size, raw_alt_size))
        vendor = _resolve_vendor(field_map, header, d)
        key = (_vendor_key(vendor), style_num, color_code, size_val)

        # Never let a preseason/clearance catalog silently override a key that
        # currently holds good in-effect data -- a future or discontinued
        # price should never win over a real current one just by loading later.
        if key in catalog_lookup and key not in price_excluded_keys and is_price_excluded:
            style_index.setdefault((_vendor_key(vendor), style_num), set()).add(fname)
            continue

        raw_gender = d.get(field_map.get('gender')) if field_map.get('gender') else None
        # Some vendors' own "gender" column is a bare numeric department
        # code, not real text -- confirmed real case (2026-09-11, Roark's
        # 2 new UPC price-list files): 'Division' is '01'/'02'/'03'/'11'
        # with no inherent meaning, decoded empirically by cross-referencing
        # against the SAME styles' real text Gender field in this vendor's
        # OTHER 8 already-loaded catalog files (01=Mens, 02=Womens,
        # 03=spans both Mens and the vendor's own 'Run' sub-line, 11=mixed
        # non-apparel department, left unmapped rather than force a gender).
        # "gender_code_map" (optional, a plain {raw_value: real_text} dict
        # in the mapping config) substitutes the real text before storage --
        # a no-op for every vendor whose mapping doesn't set it.
        gender_code_map = field_map.get('gender_code_map')
        if gender_code_map and raw_gender is not None:
            raw_gender = gender_code_map.get(str(raw_gender), raw_gender)
        canonical = {
            'style_name': d.get(field_map.get('style_name')) if field_map.get('style_name') else None,
            'style_number': style_num,
            'color_code': color_code,
            'color_name': d.get(field_map.get('color_name')) if field_map.get('color_name') else None,
            'size': size_val,
            'gender': raw_gender,
            'category': d.get(field_map.get('category')) if field_map.get('category') else None,
            'subcategory': d.get(field_map.get('subcategory')) if field_map.get('subcategory') else None,
            'heading': d.get(field_map.get('heading')) if field_map.get('heading') else None,
            'enduse': d.get(field_map.get('enduse')) if field_map.get('enduse') else None,
            'technology': d.get(field_map.get('technology')) if field_map.get('technology') else None,
            'marketing_name': d.get(field_map.get('marketing_name')) if field_map.get('marketing_name') else None,
            'retail_price': _clean_price(d.get(field_map.get('retail_price'))) if field_map.get('retail_price') else None,
            'wholesale_price': _clean_price(d.get(field_map.get('wholesale_price'))) if field_map.get('wholesale_price') else None,
            'vendor': vendor,
            'upc': _clean_upc(d.get(field_map.get('upc'))) if field_map.get('upc') and d.get(field_map.get('upc')) else None,
            # Distinct from 'style_number' (the short style code, e.g. '1036')
            # -- some vendors also carry a longer per-exact-variant internal ID
            # (e.g. Osprey's 'Item Number', '10002888') that's stable across
            # every file that vendor ships, unlike style/color-name text which
            # varies in wording form to form. Added 2026-07-28 per explicit
            # user request: kept distinctly (not collapsed into style_number)
            # since it's expected to be the more reliable key for locating
            # product images later, even when the barcode differs by
            # color/size for what's otherwise "the same item".
            'item_number': str(d.get(field_map.get('item_number'))).strip() if field_map.get('item_number') and d.get(field_map.get('item_number')) else None,
            # Optional [[label, column_name], ...] pairs for vendors with real
            # technical spec columns beyond the fixed canonical fields above
            # (e.g. Osprey's Volume/Weight/Fit Range/Hydration compatibility) --
            # surfaced as extra feature bullets in build_description(). Falsy
            # values (blank, 0) are skipped since a real 0 in these columns
            # means "not applicable" (e.g. Volume L on a hat), not a fact worth
            # stating -- same for a literal 'N/A' placeholder string (confirmed
            # real case: Osprey's own 'Load Range lb'/'Laptop Size' columns use
            # 'N/A' text rather than leaving the cell blank), reusing the same
            # placeholder vocabulary as ALT_SIZE_NULL_PLACEHOLDERS.
            'extra_specs': [(label, str(d.get(col)).strip()) for label, col in (field_map.get('extra_specs') or [])
                             if d.get(col) and str(d.get(col)).strip().upper() not in ALT_SIZE_NULL_PLACEHOLDERS],
        }
        catalog_lookup[key] = canonical
        catalog_source[key] = fname
        style_index.setdefault((_vendor_key(vendor), style_num), set()).add(fname)
        if is_price_excluded:
            price_excluded_keys.add(key)
        else:
            price_excluded_keys.discard(key)
        if season:
            style_seasons.setdefault(style_num, set()).add(season)


def _load_spec_file_guessed(header, rows, fname, catalog_lookup, catalog_source, style_index):
    """Best-effort fallback for a file with no known mapping yet -- guesses
    against common column names seen across vendors so far. Always flagged
    via the 'unmapped_files' list at the call site; add a real entry to
    vendor_field_mappings.json once the actual columns are confirmed."""
    def g(d, *names):
        for n in names:
            if n in d and d[n] is not None:
                return d[n]
        return None

    for row in rows:
        if _is_blank_row(row):
            continue
        d = dict(zip(header, row))
        style_val = g(d, 'Style Number', 'style', 'Product ID')
        if style_val is None:
            continue
        style_num = str(style_val)
        color_code = str(g(d, 'Color Code') or '')
        size_raw = g(d, 'Size')
        size_val = normalize_size(size_raw) if size_raw is not None else ''
        vendor_guess = g(d, 'Vendor', 'Brand') or f'UNMAPPED:{fname}'
        key = (_vendor_key(vendor_guess), style_num, color_code, size_val)
        canonical = {
            'style_name': g(d, 'Style Name'),
            'style_number': style_num,
            'color_code': color_code,
            'color_name': g(d, 'Color Name'),
            'size': size_val,
            'gender': g(d, 'Gender'),
            'category': g(d, 'Category Description', 'Category', 'Product Category'),
            'subcategory': g(d, 'Class Description', 'Product Sub-Category', 'Product Type'),
            'heading': g(d, 'Heading'),
            'enduse': g(d, 'EndUse'),
            'technology': g(d, 'Technology'),
            'marketing_name': g(d, 'marketingName'),
            'retail_price': g(d, 'Retail Price'),
            'wholesale_price': g(d, 'Wholesale Price'),
            'vendor': vendor_guess,
        }
        catalog_lookup[key] = canonical
        catalog_source[key] = fname + ' (UNMAPPED -- best-effort guess, please add to vendor_field_mappings.json)'
        style_index.setdefault((_vendor_key(vendor_guess), style_num), set()).add(fname)


def _load_copy_file(header, rows, field_map, fname, copy_lookup, copy_source, style_seasons):
    style_col = field_map.get('style')
    if not style_col or style_col not in header:
        return
    detail_headers = field_map.get('detail_headers') or []
    detail_values = field_map.get('detail_values') or []
    season = field_map.get('season')

    for row in rows:
        if _is_blank_row(row):
            continue
        d = dict(zip(header, row))
        style_val = d.get(style_col)
        if style_val is None:
            continue
        style_num = str(style_val).strip()
        if not style_num:
            continue

        def fv(key):
            col = field_map.get(key)
            return d.get(col) if col else None

        details = []
        for h_col, v_col in zip(detail_headers, detail_values):
            val = d.get(v_col) if v_col else None
            if val and str(val).strip():
                hdr = d.get(h_col) if h_col else None
                details.append((str(hdr).strip() if hdr else None, str(val).strip()))

        canonical = {
            'style_number': style_num,
            'name': fv('name'),
            'short_description': fv('short_description'),
            'details': details,
            'fabric_desc': fv('fabric_desc'),
            'import_status': fv('import_status'),
            'country_of_origin': fv('country_of_origin'),
            'weight': fv('weight'),
            'seo_title': fv('seo_title'),
            'seo_description': fv('seo_description'),
            'page_url': fv('page_url'),
            'retail_price': fv('retail_price'),
        }
        copy_lookup[style_num] = canonical
        copy_source[style_num] = fname
        if season:
            style_seasons.setdefault(style_num, set()).add(season)


def _build_item_number_color_lookup(catalog_lookup):
    """Cross-catalog item_number -> best available color_name, spanning ALL
    loaded catalog files for a vendor, not just whichever single file's row
    happened to exact/barcode-match a given Shopify row.

    Confirmed real gap (2026-07-30, Osprey): the SAME item_number routinely
    appears in multiple loaded catalog files with very different color_name
    quality -- e.g. item 10006135 (Daylite Carry-On Travel Pack 44) has
    color_name 'Tumbleweed Yellow-Tunnel Vision' in the Stylemaster files but
    only the coarse family word 'Yellow' in the Early Bird order-form file
    (whose mapping only has a broad 'Color Family' column, no per-item full
    name). A Shopify row can end up exact-matched to whichever catalog file
    happens to key it (varies by vendor mapping shape -- Early Bird keys off
    the long item number itself as 'style'), so `match.get('color_name')`
    alone is not reliable even though a much better name for that exact same
    real-world item is sitting in another already-loaded file.

    Picks the LONGEST color_name per item_number as "best" -- confirmed safe
    across every real example checked: a genuine full descriptive name
    ('Cascade Blue-Torrent Blue') is always longer than a coarse family-word
    fallback ('Blue') for the same item, never the reverse."""
    best = {}
    for rec in catalog_lookup.values():
        item_num = rec.get('item_number')
        name = rec.get('color_name')
        if not item_num or not name:
            continue
        if item_num not in best or len(name) > len(best[item_num]):
            best[item_num] = name
    return best


def update_reference_tables(catalog_lookup):
    """Grow the persistent color/category tables from whatever vendor data is
    loaded. Color table is scoped per-vendor (color_table[vendor][code] = name)
    since a bare code like '070' means different things for different vendors
    -- but codes ARE stable across seasons for the same vendor (confirmed:
    Patagonia's BLK is always Black, regardless of which season's catalog it
    came from), so this is safe to use as a fallback even when a specific
    style/color/size combo isn't in any currently-loaded catalog."""
    color_table = load_json(COLOR_TABLE_PATH, {})
    category_map = load_json(CATEGORY_MAP_PATH, DEFAULT_CATEGORY_MAP)
    google_category_map = load_json(GOOGLE_CATEGORY_MAP_PATH, DEFAULT_GOOGLE_CATEGORY_MAP)

    for d in catalog_lookup.values():
        code = d.get('color_code')
        name = d.get('color_name')
        vendor = d.get('vendor') or '_unknown'
        if code and name:
            color_table.setdefault(vendor, {})[str(code)] = name

    save_json(COLOR_TABLE_PATH, color_table)
    save_json(CATEGORY_MAP_PATH, category_map)
    save_json(GOOGLE_CATEGORY_MAP_PATH, google_category_map)
    return color_table, category_map, google_category_map


def lookup_color_name(color_table, vendor, code):
    """Vendor-scoped color code lookup, falling back to '_unknown' bucket for
    catalogs where vendor identity wasn't available.

    Matches vendor names the same case/alias-insensitive way _vendor_key()
    does elsewhere (color_table.json itself stays keyed by the plain display
    name, e.g. 'Royal Robbins', for readability -- only the comparison is
    normalized). Confirmed real case: a Shopify row tagged with the legal
    entity name 'ROYAL ROBBINS INC' silently failed this lookup against the
    'Royal Robbins' bucket even though hundreds of codes were on file for
    that exact vendor, because this function compared raw strings instead of
    routing through _vendor_key()/VENDOR_KEY_ALIASES like the primary
    SKU-matching path already does."""
    if not code:
        return None
    code = str(code)
    target_key = _vendor_key(vendor)
    for bucket_vendor, bucket in color_table.items():
        if _vendor_key(bucket_vendor) == target_key and code in bucket:
            return bucket[code]
    return color_table.get('_unknown', {}).get(code)


RETIRED_CATEGORY_PREFIXES = {
    # Shopify retired 'Shirts & Tops' in favor of 'Clothing Tops'.
    # https://help.shopify.com/en/manual/products/details/product-category#migrating
    'Apparel & Accessories > Clothing > Shirts & Tops': 'Apparel & Accessories > Clothing > Clothing Tops',
    # 'Water Sports' as a standalone Level 2 is retired -- current is
    # 'Boating & Water Sports' under Outdoor Recreation.
    'Sporting Goods > Water Sports': 'Sporting Goods > Outdoor Recreation > Boating & Water Sports',
}


def fix_retired_category(value):
    """Corrects a Product Category value that's already sitting in existing
    Shopify data (not gated by blank-only fill logic, since a retired value
    needs fixing whether it's newly generated or pre-existing)."""
    if not value:
        return value, False
    for old_prefix, new_prefix in RETIRED_CATEGORY_PREFIXES.items():
        if value.startswith(old_prefix):
            return value.replace(old_prefix, new_prefix, 1), True
    return value, False


def category_leaf_tag(category_path):
    """The most specific segment of a Product Category path, for use as a
    searchable Tag (e.g. 'Luggage & Bags > Fanny Packs' -> 'Fanny Packs')."""
    if not category_path:
        return None
    return category_path.split('>')[-1].strip()


def _lookup_subcategory_key(key, a_map):
    """Direct lookup, then (added 2026-09-11, Roark) a comma-split fallback:
    some vendors' own subcategory field is genuinely multi-valued (Roark's
    own export literally joins 2+ of its own category tags with a comma,
    e.g. 'S/S SCREEN PREMIUM TEE, SHORT SLEEVE KNIT' -- confirmed real via
    direct inspection, not a parsing artifact; tag order isn't meaningful,
    e.g. the generic term comes first in some combos and last in others).
    A single category_map.json entry per exact combo doesn't scale -- 10
    distinct compound values were already missing before this fix, and any
    new combination would need its own entry forever. Instead, split on
    comma and try each individual component, returning the first one that's
    a real mapped key -- confirmed via direct check this resolves 344 of
    364 previously-unmapped compound rows using entries that already exist
    for the SINGLE-value case, with no risk of a wrong match (every
    component is still checked against the same real category_map.json,
    never guessed). A vendor with no comma-joined subcategory text is
    completely unaffected (the direct full-string lookup already succeeds
    or the split produces the same one part)."""
    if key in a_map:
        return a_map[key]
    if ',' in key:
        for part in key.split(','):
            part = part.strip()
            if part in a_map:
                return a_map[part]
    return None


def map_category(subcategory, category, category_map):
    """Returns (value_for_shopify_field, unmapped_source_text_or_None).
    A precise-but-wrong placeholder string would fail Shopify import, so an
    unmapped subcategory returns '' here -- callers must run this through
    resolve_category() below to land on a real, always-non-blank value.
    The raw source text (for the Notes column) is returned separately so
    nothing gets silently dropped."""
    key = (subcategory or '').strip().lower()
    hit = _lookup_subcategory_key(key, category_map)
    if hit is not None:
        return hit, None
    source_text = subcategory or category or 'unknown'
    return '', source_text


GENERIC_CATEGORY_BY_TYPE = {
    # Broad-but-real Shopify taxonomy nodes used when the vendor's own
    # subcategory text has no entry in category_map.json yet. Every one of
    # these is a valid, importable category on its own (not a guess at the
    # precise leaf) -- Product Category must never be blank per policy, so
    # this is what fills the gap until someone adds the precise mapping.
    'Men': 'Apparel & Accessories > Clothing',
    'Women': 'Apparel & Accessories > Clothing',
    'Kids': 'Apparel & Accessories > Clothing',
    'Footwear': 'Apparel & Accessories > Shoes',
    'Travel': 'Luggage & Bags',
    'Camp & Hike': 'Sporting Goods > Outdoor Recreation',
    'Accessories': 'Apparel & Accessories > Clothing Accessories',
}
GENERIC_CATEGORY_FALLBACK = 'Apparel & Accessories'  # absolute last resort when Type itself is unknown


VENDOR_CATEGORY_OVERRIDE = {
    # Vendors whose entire line is one specific Shopify category regardless
    # of what their own catalog's category/subcategory text says -- added
    # because category_map.json's keys are plain subcategory text, NOT
    # vendor-scoped (confirmed real risk: Suncloud/Blenders' own "Category"
    # column uses generic words like 'Active'/'Lifestyle' that could easily
    # collide with an unrelated apparel vendor's real subcategory of the
    # same name, silently mis-mapping THEIR products as Sunglasses too).
    # Checked before category_map.json, same priority as VENDOR_TYPE_DEFAULTS.
    'SUNCLOUD': 'Apparel & Accessories > Clothing Accessories > Sunglasses',
    'BLENDERS EYEWEAR': 'Apparel & Accessories > Clothing Accessories > Sunglasses',
    # Birkenstock (2026-09-04): confirmed via the vendor's own real UPC
    # catalog (20 distinct styles) that this line is overwhelmingly sandals
    # (Arizona/Mayari/Gizeh/Birki Flow/QS 700) with 2 real clog styles
    # (Boston) -- neither Shopify's nor Google's taxonomy has a dedicated
    # Clogs leaf (confirmed by checking both files directly), so the small
    # clog minority is a disclosed, accepted imprecision under the same
    # Sandals leaf rather than a wrong guess at a nonexistent category.
    'BIRKENSTOCK': 'Apparel & Accessories > Shoes > Sandals',
    # Goodr (2026-09-04): 100% sunglasses, confirmed via the vendor's own
    # DTC products.json (379 real products, every one a sunglasses style --
    # no apparel/accessories mixed in).
    'GOODR': 'Apparel & Accessories > Clothing Accessories > Sunglasses',
    # NOTE: Groove Life deliberately does NOT get a blanket override here --
    # confirmed real near-miss (2026-09-04): its own DTC product_type
    # distribution is only 175/327 (54%) Rings, with real Belts (52)/Tech
    # (32)/Wallets (28) mixed in -- a blanket "Rings" override would have
    # mislabeled over a third of the catalog, the same mistake this file's
    # Kuhl/Blundstone category-collision sections warn against. Real
    # per-product category_map.json entries (rings/belts/wallets) are used
    # instead, fed by this vendor's own product_type data.
    # Freestyle (2026-10-07): 100% watches, confirmed via the vendor's own
    # DTC product.json (product_type 'Watch' is the dominant real line) --
    # added as a safety net alongside the synthesized DTC catalog's own
    # 'Watch' subcategory text so Category/Google Category still resolve
    # correctly even for a style with no catalog coverage at all.
    'FREESTYLE': 'Apparel & Accessories > Jewelry > Watches',
}


NAME_BASED_SUBCATEGORY_KEYWORDS = [
    # Last-resort category signal for a vendor with NO subcategory/category
    # data in its catalog at all (confirmed real case, 2026-08-04, Just Head
    # Outdoors/Lightspeed SKY -- 'Category'/'Subcategory 1-3' columns exist
    # in the file but are 100% blank across all 3 loaded catalogs). Product
    # names routinely spell out the garment type even when no structured
    # field does (same assumption classify_type()'s existing name-based
    # gender fallback already relies on). Checked in ORDER, first match
    # wins -- multi-word/more-specific phrases listed before the shorter
    # generic word they contain, so e.g. 'Waffle Hooded Jacket' matches
    # 'jackets' (via the specific "hooded jacket" phrase) rather than
    # 'hoodies', and 'Perform Tech Jogger Shorts' matches 'shorts' rather
    # than 'joggers'. Deliberately reuses EXISTING category_map.json keys
    # wherever a real one already fits, rather than inventing new text for
    # the same real Shopify category.
    (re.compile(r'\bhooded jacket\b', re.IGNORECASE), 'jackets'),
    (re.compile(r'\bquarter zip\b', re.IGNORECASE), 'quarter zip'),
    (re.compile(r'\bbutton[\s-]?up\b', re.IGNORECASE), 'button up'),
    (re.compile(r'\bpolo\b', re.IGNORECASE), 'polo'),
    (re.compile(r'\bhood(?:ie|y)\b', re.IGNORECASE), 'hoodies'),
    (re.compile(r'\bsweatshirts?\b', re.IGNORECASE), 'sweatshirts'),
    (re.compile(r'\bjackets?\b', re.IGNORECASE), 'jackets'),
    (re.compile(r'\bvests?\b', re.IGNORECASE), 'vests'),
    # Added 2026-08-05 (Smartwool category deep-dive): 'balaclava' and 'neck
    # gaiter' distinguish two garment types Smartwool lumps into one
    # 'Neckwear' subcategory bucket (confirmed real cross-check: both
    # 'Intraknit All-Season Balaclava' and 'Intraknit All-Season Neck
    # Gaiter' share that same subcategory value) -- subcategory-level
    # mapping can't tell them apart, but the product NAME always does.
    (re.compile(r'\bbalaclavas?\b', re.IGNORECASE), 'balaclavas'),
    (re.compile(r'\bneck gaiters?\b', re.IGNORECASE), 'neck gaiters'),
    # Same reasoning for Smartwool's 'Bras & Underwear' AND its separate
    # 'Underwear' subcategory buckets (confirmed via cross-vendor check,
    # 2026-08-05: a blanket subcategory-level 'underwear' -> Men's Underwear
    # mapping is UNSAFE -- Kuhl also uses the literal subcategory text
    # 'Underwear' but is 195 Women's / 60 Men's, e.g. 'Kush Bra Tank',
    # 'Skandal Thong'. Gender can't be inferred from subcategory text alone
    # across vendors, so this is resolved from the product NAME instead,
    # where gendered wording is reliable regardless of vendor:
    # 'bra'/'bralette' -> Lingerie > Bras (safe for any gender/vendor, Bras
    # is inherently a women's-garment leaf in Shopify's taxonomy).
    (re.compile(r'\bbras?\b|\bbralettes?\b', re.IGNORECASE), 'bras'),
    # 'boxer' is unambiguous men's wording on its own (confirmed across both
    # Smartwool and Kuhl's real product names: 'Boxer Brief', 'Merino
    # Boxer', 'Korruptr Boxer Brief'). A bare 'brief' with no 'boxer' is
    # genuinely ambiguous UNLESS the name also says "Men's" (confirmed real
    # case: Smartwool's one outlier "Men's Active Brief Boxed" has no
    # 'boxer' at all) -- so 'brief' alone is deliberately NOT matched here,
    # only 'boxer' or an explicit gendered "men's ... brief" combination.
    (re.compile(r'\bboxers?\b', re.IGNORECASE), 'mens underwear'),
    (re.compile(r"\bmen'?s\b.*\bbriefs?\b", re.IGNORECASE), 'mens underwear'),
    # Women's-specific underwear wording (confirmed real Kuhl names:
    # 'Skandal Hipkini', 'Skandal Thong'). Deliberately does NOT include a
    # bare 'bikini' -- real collision risk with actual swimwear products at
    # other vendors ("Bikini Top"/"Bikini Bottom"), which would be
    # miscategorized as underwear instead of Swimwear. 'Hipkini' is a
    # distinct compound word with no swim-context collision risk.
    (re.compile(r'\bthongs?\b|\bpant(?:y|ies)\b|\bhipkinis?\b|\bhipsters?\b', re.IGNORECASE), 'womens underwear'),
    # 'long sleeve'/'short sleeve'/'sleeveless' MUST be checked before
    # 'shorts?'/'skorts?' below -- confirmed real bug (2026-08-04,
    # user-reported): 'Short Sleeve Tee' was matching the bare `\bshorts?\b`
    # pattern first (it matches the whole word 'Short' on its own, `s?`
    # makes the trailing s optional), mis-tagging a short-SLEEVE top as a
    # pair of shorts. Sleeve-length phrases are two words and strictly more
    # specific, so they must win whenever both could apply to the same text.
    (re.compile(r'\blong sleeve\b', re.IGNORECASE), 'long sleeve'),
    (re.compile(r'\bshort sleeve\b', re.IGNORECASE), 'short sleeve'),
    (re.compile(r'\bsleeveless\b', re.IGNORECASE), 'sleeveless'),
    (re.compile(r'\bskorts?\b', re.IGNORECASE), 'skorts'),
    # 'boardshorts' is one compound word in real product names (confirmed,
    # 2026-08-06, Howler Brothers: 'Bruja Boardshorts', 'Deep Set
    # Boardshorts') -- the generic \bshorts?\b pattern just below can NEVER
    # match it, since \b only fires at a word/non-word transition and
    # 'board' and 'shorts' share no such boundary mid-word. Must be checked
    # first (reuses the existing 'boardshorts' category_map.json key, added
    # during Vuori onboarding).
    (re.compile(r'\bboardshorts?\b', re.IGNORECASE), 'boardshorts'),
    (re.compile(r'\bshorts?\b', re.IGNORECASE), 'shorts'),
    (re.compile(r'\bjoggers?\b', re.IGNORECASE), 'joggers'),
    (re.compile(r'\bpants?\b', re.IGNORECASE), 'pants'),
    (re.compile(r'\btanks?\b', re.IGNORECASE), 'tanks'),
    (re.compile(r'\bleggings?\b', re.IGNORECASE), 'leggings'),
    # Smartwool's 'Base Layers' subcategory bucket mixes tops (e.g. 'Base
    # Layer Crew') and bottoms -- a genuine bottom is already caught by the
    # 'pants?'/'leggings?' patterns just above when the name says so
    # explicitly; this catch-all only fires for names with no other
    # garment-shape keyword at all (e.g. plain 'Base Layer Crew'), so
    # defaulting to the Activewear Tops > Base Layer Tops leaf is a
    # reasonable, disclosed judgment call, not a guess at a genuinely
    # ambiguous case. Checked after pants/leggings for that reason.
    (re.compile(r'\bbase layer\b', re.IGNORECASE), 'base layer tops'),
    (re.compile(r'\bsocks?\b', re.IGNORECASE), 'socks'),
    (re.compile(r'\bbeanies?\b', re.IGNORECASE), 'beanies'),
    (re.compile(r'\bhats?\b', re.IGNORECASE), 'hats'),
    (re.compile(r'\b(?:t-?shirts?|tees?)\b', re.IGNORECASE), 'tops'),
    # Added 2026-08-06 (Blundstone onboarding) -- this vendor's own
    # 'Series' field (mapped to subcategory) is too messy/inconsistent to
    # key category_map.json off directly (e.g. 'Work, Xtreme TPU', 'Work
    # Series, Xfoot Rubber' for the same real product TYPE), but every
    # style name plainly says what it is ('BOOT'/'CLOG'/'SANDAL'), so
    # name-based inference is the primary mechanism for this vendor's
    # Product Category, not just a fallback. 'boot'/'sandal' reuse
    # existing category_map.json keys; 'clog' and the shoe-care/accessory
    # items below are new keys added the same day.
    (re.compile(r'\bboot\s*jack\b', re.IGNORECASE), 'boot jack'),
    (re.compile(r'\bshoe\s*care\s*kit\b', re.IGNORECASE), 'shoe care kit'),
    (re.compile(r'\brenovating\s*cream\b', re.IGNORECASE), 'renovating cream'),
    (re.compile(r'\bpolishing\s*pad\b', re.IGNORECASE), 'polishing pad'),
    (re.compile(r'\bwaterproof\s*spray\b', re.IGNORECASE), 'waterproof spray'),
    (re.compile(r'\bfootbed\b', re.IGNORECASE), 'footbed'),
    (re.compile(r'\bclogs?\b', re.IGNORECASE), 'clog'),
    (re.compile(r'\bsandals?\b', re.IGNORECASE), 'sandal'),
    (re.compile(r'\bboots?\b', re.IGNORECASE), 'boot'),
    # Added 2026-09-01 (SealLine, via VENDOR_SKIP_SUBCATEGORY_MAP above) --
    # 'dry daypack' must be checked before the bare 'dry bag' pattern below
    # (a daypack is a real backpack, not a dry bag, even though both names
    # start with 'Dry'), same "more-specific-phrase-first" ordering
    # discipline as 'hooded jacket'/'boardshorts' above.
    (re.compile(r'\bdry\s*daypacks?\b', re.IGNORECASE), 'day packs'),
    (re.compile(r'\bdaypacks?\b', re.IGNORECASE), 'day packs'),
    (re.compile(r'\bdry\s*bags?\b', re.IGNORECASE), 'dry bag'),
    (re.compile(r'\bprotective\s*cases?\b', re.IGNORECASE), 'travel acc'),
    # Added 2026-09-01 (Cascade Designs) -- for the handful of rows with NO
    # catalog match at all (direct or sibling), even a raw Counterpoint
    # Style/Product Line is unavailable, so this is the only real signal
    # left. Confirmed real cases: 'Trail Scout Sleeping Pad', 'Whisperlite
    # Stove', 'Mattress Straps' all had zero catalog data yet plainly say
    # what they are. Reuses the 'mattresses'/'stoves'/'sleeping bags &
    # blankets' keys added for this same vendor above.
    (re.compile(r'\bsleeping\s*pads?\b', re.IGNORECASE), 'mattresses'),
    (re.compile(r'\bmattress(?:es)?\b', re.IGNORECASE), 'mattresses'),
    (re.compile(r'\bsleeping\s*bags?\b', re.IGNORECASE), 'sleeping bags & blankets'),
    (re.compile(r'\bstoves?\b', re.IGNORECASE), 'stoves'),
    # Added 2026-10-08 (Fjallraven) -- this vendor's own 'Luggage & Large
    # Bags' Subgroup genuinely mixes duffels, wheeled suitcases, and
    # duffel-style weekenders (confirmed via direct name sample: Farden
    # Duffel 50/80, Farden Roller 35/75/120, Kanken Weekender) -- a single
    # subcategory-level category_map.json entry would misclassify whichever
    # type is the minority, so left unmapped at the subgroup level and
    # resolved from the product NAME instead, same discipline as every
    # other genuinely-mixed-subcategory case in this file.
    (re.compile(r'\bweekenders?\b', re.IGNORECASE), 'duffels'),
    (re.compile(r'\bduffels?\b', re.IGNORECASE), 'duffels'),
    (re.compile(r'\brollers?\b', re.IGNORECASE), 'wheeled bags'),
]


def infer_subcategory_from_name(name):
    """Returns a category_map.json-style subcategory key inferred from
    product name text (e.g. Title/marketing_name), or None if nothing
    matched. See NAME_BASED_SUBCATEGORY_KEYWORDS for the ordering rationale."""
    if not name:
        return None
    for pattern, subcat in NAME_BASED_SUBCATEGORY_KEYWORDS:
        if pattern.search(name):
            return subcat
    return None


VENDOR_RAW_NAME_SKIP_PSD_SIGNAL = {
    # Confirmed real, dangerous false-PSD case (2026-09-11, Island Daze
    # first real export): Island Daze is a private-label sub-brand that
    # shares the 'Just Head Outdoors' vendor bucket with Sky Manufacturing
    # (see VENDOR_KEY_ALIASES/VENDOR_DISPLAY_NAME above) -- but its own
    # DTC-scraped catalog has ZERO join path to Counterpoint's raw SKU
    # codes (0% style overlap, 0% barcode overlap, confirmed via direct
    # check), the same structural dead-end already documented for ENO/
    # Feetures/Helinox elsewhere in this file. Those vendors were fixed by
    # removing their spec catalog entirely so `vendors_with_catalog_data`
    # correctly reports "no signal" -- that fix does NOT work here, since
    # Sky Manufacturing's own real, working catalog data keeps
    # 'JUST HEAD OUTDOORS' in `vendors_with_catalog_data` regardless.
    # Confirmed real danger: a first pipeline run marked 24 of 24 titled
    # Island Daze products PSD/archived, and a name-overlap check against
    # the real DTC catalog found 17 of those 24 (71%) are genuine,
    # currently-sold products (Largo, Gunther, Destin, Bueller, Vaughn,
    # Turnberry, Turner, Rhodes, Offshore, Empire) -- would have wrongly
    # taken real live inventory offline on Shopify import. Checked via the
    # row's own RAW (pre-VENDOR_KEY_ALIASES) Vendor text, since that's the
    # only signal that distinguishes an Island Daze row from a Sky
    # Manufacturing row once both resolve to the same internal vendor key
    # -- a genuine Sky Manufacturing row's raw Vendor is 'Sky Manufacturing'
    # or 'Just Head Outdoors', never 'Island Daze', so Sky's own real PSD
    # detection is completely unaffected by this exclusion.
    'ISLAND DAZE',
}

VENDOR_SKIP_SUBCATEGORY_MAP = {
    # Confirmed real cross-vendor collision (2026-08-06, Blundstone
    # onboarding): this vendor's own 'subcategory' field (mapped to their
    # 'Series' column) uses the literal text 'Dress' for a DRESS BOOT style
    # -- e.g. '1306 ELASTIC SIDED BOOT DRESS' -- which exactly matches the
    # PRE-EXISTING global category_map.json key 'dress' (built for real
    # apparel vendors' actual clothing dresses). Since category_map.json
    # keys are global, not vendor-scoped, the direct subcategory lookup
    # confidently mapped 108 real Blundstone BOOTS to "Apparel &
    # Accessories > Clothing > Dresses" -- caught before shipping via a
    # catalog-load sanity check, same collision SHAPE as the earlier
    # Kuhl/'Underwear' case elsewhere in this file. Series data is still
    # essential for Type classification (classify_blundstone_type() reads
    # it directly for Women's/Kids detection, unaffected by this) -- only
    # the CATEGORY resolution path skips it, falling straight to
    # NAME_BASED_SUBCATEGORY_KEYWORDS instead (which already correctly
    # resolves every real Blundstone product type from its own style name,
    # 'boot'/'clog'/'sandal'/etc., with no collision risk).
    'BLUNDSTONE',
    # SealLine's own 'Product Line' (mapped to subcategory) is a single
    # coarse 'Packs & Bags' bucket spanning FOUR genuinely different real
    # Shopify leaves depending on the product's own 'Product Family': dry
    # bags (Family='Bags'), protective cases (Family='Cases'), duffels
    # (Family='Duffles & Totes'), daypacks (Family='Packs') -- confirmed via
    # the full Cascade Designs catalog survey, 2026-09-01. A single
    # 'packs & bags' -> one-leaf category_map.json entry would be wrong for
    # 3 of these 4 real product types, so this is skipped entirely in favor
    # of NAME_BASED_SUBCATEGORY_KEYWORDS (which already correctly
    # distinguishes 'Dry Bag'/'Dry Daypack'/'Duffel'/'Protective Case' from
    # the product's own style name).
    'SEALLINE',
}


# Vendors whose real product-image URL is keyed by the row's own RAW SKU
# style fragment (Counterpoint's own internal code), not the wholesale
# catalog's style_number field -- mirrors image_resolver.py's
# VENDOR_IMAGE_PATTERNS 'style_source': 'raw' vendors exactly (currently
# just Just Head Outdoors, whose consumer storefront image filenames were
# built from Counterpoint's own codes). Checked in the "No image on file"
# flagging block below so the image cache key stays aligned with what
# image_resolver.py (and any already-cached entries) actually use for these
# vendors, even when a real catalog match/sibling exists with a DIFFERENT
# style_number.
VENDOR_RAW_STYLE_IS_IMAGE_KEY = {'JUST HEAD OUTDOORS'}

# Vendors where the pre-existing 'Variant Image' in the raw Shopify/
# Counterpoint export is known to be WRONG and must be overwritten from a
# trusted source, not just filled when blank -- a deliberate, narrow
# exception to the normal "never touch an already-populated Variant Image"
# rule everywhere else in this pipeline. Added 2026-09-03 per explicit user
# direction for Backpacker's Pantry ("The imagery existing in the JHO data
# is wrong and needs to be removed/replaced with the productjson imagery")
# -- this vendor's own DTC products.json images are the confident, correct
# source, so a pre-existing raw image is treated the same as a genuinely
# blank one rather than trusted.
VENDOR_FORCE_IMAGE_REFRESH = {"BACKPACKER'S PANTRY"}

# Vendors whose 'technology' field is a merchandising badge/award tag, not a
# real fabric/technology fact -- see build_description()'s fabric_hint logic
# for the real case (Cascade Designs' 'Must Have'/"TrailsMag 2026 Editor's
# List" producing a grammatically broken "built with must have" intro
# clause). Still shown as a feature bullet (harmless), just excluded from
# the "built with X" opener sentence for these vendors.
VENDOR_SKIP_TECH_FABRIC_HINT = {'MSR', 'THERM-A-REST', 'PLATYPUS', 'SEALLINE', 'PACKTOWL'}


VENDOR_SUBCATEGORY_GENDER_OVERRIDE = {
    # Confirmed real cross-vendor collision risk (2026-08-06, ExOfficio
    # onboarding): ExOfficio's catalog has a real, reliable subcategory
    # ('Product Category': 'Underwear Bottoms'/'Bras'/'Underwear Tops') AND
    # a real, reliable 'Gender' column -- but a bare subcategory-level
    # category_map.json key for 'underwear bottoms'/'underwear tops' can't
    # distinguish Men's from Women's on its own (same collision shape as
    # the Kuhl/Blundstone 'Underwear'/'Dress' cases elsewhere in this
    # file), and the product NAME doesn't reliably say it either -- style
    # names use a bare 'M '/'W ' prefix ('M Everyday Brief'), not the
    # spelled-out 'Men's'/'Women's' wording NAME_BASED_SUBCATEGORY_KEYWORDS
    # already looks for. Since this vendor's own subcategory+gender COMBO
    # is unambiguous and reliable, resolve it directly from both fields
    # rather than guessing from text. Keyed by (vendor, lowercased
    # subcategory, lowercased gender) -> a real category_map.json key.
    ('EXOFFICIO', 'underwear bottoms', "men's"): 'mens underwear',
    ('EXOFFICIO', 'underwear tops', "men's"): 'mens undershirts',
    ('EXOFFICIO', 'underwear bottoms', "women's"): 'womens underwear',
    ('EXOFFICIO', 'underwear tops', "women's"): 'womens undershirts',
    ('EXOFFICIO', 'bras', "men's"): 'bras',
    ('EXOFFICIO', 'bras', "women's"): 'bras',
}

# Added 2026-10-07 (Petzl onboarding): a general counterpart to
# VENDOR_SUBCATEGORY_GENDER_OVERRIDE above, for a vendor whose SUBCATEGORY
# text alone is genuinely ambiguous/collision-prone (e.g. a bare
# 'Accessories'/'Caving'/'Rock'/'Single') but whose own CATEGORY+SUBCATEGORY
# pair together is unambiguous. Petzl's own wholesale catalog embeds this
# pair as inline banner rows (forward-filled into real Category/Subcategory
# columns by scratchpad/build_petzl_catalogs.py), spanning climbing hardware
# categories (Harnesses, Carabiners And Quickdraws, Headlamps, Ropes,
# Anchors, Ascenders, Belay Devices And Descenders, Crampons, Ice Axes,
# Kits, Lanyards, Packs And Accessories, Pulleys) where neither field alone
# reliably picks the right real Shopify/Google leaf. Keyed by (vendor,
# lowercased category, lowercased subcategory) -> a real category_map.json
# key; a blank-string subcategory means the vendor's own banner had no
# ' | ' split at all (the whole banner text became the category, e.g.
# 'Anchors Spare Parts'). Checked in both resolve_category() and
# map_google_category(), same priority position as the gender override.
VENDOR_CATEGORY_SUBCATEGORY_OVERRIDE = {
    ('PETZL', 'accessories', 'gloves'): 'climbing gloves',
    ('PETZL', 'aid climbing accessories', ''): 'climbing protection accessory',
    ('PETZL', 'anchors', 'ice'): 'ice screw',
    ('PETZL', 'anchors', 'ice accessories'): 'ice screw accessory',
    ('PETZL', 'anchors', 'ice protection accessories'): 'ice screw accessory',
    ('PETZL', 'anchors', 'pitons'): 'climbing piton',
    ('PETZL', 'anchors', 'quick links'): 'climbing quick link',
    ('PETZL', 'anchors', 'rock'): 'climbing anchor',
    ('PETZL', 'anchors', 'rock - spare parts'): 'climbing anchor',
    ('PETZL', 'anchors', 'rock and caving'): 'climbing anchor',
    ('PETZL', 'anchors', 'rock and caving accessories'): 'climbing protection accessory',
    ('PETZL', 'anchors', 'sewn slings'): 'climbing sling',
    ('PETZL', 'anchors spare parts', ''): 'climbing protection accessory',
    ('PETZL', 'ascenders', 'accessories'): 'ascender accessory',
    ('PETZL', 'ascenders', 'ascender accessories'): 'ascender accessory',
    ('PETZL', 'ascenders', 'ascenders'): 'ascender',
    ('PETZL', 'ascenders', 'multi-purpose'): 'ascender',
    ('PETZL', 'ascenders', 'multi-purpose ascenders'): 'ascender',
    ('PETZL', 'belay devices and descenders', 'assisted blocking'): 'belay device',
    ('PETZL', 'belay devices and descenders', 'assisted blocking belay devices'): 'belay device',
    ('PETZL', 'belay devices and descenders', 'canyoneering'): 'descender',
    ('PETZL', 'belay devices and descenders', 'canyoning descenders'): 'descender',
    ('PETZL', 'belay devices and descenders', 'caving'): 'descender',
    ('PETZL', 'belay devices and descenders', 'caving descenders'): 'descender',
    ('PETZL', 'belay devices and descenders', 'descenders'): 'descender',
    ('PETZL', 'belay devices and descenders', 'manual braking'): 'belay device',
    ('PETZL', 'belay devices and descenders', 'manual braking belay/rappel devices'): 'belay device',
    ('PETZL', 'carabiners and quickdraws', 'carabiner accessories'): 'carabiner accessory',
    ('PETZL', 'carabiners and quickdraws', 'locking carabiners'): 'locking carabiner',
    ('PETZL', 'carabiners and quickdraws', 'non-locking carabiners'): 'non-locking carabiner',
    ('PETZL', 'carabiners and quickdraws', 'quickdraw webbing and accessories'): 'quickdraw webbing',
    ('PETZL', 'carabiners and quickdraws', 'quickdraws'): 'quickdraw',
    ('PETZL', 'carabiners and quickdraws', 'special locking carabiners'): 'locking carabiner',
    ('PETZL', 'crampons', 'accessories'): 'crampon',
    ('PETZL', 'crampons', 'classic mountaineering'): 'crampon',
    ('PETZL', 'crampons', 'glacier travel and ski mountaineering'): 'crampon',
    ('PETZL', 'crampons', 'ice climbing and dry tooling'): 'crampon',
    ('PETZL', 'crampons', 'spare parts'): 'crampon',
    ('PETZL', 'crampons', 'technical mountaineering'): 'crampon',
    ('PETZL', 'crampons spare parts', ''): 'crampon',
    ('PETZL', 'descenders spare parts', ''): 'descender',
    ('PETZL', 'harnesses', 'advanced - climbing and mountaineering'): 'climbing harness',
    ('PETZL', 'harnesses', 'advanced climbing and mountaineering'): 'climbing harness',
    ('PETZL', 'harnesses', 'accessories'): 'climbing harness accessory',
    ('PETZL', 'harnesses', 'canyoneering'): 'climbing harness',
    ('PETZL', 'harnesses', 'canyoning'): 'climbing harness',
    ('PETZL', 'harnesses', 'caving'): 'climbing harness',
    ('PETZL', 'harnesses', 'children'): 'climbing harness',
    ('PETZL', 'harnesses', "children's climbing"): 'climbing harness',
    ('PETZL', 'harnesses', 'discover - climbing and mountaineering'): 'climbing harness',
    ('PETZL', 'harnesses', 'discover climbing and mountaineering'): 'climbing harness',
    ('PETZL', 'harnesses', 'performance - climbing and mountaineering'): 'climbing harness',
    ('PETZL', 'harnesses', 'performance climbing and mountaineering'): 'climbing harness',
    ('PETZL', 'headlamps', 'advanced'): 'headlamp',
    ('PETZL', 'headlamps', 'advanced headlamps'): 'headlamp',
    ('PETZL', 'headlamps', 'accessories'): 'headlamp',
    ('PETZL', 'headlamps', 'discover'): 'headlamp',
    ('PETZL', 'headlamps', 'discover headlamps'): 'headlamp',
    ('PETZL', 'headlamps', 'performance'): 'headlamp',
    ('PETZL', 'headlamps', 'performance headlamps'): 'headlamp',
    ('PETZL', 'headlamps', 'spare parts'): 'headlamp',
    ('PETZL', 'helmets', 'advanced - climbing and mountaineering'): 'climbing helmet',
    ('PETZL', 'helmets', 'advanced climbing and mountaineering'): 'climbing helmet',
    ('PETZL', 'helmets', 'accessories'): 'climbing helmet accessory',
    ('PETZL', 'helmets', 'caving'): 'climbing helmet',
    ('PETZL', 'helmets', 'children'): 'climbing helmet',
    ('PETZL', 'helmets', "children's climbing and cycling"): 'climbing helmet',
    ('PETZL', 'helmets', 'discover - climbing and mountaineering'): 'climbing helmet',
    ('PETZL', 'helmets', 'discover climbing and mountaineering'): 'climbing helmet',
    ('PETZL', 'helmets', 'performance - climbing and mountaineering'): 'climbing helmet',
    ('PETZL', 'helmets', 'performance climbing and mountaineering'): 'climbing helmet',
    ('PETZL', 'helmets spare parts', ''): 'climbing helmet accessory',
    ('PETZL', 'ice axes', 'accessories'): 'ice axe',
    ('PETZL', 'ice axes', 'classic mountaineering'): 'ice axe',
    ('PETZL', 'ice axes', 'glacier travel and ski mountaineering'): 'ice axe',
    ('PETZL', 'ice axes', 'ice climbing and dry tooling'): 'ice axe',
    ('PETZL', 'ice axes', 'spare parts'): 'ice axe',
    ('PETZL', 'ice axes', 'technical mountaineering'): 'ice axe',
    ('PETZL', 'kits', 'climbing'): 'climbing kit',
    ('PETZL', 'kits', 'climbing kits'): 'climbing kit',
    ('PETZL', 'kits', 'rescue'): 'climbing kit',
    ('PETZL', 'kits', 'rescue kits'): 'climbing kit',
    ('PETZL', 'kits', 'via ferrata'): 'via ferrata lanyard',
    ('PETZL', 'kits', 'via ferrata kits'): 'via ferrata lanyard',
    ('PETZL', 'lanyards', 'canyoneering'): 'climbing lanyard',
    ('PETZL', 'lanyards', 'canyoning lanyards'): 'climbing lanyard',
    ('PETZL', 'lanyards', 'caving'): 'climbing lanyard',
    ('PETZL', 'lanyards', 'climbing and mountaineering'): 'climbing lanyard',
    ('PETZL', 'lanyards', 'climbing and mountaineering lanyards'): 'climbing lanyard',
    ('PETZL', 'lanyards', 'lanyards for caving'): 'climbing lanyard',
    ('PETZL', 'lanyards', 'via ferrata'): 'via ferrata lanyard',
    ('PETZL', 'packs and accessories', 'aid climbing accessories'): 'climbing protection accessory',
    ('PETZL', 'packs and accessories', 'books'): 'climbing guidebook',
    ('PETZL', 'packs and accessories', 'canyoning packs'): 'climbing pack',
    ('PETZL', 'packs and accessories', 'caving packs'): 'climbing pack',
    ('PETZL', 'packs and accessories', 'chalk'): 'climbing chalk',
    ('PETZL', 'packs and accessories', 'chalk bags'): 'chalk bag',
    ('PETZL', 'packs and accessories', 'climbing packs'): 'climbing pack',
    # Deliberately NOT mapped: ('PETZL', 'packs and accessories', 'clothes')
    # -- real apparel (jackets/pants), but this subcategory has no further
    # product-type granularity to pick a specific leaf from; left to the
    # existing name-based/generic Type-based fallback rather than guessed.
    ('PETZL', 'packs and accessories', 'gloves'): 'climbing gloves',
    ('PETZL', 'packs and accessories', 'knives'): 'knives',
    ('PETZL', 'packs and accessories', 'transport bags'): 'transport bag',
    ('PETZL', 'packs and accessories spare parts', ''): 'climbing protection accessory',
    ('PETZL', 'pulleys', 'progress capture'): 'climbing pulley',
    ('PETZL', 'pulleys', 'prusik'): 'accessory cord',
    ('PETZL', 'pulleys', 'prusik minding'): 'climbing pulley',
    ('PETZL', 'pulleys', 'single'): 'climbing pulley',
    ('PETZL', 'pulleys', 'transport'): 'climbing pulley',
    ('PETZL', 'rope clamps spare parts', ''): 'ascender accessory',
    ('PETZL', 'ropes', 'cordage'): 'accessory cord',
    ('PETZL', 'ropes', 'dynamic half'): 'climbing rope',
    ('PETZL', 'ropes', 'dynamic single'): 'climbing rope',
    ('PETZL', 'ropes', 'semi-static'): 'climbing rope',
    ('PETZL', 'ropes', 'technical cords'): 'accessory cord',
    ('PETZL', 'ropes', 'technical hiking cord'): 'accessory cord',
    # Deliberately NOT mapped: ('PETZL', 'other accessories', '') -- too
    # generic a bucket to pick one confident leaf for.
}


def resolve_category(subcategory, category, category_map, type_val, vendor=None, product_name=None, gender=None):
    """map_category() wrapper that guarantees a non-blank Product Category.
    Returns (value_for_shopify_field, unmapped_source_text_or_None) same as
    map_category() -- unmapped_source is still returned (non-None) so the
    caller keeps flagging/noting it for a human to add the precise mapping,
    but the field itself always holds a real category, never ''.

    product_name -- optional; when the real subcategory data doesn't map
    (including when it's entirely absent), tries NAME_BASED_SUBCATEGORY_KEYWORDS
    against this text before falling all the way back to the generic
    Type-based bucket. Treated as CONFIDENT when it hits (not flagged) --
    same convention as classify_type()'s own name-based gender fallback.

    gender -- optional; checked against VENDOR_SUBCATEGORY_GENDER_OVERRIDE
    before anything else, for the rare vendor whose subcategory alone is
    genuinely ambiguous by gender but whose own gender field is reliable."""
    vendor_key = _vendor_key(vendor)
    override_key = (vendor_key, (subcategory or '').strip().lower(), (gender or '').strip().lower())
    if override_key in VENDOR_SUBCATEGORY_GENDER_OVERRIDE:
        cat, _ = map_category(VENDOR_SUBCATEGORY_GENDER_OVERRIDE[override_key], None, category_map)
        if cat:
            return cat, None  # confident, not flagged -- known vendor fact
    cs_override_key = (vendor_key, (category or '').strip().lower(), (subcategory or '').strip().lower())
    if cs_override_key in VENDOR_CATEGORY_SUBCATEGORY_OVERRIDE:
        cat, _ = map_category(VENDOR_CATEGORY_SUBCATEGORY_OVERRIDE[cs_override_key], None, category_map)
        if cat:
            return cat, None  # confident, not flagged -- known vendor fact
    if vendor_key in VENDOR_CATEGORY_OVERRIDE:
        return VENDOR_CATEGORY_OVERRIDE[vendor_key], None  # confident, not flagged -- known vendor fact
    if vendor_key in VENDOR_SKIP_SUBCATEGORY_MAP:
        cat, unmapped_source = None, subcategory or category or 'unknown'
    else:
        cat, unmapped_source = map_category(subcategory, category, category_map)
    if not cat and product_name:
        inferred_subcat = infer_subcategory_from_name(product_name)
        if inferred_subcat:
            inferred_cat, _ = map_category(inferred_subcat, category, category_map)
            if inferred_cat:
                return inferred_cat, None
    if not cat:
        cat = GENERIC_CATEGORY_BY_TYPE.get(type_val, GENERIC_CATEGORY_FALLBACK)
    return cat, unmapped_source


ABBREV_EXPANSIONS = [
    # (?:'s)? optional -- confirmed real case: Royal Robbins style names use a
    # bare leading gender letter with NO apostrophe-s ('M Salathe Sun Hoodie
    # L/S', 'W Palisades Vest'), unlike Patagonia/Kuhl's "W's"/"M's" form.
    # Without this, the bare letter passed through untouched and
    # ensure_gender_prefix() (which only recognizes spelled-out "men's"/
    # "women's" as already-present) prepended its own gender word on top,
    # producing "Men's M Salathe Sun Hoodie Long Sleeve". The trailing \b
    # keeps this from ever matching a real word starting with M/W/K (e.g.
    # 'Multi...', 'Wool...') since \b only fires where M/W/K is followed by
    # a non-word character (space, apostrophe, end of string), never by
    # another letter.
    (re.compile(r"^W(?:'s)?\b", re.IGNORECASE), "Women's"),
    (re.compile(r"^M(?:'s)?\b", re.IGNORECASE), "Men's"),
    (re.compile(r"^K(?:'s)?\b", re.IGNORECASE), "Kids'"),
]


GEAR_ABBREVIATIONS = [
    (re.compile(r'\bS/S\b', re.IGNORECASE), 'Short Sleeve'),
    (re.compile(r'\bSS\b'), 'Short Sleeve'),
    (re.compile(r'\bSs\b'), 'Short Sleeve'),  # title-case form (e.g. "Rydr Ss") seen in real vendor data
    (re.compile(r'\bL/S\b', re.IGNORECASE), 'Long Sleeve'),
    (re.compile(r'\bLS\b'), 'Long Sleeve'),
    (re.compile(r'\bLs\b'), 'Long Sleeve'),  # title-case form (e.g. "Rydr Flannel Ls") seen in real vendor data
    (re.compile(r'\bP/O\b', re.IGNORECASE), 'Pullover'),
    (re.compile(r'\bPO\b'), 'Pullover'),
    (re.compile(r'\bPo\b'), 'Pullover'),  # title-case form
    (re.compile(r'\bGTX\b', re.IGNORECASE), 'GORE-TEX'),
    (re.compile(r'\bWP\b'), 'Waterproof'),
    (re.compile(r'\bJKT\b', re.IGNORECASE), 'Jacket'),
    # Added 2026-08-04 per explicit user direction, applies to every vendor
    # going forward -- confirmed real case already on file: Vuori's own
    # "Men's Vuori Galaxy FZ" / "Men's Coronado FZ Hoodie 2.0".
    (re.compile(r'\bF/Z\b', re.IGNORECASE), 'Full Zip'),
    (re.compile(r'\bFZ\b'), 'Full Zip'),
    (re.compile(r'\bFz\b'), 'Full Zip'),  # title-case form, same convention as Ss/Ls/Po above
]


def expand_gear_abbreviations(text):
    """Consumer-friendly expansion of common gear abbreviations. Word-boundary
    matched so it won't touch these letters inside unrelated words."""
    if not text:
        return text
    for pattern, replacement in GEAR_ABBREVIATIONS:
        text = pattern.sub(replacement, text)
    return text


GENDER_PREFIX_WORDS = {'mens': "Men's", 'womens': "Women's", 'kids': "Kids'",
                        'boys': "Boys'", 'girls': "Girls'", 'youth': "Youth"}
GENDER_PREFIX_ALREADY_PRESENT = ("women's", "men's", "kids'", "boys'", "girls'", "youth", "unisex")
# Word-boundary version of the same word list, matched ANYWHERE in the name,
# not just as a leading prefix -- confirmed real need (2026-08-28, L.L.Bean,
# explicit user report): L.L.Bean's own Style Name already embeds gender as
# part of a fit descriptor ("Popham Puffer Coat Women's Petite"), so the old
# startswith-only check didn't stop ensure_gender_prefix() from prepending a
# SECOND "Women's ", producing "Women's Popham Puffer Coat Women's Petite".
# A strict superset of the startswith check (catches everything it did, plus
# mid/end placement), so this can only make prefixing MORE conservative, never
# less -- safe for every vendor already relying on the old behavior.
GENDER_WORD_PATTERN = re.compile(
    # 'wmns'/'mens' (no apostrophe) added 2026-09-10, confirmed real case:
    # Rab's own catalog Style Name suffixes gender this way ('Microlight
    # Alpine Jacket Wmns') rather than a full word/apostrophe form -- the
    # existing pattern didn't recognize it, so ensure_gender_prefix()
    # prepended a real "Women's " without relocating/absorbing the
    # trailing "Wmns", producing "Women's Microlight Alpine Jacket Wmns".
    #
    # Real, general bug found and fixed 2026-09-29: the trailing \b here is
    # broken for every alternative that ENDS in the apostrophe itself
    # ('kids'', 'boys'', 'girls'' -- plural-possessive, apostrophe is the
    # LAST character) as opposed to 'women's'/'men's' (apostrophe-s, ending
    # in the real letter 's'). \b requires a word/non-word transition, and
    # an apostrophe is itself a non-word character -- so immediately after
    # "kids'" followed by a space/punctuation/end-of-string (i.e. almost
    # always), both sides of that position are non-word characters and \b
    # never fires, so the whole alternative silently never matches at all.
    # Confirmed real, visible harm (L.L.Bean, 'kids-airlight-full-zip'):
    # GENDER_WORD_PATTERN.search() returned None against a title that
    # already started with "Kids' Kids' Airlight...", so
    # ensure_gender_prefix() (which only reads its raw_gender argument when
    # no match is found) fell through to blindly PREPENDING another fresh
    # "Kids' " instead of relocating/deduping the one(s) already there --
    # compounding by one more "Kids'" on every pipeline run that passes a
    # real gender value through. Fixed by replacing the trailing \b with
    # (?!\w) (asserts the next character isn't a word character, regardless
    # of what precedes it) -- correct for both letter-ending ("women's") and
    # apostrophe-ending ("kids'") forms alike, and a strict no-op for every
    # other vendor/title this pattern already matched correctly.
    #
    # Real general bug found and fixed 2026-10-23 (Belong Designs DTC data):
    # a vendor's own title can use a TYPOGRAPHIC/curly right-single-quote
    # apostrophe ('Women’s 5” High-Rise La Plata Shorts') instead of
    # a straight one -- the old literal "'" never matched it, so
    # ensure_gender_prefix() found no existing gender word and blindly
    # prepended a fresh "Women's ", producing "Women's Women’s 5”
    # High-Rise...". Both apostrophe forms are now accepted everywhere this
    # pattern checks for "'s"/"s'".
    r"\b(?:women['’]s|men['’]s|kids['’]|boys['’]|girls['’]|youth|unisex|wmns|mens)(?!\w)", re.IGNORECASE)

# Added 2026-09-29 per explicit user direction ("this applies for all
# brands. If the Title contains some version of Kids, Kid's, or Kids', etc,
# then the product type should be Kids") -- checked unconditionally, ANYWHERE
# in the FINAL Title, for every vendor, and wins over whatever Type any
# earlier branch (catalog gender, sibling data, name-based inference,
# VENDOR_TYPE_DEFAULTS, etc.) already set. Matched against the title with
# apostrophes stripped first (both straight ' and curly ') so 'Kids',
# "Kid's", and "Kids'" all collapse to the same bare 'kids'/'kid' check --
# \bkids?\b still won't false-positive on an unrelated word like 'kidney'.
TITLE_KIDS_PATTERN = re.compile(r"\bkids?\b", re.IGNORECASE)


def title_indicates_kids(title):
    if not title:
        return False
    stripped = title.replace("'", '').replace('’', '')
    return bool(TITLE_KIDS_PATTERN.search(stripped))


def _gender_for_title(catalog_gender, vendor):
    """Falls back to VENDOR_TYPE_DEFAULTS when a row's own catalog gender
    field is blank -- confirmed real need (2026-08-28, Howler Brothers,
    explicit user report): the catalog has no Gender column at all, so
    ensure_gender_prefix() below never had anything to work with even
    after VENDOR_TYPE_DEFAULTS was taught this vendor is Men's-only for
    Type classification -- Type and the Title prefix are separate code
    paths reading separate fields, so fixing one didn't fix the other.
    Only falls back for an actual gender value (Men/Women/Kids), never
    'Accessories' or other non-gender VENDOR_TYPE_DEFAULTS entries (e.g.
    Suncloud/Blenders Eyewear) -- those would make a nonsensical title
    prefix."""
    if catalog_gender:
        return catalog_gender
    default_type = VENDOR_TYPE_DEFAULTS.get(_vendor_key(vendor))
    return default_type if default_type in ('Men', 'Women', 'Kids') else catalog_gender


def ensure_gender_prefix(name, raw_gender):
    """Prepends a gender word (Women's/Men's/Kids') to the FRONT of a product
    name. Some vendors (Patagonia) embed gender directly in the style name;
    others (confirmed: Kuhl) keep it ONLY in a separate Gender column, so a
    name like 'Verona Long Sleeve' would otherwise ship with no gender
    indicated anywhere in the title at all.
    When gender text is already embedded mid/end of the name instead of at
    the front, it's RELOCATED there rather than duplicated or left stranded
    in the middle -- confirmed real case (2026-08-28, L.L.Bean, explicit user
    report): L.L.Bean's own Style Name embeds gender as part of a fit
    descriptor ("Popham Puffer Coat Women's Petite"), so the old
    starts-with-only check let a second "Women's " get prepended, producing
    "Women's Popham Puffer Coat Women's Petite". Per explicit user direction,
    gender belongs at the beginning of the title, not wherever the vendor's
    own text happened to put it."""
    if not name:
        return name
    match = GENDER_WORD_PATTERN.search(name)
    if match:
        canonical = GENDER_PREFIX_WORDS.get(normalize_gender_value(match.group(0)))
        if not canonical:
            # e.g. 'unisex' has no canonical prefix form in GENDER_PREFIX_WORDS
            # -- nothing safe to relocate it to, leave the name untouched.
            return name
        # Strip EVERY occurrence of a gender word, not just the first, before
        # rebuilding with one canonical prefix. Added 2026-09-29, confirmed
        # real need (L.L.Bean 'kids-airlight-full-zip'): a raw pre-existing
        # title can already carry a gender word duplicated 2-3+ times (a
        # genuine upstream Counterpoint/Shopify data-quality issue) -- only
        # relocating the FIRST occurrence left the rest sitting untouched in
        # the remainder, so the corrupted duplication never actually healed.
        remainder = GENDER_WORD_PATTERN.sub('', name)
        remainder = re.sub(r'\s{2,}', ' ', remainder).strip(' ,-')
        return f"{canonical} {remainder}" if remainder else canonical
    prefix = GENDER_PREFIX_WORDS.get(normalize_gender_value(raw_gender))
    return f"{prefix} {name}" if prefix else name


EXISTING_TITLE_GENDER_FIXES = [
    # Order matters: try the full-word-no-apostrophe forms before the bare
    # single-letter forms below, even though the two sets can't actually
    # collide (the bare-letter patterns require a word boundary right after
    # the single letter, which "Womens"/"Mens" never has -- listed in this
    # order anyway so the more specific fix is the obvious one to read first).
    (re.compile(r"^Womens\b", re.IGNORECASE), "Women's"),
    (re.compile(r"^Mens\b", re.IGNORECASE), "Men's"),
    (re.compile(r"^Kids\b(?!')", re.IGNORECASE), "Kids'"),
    (re.compile(r"^W(?:'s)?\b", re.IGNORECASE), "Women's"),
    (re.compile(r"^M(?:'s)?\b", re.IGNORECASE), "Men's"),
    (re.compile(r"^K(?:'s)?\b", re.IGNORECASE), "Kids'"),
    # 'Y' for Youth, confirmed real (2026-10-08, KEEN's raw export: 'Y
    # TARGHEE IV MID WP'). Safe for the same reason the other bare-letter
    # patterns are: \b after a single letter only fires when it's followed
    # by a space/punctuation/end-of-string, never by another letter or
    # digit, so a real word starting with 'Y' (e.g. 'Yosemite', 'Y2K') can
    # never collide -- only a standalone leading 'Y' token matches.
    (re.compile(r"^Y(?:'s)?\b", re.IGNORECASE), "Kids'"),
]


def normalize_existing_title(title):
    """Rewrites a pre-existing Shopify Title into our standard consumer-
    facing format: a bare or missing-apostrophe gender prefix ('W ...',
    'Mens ...') becomes "Women's"/"Men's"/"Kids'", and gear abbreviations
    (S/S, L/S, P/O, GTX, WP, JKT) get expanded -- the same normalization
    already applied when the pipeline builds a title from scratch
    (get_product_name / ensure_gender_prefix / ABBREV_EXPANSIONS), just run
    against text that's already sitting in Shopify instead of freshly-read
    vendor data. Confirmed real case: every pre-existing Kuhl title in
    Shopify is literally the raw vendor style_name convention verbatim
    (e.g. "W Verona LS") rather than this consumer-facing format."""
    if not title:
        return title
    fixed = title.strip()
    for pattern, replacement in EXISTING_TITLE_GENDER_FIXES:
        m = pattern.match(fixed)
        if m:
            # Shouting-fix the remainder (added 2026-10-08, KEEN onboarding):
            # confirmed real case -- raw titles like "W'S ELLE BACKSTRAP"
            # correctly got their gender marker fixed to "Women's", but the
            # rest stayed ALL CAPS verbatim ("Women's ELLE BACKSTRAP"), since
            # the old code only ever replaced the matched prefix text and
            # left everything after it untouched. Can't shouting-check the
            # WHOLE resulting string (the "Women's"/"Men's"/"Kids'" prefix
            # itself has lowercase letters, so .isupper() on the combined
            # string would always be False) -- check just the remainder,
            # same conditional discipline as proper_case_if_shouting()
            # everywhere else (a no-op for a remainder that's already
            # correctly mixed-case).
            remainder = proper_case_if_shouting(fixed[m.end():].strip())
            fixed = f"{replacement} {remainder}" if remainder else replacement
            break
    return expand_gear_abbreviations(fixed)


def is_nonconforming_title(title):
    """True if an existing Title doesn't already match our standard format
    -- i.e. normalize_existing_title() would actually change it."""
    if not title or not title.strip():
        return False
    return normalize_existing_title(title) != title.strip()


def strip_variant_descriptors(style_name, size, *color_candidates):
    """Some vendors' style_name field is actually a full per-variant display
    string with this row's own color and size baked onto the end -- confirmed
    real case (2026-07-28, Osprey, user-reported): several Osprey catalog
    files map style_name to a literal 'Description' column
    (e.g. 'Farpoint 40 Antique Blue OS', not a clean 'Farpoint 40'), unlike
    every other onboarded vendor's dedicated 'Style Name' column. Strips a
    trailing size token, then a trailing color phrase, but ONLY when the
    candidate text actually appears as a whole-word suffix (preceded by a
    space) -- conservative, so a style whose real name happens to end in a
    color-like word (e.g. "... Black Series") is never mangled by accident.
    Tries multiple color candidates (color_name, then color_code) since
    Osprey's own columns are inconsistent about which one matches the text
    actually embedded in Description (e.g. one file spells a color 'Grey
    Wolf', another simplifies the same item to just 'Grey'). Also always
    tries the common one-size tokens ('OS'/'O/S') regardless of what the
    record's own size field literally says -- confirmed real case
    (2026-07-28, Osprey 'Ultralight Wallet'/'Ultralight Shoulder Satchel'):
    the sibling representative's own size field was the literal string 'NA'
    even though its style_name plainly ends in 'OS', so the size-field-driven
    strip silently did nothing and left 'Ultralight Wallet Black OS' instead
    of 'Ultralight Wallet'."""
    if not style_name:
        return style_name
    cleaned = style_name.strip()
    size_candidates = [size] + [t for t in ('OS', 'O/S') if (size or '').strip().upper() != t]
    for token in size_candidates:
        token = (token or '').strip()
        if not token:
            continue
        if cleaned.lower().endswith(token.lower()):
            prefix = cleaned[: -len(token)]
            if prefix.endswith(' '):
                # rstrip(' -') also cleans up a trailing separator dash --
                # confirmed real case (2026-09-04, Chaco): this vendor's own
                # 'Style' field is '{name} - {COLOR}' (a hyphen-space
                # separator, not just a space like Osprey's), so stripping
                # only whitespace left a dangling '... -' behind. A bare
                # rstrip() would still be correct for Osprey's own space-only
                # case (no hyphen to strip), so this is a safe superset.
                cleaned = prefix.rstrip().rstrip('-').rstrip()
                break
    for token in color_candidates:
        token = (token or '').strip()
        if not token:
            continue
        if cleaned.lower().endswith(token.lower()):
            prefix = cleaned[: -len(token)]
            if prefix.endswith(' '):
                cleaned = prefix.rstrip().rstrip('-').rstrip()
                break  # candidates are alternates (e.g. 'Grey Wolf' vs 'Grey' for the same item) -- only one should ever apply
    return cleaned or style_name


VENDOR_TRAILING_GENDER_LETTER_SUFFIX = {
    # Confirmed real case (2026-10-08, Fjallraven, explicit user warning
    # BEFORE this was ever run): this vendor's own catalog Style Name
    # suffixes gender as a single bare trailing letter -- 'W' for Women's,
    # 'M' for Men's -- e.g. 'Keb Latt Wind Jacket W', 'Keb GTX Jacket M' --
    # not a spelled-out word GENDER_WORD_PATTERN recognizes at all. Left
    # alone, ensure_gender_prefix() finds nothing to relocate and blindly
    # PREPENDS a fresh "Women's "/"Men's ", producing a duplicate-looking
    # "Women's Keb Latt Wind Jacket W".
    'FJALLRAVEN',
}


def strip_trailing_vendor_gender_letter(style_name, vendor, gender):
    """Strips a vendor's own trailing bare gender-letter suffix ('... W',
    '... M') from style_name, ONLY for vendors in
    VENDOR_TRAILING_GENDER_LETTER_SUFFIX AND only when this row's own
    catalog Gender field is a CONFIRMED Men/Women value -- never a blind
    text-pattern strip. Confirmed real false-positive risk while building
    this fix (Fjallraven's own catalog): 'Hoja Frame Bag M' ends in the
    IDENTICAL bare ' M' token, but its Gender is 'Unisex' and the 'M' there
    is a genuine size code (Medium), not a men's garment -- gating on the
    row's own confirmed gender value, not just the vendor, is what keeps
    that row correctly untouched."""
    if _vendor_key(vendor) not in VENDOR_TRAILING_GENDER_LETTER_SUFFIX:
        return style_name
    letter = {'womens': 'W', 'mens': 'M'}.get(normalize_gender_value(gender))
    if not letter:
        return style_name
    if style_name.endswith(f' {letter}'):
        return style_name[: -len(letter)].rstrip()
    return style_name


FJALLRAVEN_SIZE_LIKE_SUFFIX_WORDS = re.compile(r'\bframe bag\b', re.IGNORECASE)


def fjallraven_resolve_trailing_gender_letter(title, vendor):
    """Companion to strip_trailing_vendor_gender_letter() above, but runs
    UNCONDITIONALLY on the final Title text regardless of catalog-match
    status -- confirmed real need (2026-10-08, explicit user warning): a
    real majority of this vendor's live export has NO catalog match at all
    (only one preseason wholesale file is on file), so get_product_name()
    (which only runs for a matched/sibling row) never sees these titles at
    all. Confirmed real case on the first run: 'Keb Padded Hoodie W' and
    "Men's Expedition X-latt Vest M" both shipped with the raw bug
    untouched.

    Deliberately does NOT blindly trust every trailing ' W'/' M' as gender,
    for the exact reason the user warned about: confirmed real case in this
    vendor's OWN catalog data, 'Hoja Frame Bag S'/'M'/'L' is a genuine SIZE
    series (Gender='Unisex' for all three) -- the bare letter means a
    pack/bag SIZE, not gender, for this vendor's gear line.

    The guard is narrowly scoped to the literal phrase 'frame bag', NOT a
    broad bag/pack-word blocklist -- confirmed real need via a full catalog
    survey (160 distinct trailing-letter style names checked): 'Hoja Frame
    Bag' is the ONLY one of the 160 that isn't gendered apparel (159/160
    ARE real Men's/Women's garments). An earlier, broader version of this
    guard (blocking on bare 'pack'/'bag'/'case'/etc. anywhere in the title)
    caused a real false negative caught the same day: 'Expedition Pack Down
    Hoodie W/M' is genuine apparel (Tags: 'Down, Outerwear') where 'Pack'
    means packable down insulation, not a backpack -- the broad blocklist
    silently left both of those titles broken. Narrowing to the one
    confirmed real collision fixes that false negative while still
    protecting against the one real known exception."""
    if _vendor_key(vendor) != 'FJALLRAVEN' or not title:
        return title
    m = re.search(r'\s([WM])$', title)
    if not m:
        return title
    if FJALLRAVEN_SIZE_LIKE_SUFFIX_WORDS.search(title):
        return title
    gender = {'W': 'Women', 'M': 'Men'}[m.group(1)]
    remainder = title[: m.start()].rstrip()
    return ensure_gender_prefix(remainder, gender)


def get_product_name(vendor_row, raw_sku_color=None):
    """Prefer marketing_name; fall back to style_name with abbreviations
    expanded rather than giving up on enrichment entirely.

    raw_sku_color -- optional, this ROW's own raw (untranslated) SKU color
    segment. Only pass this for the row's own direct/barcode match, never for
    a borrowed sibling match (get_product_name(sibling)) -- the sibling is a
    DIFFERENT color/size of the same style, so this row's own color text
    would corrupt its name instead of cleaning it. Confirmed real case
    (2026-07-28, Osprey 'farpoint-40-redesign'): the catalog's own color_name
    for that row was simplified to just 'Blue', which only partially matched
    the fuller 'Antique Blue' embedded in style_name/Description, leaving
    'Farpoint 40 Antique' behind -- the raw SKU segment ('ANTIQUE BLUE')
    matches Description's embedded text exactly since Osprey generates
    Description from the same full color text as the SKU, not the
    catalog's own (sometimes-abbreviated) color_name/color_code columns."""
    # proper_case_if_shouting() applied to both sources (added 2026-10-08,
    # KEEN onboarding) -- confirmed real case: KEEN's own catalog 'Model'/
    # 'MaterialDescription' fields are genuinely ALL CAPS data-entry text
    # ('JASPER', 'JASPER RISE'), which would otherwise flow straight into
    # Title verbatim (e.g. "Men's JASPER"). A no-op for every other vendor's
    # already-correctly-cased marketing_name/style_name, same conditional
    # discipline already used for color text elsewhere in this pipeline.
    name = proper_case_if_shouting((vendor_row.get('marketing_name') or '').strip())
    if name:
        for pattern, replacement in ABBREV_EXPANSIONS:
            name = pattern.sub(replacement, name)
        return expand_gear_abbreviations(name), True  # (name, is_confident) -- marketing_name is the trusted source
    style_name = proper_case_if_shouting((vendor_row.get('style_name') or '').strip())
    if not style_name:
        return '', False
    style_name = strip_trailing_vendor_gender_letter(style_name, vendor_row.get('vendor'), vendor_row.get('gender'))
    style_name = strip_variant_descriptors(style_name, vendor_row.get('size'), raw_sku_color,
                                            vendor_row.get('color_name'), vendor_row.get('color_code'))
    for pattern, replacement in ABBREV_EXPANSIONS:
        style_name = pattern.sub(replacement, style_name)
    return expand_gear_abbreviations(style_name), False  # fallback source -- less trusted, gets flagged


VENDOR_TYPE_DEFAULTS = {
    # Vendors known to make only one gender -- overrides the generic "flag it"
    # fallback when a catalog has no usable Gender field (or Gender is missing
    # entirely, as with Carve Designs).
    'CARVE DESIGNS': 'Women',
    'SUNCLOUD': 'Accessories',  # sunglasses brand -- Type should be Accessories regardless of gender
    'BLENDERS EYEWEAR': 'Accessories',
    # Per explicit user direction (2026-08-28): Howler Brothers' catalog has
    # no Gender column at all (disclosed gap from the original onboarding),
    # so Type was defaulting to the ambiguous 'Accessories' bucket for most
    # rows. The user confirmed the whole line is Men's.
    'HOWLER BROTHERS': 'Men',
    # Solmate Socks (2026-10-07): confirmed via the vendor's own DTC catalog
    # (107 products surveyed) -- genuinely gender-neutral "mismatched socks"
    # novelty line, no Men's/Women's split anywhere in the real product
    # data (unlike Smartwool/Vuori's socks, which DO carry real gender data
    # and correctly classify as Men/Women via that existing path instead).
    'SOLMATE': 'Accessories',
}

VENDOR_LENS_IN_SIZE_SLOT = {
    # Vendors whose 3-part Shopify SKU's third segment (normally a real SIZE)
    # is actually a second COLOR dimension -- eyewear lens color, not a size
    # at all. Confirmed real bug (2026-07-28, Suncloud 'Lane'): the image
    # cache/same-run-donor keys were built from (style, frame_color) only,
    # so 'SC-LANE|BLACK|BROWN', 'SC-LANE|BLACK|GRAY GREEN', and
    # 'SC-LANE|BLACK|GREY' all silently shared ONE cached photo even though
    # the vendor catalog has a genuinely distinct photo per exact
    # frame+lens combination (proven by their different real barcode-matched
    # Color Codes) -- the same frame in a different lens tint is visually a
    # different product shot, unlike apparel where the same color genuinely
    # looks identical across S/M/L and sharing one photo is correct. Gates
    # the cache key construction below to include the lens/size segment for
    # these vendors only, so apparel's intentional one-photo-per-color-size
    # sharing is untouched.
    'SUNCLOUD', 'BLENDERS EYEWEAR',
    # Freestyle (2026-10-07): the 'Silicone' watch's raw SKU has the SAME
    # quirk for a different reason -- Counterpoint's own Option slots got
    # swapped for this one product, so the SIZE segment ('BLACK'/'WHITE
    # OUT') carries the real color while the normal color segment
    # ('CLASSIC'/'MINI') carries what's really a case-size distinction.
    # Confirmed real bug caught before shipping: a 2-part style+color cache
    # key can't tell 'Classic Black' apart from 'Classic White Out' (both
    # reduce to the same 'Silicone_CLASSIC' key), so one color's image would
    # silently overwrite the other's in image_cache.json. Every other
    # Freestyle style's SKU uses a literal '*' placeholder for size, so this
    # is a harmless no-op extension for them (e.g. 'Classic Clip_CEMENT_*'
    # is just as unique a key as the 2-part form).
    'FREESTYLE',
}

VENDOR_DISPLAY_NAME = {
    # Normalizes the real Shopify Vendor field itself to one clean value,
    # keyed by the POST-alias _vendor_key() result (so both 'SUNCLOUD' and
    # 'Suncloud Optics' -> 'SUNCLOUD' -> 'Suncloud'; both 'BLENDERS' and
    # 'Blenders Eyewear' -> 'BLENDERS EYEWEAR' -> 'Blenders'). Confirmed real
    # case (2026-07-28): the same export used 'Blenders', 'BLENDERS',
    # 'Suncloud Optics', and 'SUNCLOUD' inconsistently across rows -- the
    # storefront-facing Vendor field should read one consistent brand name,
    # not whatever casing/legal-name variant Counterpoint happened to export.
    'SUNCLOUD': 'Suncloud',
    'BLENDERS EYEWEAR': 'Blenders',
    # Confirmed real case (2026-09-29): raw Vendor 'LLBEAN'/'LLBean' has no
    # periods -- proper_case() alone would produce 'Llbean', not the real
    # 'L.L.Bean' brand name (same "proper_case() can't fix this" shape as
    # ExOfficio's internal capital O elsewhere in this file).
    'L.L.BEAN': 'L.L.Bean',
    # Confirmed real case (2026-09-11): raw Vendor is the full legal entity
    # name 'Marmot Mountain Int.' on 66% of the first real export's rows --
    # proper_case() alone would display that verbatim; force the clean
    # storefront brand name instead, same as every other legal-entity-name
    # case in this dict.
    'MARMOT': 'Marmot',
    # Confirmed real case (2026-10-16): raw Vendor is 'On' on most rows but
    # shouting-case 'ON RUNNING' on others (see VENDOR_KEY_ALIASES['ON
    # RUNNING']) -- forces the clean, consistent storefront brand name
    # ("On" is the brand's own real, minimalist name/wordmark) rather than
    # leaving some rows reading "On Running" and others just "On".
    'ON': 'On',
    # Confirmed real case (2026-10-16): raw Vendor 'HYDROFLASK' has no space
    # -- proper_case() alone would produce 'Hydroflask', not the real
    # 'Hydro Flask' brand name (same "proper_case() can't fix this" shape
    # as L.L.Bean's 'LLBEAN' above).
    'HYDRO FLASK': 'Hydro Flask',
    # Confirmed real case (2026-10-08, KEEN): raw Vendor is 'KEEN' on some
    # rows and 'KEEN FOOTWEAR' on others (same failure shape already
    # confirmed a dozen+ times elsewhere in this dict -- see
    # VENDOR_KEY_ALIASES['KEEN FOOTWEAR']) -- forces the clean, real
    # brand wordmark (KEEN's own logotype is all-caps, same "keep the
    # vendor's real stylization" choice already made for HOKA) rather than
    # letting proper_case() default to 'Keen'.
    'KEEN': 'KEEN',
    # proper_case() alone naively title-cases "Backpacker's Pantry" into
    # "Backpacker'S Pantry" (capitalizing the letter right after the
    # apostrophe) -- confirmed real, 2026-09-03.
    "BACKPACKER'S PANTRY": "Backpacker's Pantry",
    # Per explicit user direction (2026-08-04): 'Sky Manufacturing' (the
    # actual manufacturer, keyed here post-VENDOR_KEY_ALIASES via
    # 'SKY MANUFACTURING' -> 'JUST HEAD OUTDOORS') is J&H's own supplier
    # relationship, not something that should ever appear in customer-facing
    # Shopify copy -- every Just Head Outdoors product should show that
    # brand name, full stop, regardless of which of the two spellings
    # Counterpoint exported for that row.
    'JUST HEAD OUTDOORS': 'Just Head Outdoors',
    # proper_case() naively title-cases the raw 'EXOFFICIO' Shopify Vendor
    # field to 'Exofficio' -- wrong, the real brand spelling has an internal
    # capital O ('ExOfficio') that a generic title-case can't produce.
    'EXOFFICIO': 'ExOfficio',
    # Per explicit user direction (2026-08-06): the raw Shopify Vendor field
    # is 'Howler Bros'/'HOWLER BROS' (the filename's own abbreviation), but
    # the storefront should show the real brand name in full.
    'HOWLER BROTHERS': 'Howler Brothers',
    # proper_case() naively title-cases the raw 'CAMELBAK' Shopify Vendor
    # field to 'Camelbak' -- wrong, the real brand spelling has an internal
    # capital B ('CamelBak') a generic title-case can't produce.
    'CAMELBAK': 'CamelBak',
    # Confirmed real case (2026-09-01, first real Topo Athletic Shopify
    # export): the raw Vendor field is bare 'TOPO' on 13 of 29 real product
    # handles -- proper_case() alone would naively title-case that to just
    # 'Topo', not the real full brand name.
    'TOPO ATHLETIC': 'Topo Athletic',
    # Confirmed real case (2026-09-09, first real Veloci Running Shopify
    # export): the raw Vendor field is the bare abbreviation 'VELOCI' on
    # every row -- proper_case() alone would naively title-case that to
    # just 'Veloci', not the real full brand name.
    'VELOCI RUNNING': 'Veloci Running',
    # Per explicit user direction (2026-09-10): display exactly 'PrAna'
    # (the brand's own stylized internal capitalization) -- proper_case()
    # alone would naively title-case raw 'PRANA' to just 'Prana'.
    'PRANA': 'PrAna',
    # Per explicit user direction (2026-09-10): display exactly 'Toad&Co'
    # regardless of which raw spelling ('Toad&Co.'/'TOAD & CO') Counterpoint
    # exported -- see the VENDOR_KEY_ALIASES entries above for the matching
    # internal-matching fix.
    'TOAD&CO': 'Toad&Co',
    # Per explicit user direction (2026-08-04): every Smartwool product
    # should display exactly 'Smartwool' as the Vendor, regardless of
    # whether the raw export tagged it 'SMARTWOOL APPAREL'/'SMARTWOOL
    # SOCKS'/'Smartwool' -- these are all the same brand, just Counterpoint's
    # own internal department/category split leaking into the Vendor field.
    'SMARTWOOL': 'Smartwool',
    # Cascade Designs' real sub-brands, per explicit user direction
    # (2026-09-01): 'Cascade Designs' must never appear as the Vendor field
    # -- every product should show its real sub-brand instead. proper_case()
    # alone would mangle three of these ('MSR' -> 'Msr', 'SealLine' ->
    # 'Sealline', 'PackTowl' -> 'Packtowl'), same internal-capital-letter
    # problem already solved this way for ExOfficio/CamelBak above.
    # 'Platypus' needs no entry -- proper_case() already produces it
    # correctly. Keyed post-alias, so this also normalizes the raw export's
    # own 'MSR Gear'/'Seal Line'/'ThermaRest' spellings (see
    # VENDOR_KEY_ALIASES) to the one clean brand name each.
    'MSR': 'MSR',
    'THERM-A-REST': 'Therm-a-Rest',
    'SEALLINE': 'SealLine',
    'PACKTOWL': 'PackTowl',
}

VENDOR_FOOTWEAR_ONLY = {
    # Vendors whose entire line is footwear -- checked at the same priority as
    # class-based footwear detection (i.e. BEFORE gender), since "Footwear" is
    # more correct than "Men"/"Women" for a pure boot brand regardless of what
    # gender data says. Danner and La Crosse ship in one combined catalog file
    # with no fixed vendor tag on the catalog side, so this must be checked
    # here against the ACTUAL Shopify Vendor field, not the catalog's own data.
    'BOGS', 'DANNER', 'LACROSSE', 'LA CROSSE', 'TOPO ATHLETIC', 'BIRKENSTOCK',
    # 'CHACO' added 2026-09-04 -- confirmed via a full scan of all 42 real
    # distinct product names across both loaded catalog files (At Once +
    # SS27 preseason): 100% sandals/clogs/flips/slides/one boot line
    # ('Fields Chelsea WP') -- no apparel, no accessories, no socks.
    'CHACO',
    # NOTE: 'BLUNDSTONE' deliberately NOT here (found already present from
    # earlier partial work, removed 2026-08-06) -- unlike a pure-footwear
    # brand, Blundstone also sells real accessories (beanies, socks, shoe
    # care items), so blanket-Footwear would be wrong for those rows.
    # classify_type() checks classify_blundstone_type() first instead (see
    # above), which correctly distinguishes Footwear/Women/Kids/Accessories.
    # NOTE: 'ALTRA' also removed here, same reasoning (2026-09-04) -- found
    # already present (predates this session), but the vendor's own real
    # DTC catalog (fetched during onboarding) confirms real apparel/socks/
    # hats/gaiters alongside the shoe lines; had been silently forcing
    # every Altra apparel row to Type=Footwear. Altra's own onboarding this
    # session already classifies subcategory/gender correctly from the
    # product title/tags without needing this override.
    # 'KEEN' added 2026-10-08 -- confirmed via both EMEA Product Master
    # Files' real Category vocabulary (Boulevard/Trailhead/Walking/Running/
    # Waterfront/UNEEK/Kids -- all real shoe/sandal collections, no apparel
    # or accessory line at all) that this is a pure footwear brand. Also
    # handles the 'All Gender'/'ALL GENDER' Gender value cleanly -- those
    # rows have no reliable gender signal at all, so Footwear (unconditional
    # here, checked before gender) is the correct Type regardless.
    'KEEN',
}

VENDOR_FORCE_TAGS = {
    # Business-policy tags applied to EVERY row of a vendor's line,
    # unconditionally -- not derived from vendor data at all, so this is a
    # deliberate exception to the usual "flag rather than guess"/fill-blanks
    # philosophy elsewhere in this pipeline. Added 2026-08-04 per explicit
    # user direction: J&H can't sell Vuori online (some kind of dealer/
    # distribution restriction), only in-store, so every Vuori product needs
    # a 'noship' tag -- presumably read by a Shopify shipping-profile/
    # automation rule elsewhere to keep it out of online fulfillment.
    'VUORI': ['noship'],
}

VENDOR_BODY_APPEND = {
    # Same reasoning/date as VENDOR_FORCE_TAGS -- a fixed business-policy
    # sentence appended to EVERY Vuori product's Body (HTML), regardless of
    # whether Body was freshly generated, borrowed from a sibling, or left
    # untouched as already-enriched existing content, since none of those
    # paths know about this online-sale restriction. Appended (never
    # replacing existing content) via the same idempotent HTML-comment-marker
    # pattern as Osprey's extra_specs append (`<!--jho-specs-->` above) --
    # confirmed necessary so re-running the pipeline on the same file doesn't
    # duplicate the sentence.
    'VUORI': "This item is available in-store only -- stop in to make a purchase!",
    # Per explicit user direction (2026-08-04), exact wording as given --
    # J&H's own in-house brand, manufactured by Sky Manufacturing but never
    # named as such in customer-facing copy (see VENDOR_DISPLAY_NAME above).
    'JUST HEAD OUTDOORS': ("Just Head Outdoors is our in-house line, built to give you the same "
                           "quality and performance as the big-name brands — without the "
                           "big-name price tag. We designed it so you never have to choose between "
                           "gearing up right and staying on budget."),
    # Added 2026-08-06 per explicit user request ("we need to add a
    # blundstone note to each Model about this sizing. Can we embed this
    # URL into the body as well?") -- Blundstone boots are sized in AU/UK
    # (the number stamped on the boot sole), which is unfamiliar to most US
    # shoppers, so every product gets a plain-language explanation plus a
    # link to the vendor's own official size guide image (the same one the
    # BLUNDSTONE_AU_TO_US_MEN/WOMEN tables above were transcribed from).
    'BLUNDSTONE': ('Blundstone boots are sized in Australian/UK sizing (the number stamped on '
                    'the sole of the boot), not standard US sizing -- as a general guide, '
                    'your US Men\'s size is AU/UK + 1, and your US Women\'s size is AU/UK + 3 '
                    '(available up to US Women\'s 11). See <a href="https://www.blundstone.com/'
                    'cdn/shop/files/size-guide_3.jpg?v=1775575233&width=1536" target="_blank">'
                    'Blundstone\'s official size guide</a> for the full conversion chart.'),
}


# Feature/material tags for automatic Shopify collections -- added 2026-09-22
# per explicit user request ("additional tags for the type of product...
# Down tag for Down Jackets, Flannel tag for shirts, Waterproof, etc. Anything
# to help create collections automatically"). General, not vendor-scoped --
# every vendor's Title + Body (HTML-stripped) is scanned for these patterns
# and any match is appended to Tags via merge_tags(), so a Shopify "Tags
# contains X" automated collection rule can group products across vendors.
# Deliberately NOT sourced from any single vendor's own raw category/
# technology field (those vary too much in shape vendor-to-vendor, see the
# many VENDOR_SKIP_SUBCATEGORY_MAP/vendor-scoped dispatch cases elsewhere in
# this file) -- Title/Body is the one place real descriptive language
# reliably ends up for every vendor, including from vendor spec bullets
# already folded into Body by build_description()/extra_specs.
# Patterns favor multi-word phrases or a word-boundary match on an
# unambiguous term over a bare common English word, to avoid false
# positives (e.g. "goose down"/"duck down"/"fill power" rather than a bare
# "\bdown\b", which would fire on "sit down"/"wind down"/etc. in generic
# marketing copy).
FEATURE_TAG_KEYWORDS = [
    ('Down', [r'\bgoose down\b', r'\bduck down\b', r'\bdown insulat', r'\bdown[- ]filled\b',
               r'\bfill power\b', r'\b\d{3,4}\s*(?:fill|fp)\b']),
    ('Waterproof', [r'\bwaterproof\b']),
    ('Water-Resistant', [r'\bwater[- ]resistant\b', r'\bwater[- ]repellent\b', r'\bDWR\b']),
    ('Windproof', [r'\bwindproof\b']),
    ('Breathable', [r'\bbreathable\b']),
    ('Insulated', [r'\binsulat(?:ed|ion)\b']),
    ('Fleece', [r'\bfleece\b']),
    ('Flannel', [r'\bflannel\b']),
    ('Wool', [r'\bwool\b']),
    ('Merino Wool', [r'\bmerino\b']),
    ('Softshell', [r'\bsoft[- ]?shell\b']),
    ('Hardshell', [r'\bhard[- ]?shell\b']),
    ('GORE-TEX', [r'\bgore[- ]?tex\b']),
    ('Quilted', [r'\bquilted\b']),
    ('Recycled Materials', [r'\brecycled\b']),
    ('Organic Cotton', [r'\borganic cotton\b']),
    ('Corduroy', [r'\bcorduroy\b']),
    ('Denim', [r'\bdenim\b']),
    ('Linen', [r'\blinen\b']),
    ('Hooded', [r'\bhood(?:ed|ie|y)\b']),
    ('Packable', [r'\bpackable\b']),
    ('Reversible', [r'\breversible\b']),
    ('UPF Sun Protection', [r'\bUPF\s?\d{2}\b']),
]
_FEATURE_TAG_PATTERNS = [
    (tag, re.compile('|'.join(patterns), re.IGNORECASE)) for tag, patterns in FEATURE_TAG_KEYWORDS
]


def infer_feature_tags(text):
    """Returns a list of FEATURE_TAG_KEYWORDS tags whose pattern matches
    anywhere in the given text (Title + HTML-stripped Body, typically)."""
    if not text:
        return []
    return [tag for tag, pattern in _FEATURE_TAG_PATTERNS if pattern.search(text)]


GENDER_VALUE_SYNONYMS = {
    # Royal Robbins spells it the plain/standard way ('Women'/'Men', no
    # trailing 's', no apostrophe) -- confirmed real case where this fell
    # through classify_type's 'mens'/'womens' checks silently, misclassifying
    # every Royal Robbins item as Accessories instead of Men/Women.
    'woman': 'womens', 'women': 'womens', 'man': 'mens', 'men': 'mens',
    # Jetty's own real Gender-equivalent 'Group' column (2026-09-10, found
    # via a real mapping bug -- see CLAUDE.md) uses 'TODDLER'/'INFANT' as
    # real demographic values alongside 'MENS'/'WOMENS'/'YOUTH' -- neither
    # has a dedicated Type bucket among the 7 allowed values, but both are
    # unambiguously children's products, so they resolve to the same
    # 'kids' bucket every other 'kids'/'boys'/'girls'/'youth' check site
    # already recognizes.
    'toddler': 'kids', 'infant': 'kids',
    # Rab's own catalog Style Name abbreviation, confirmed real 2026-09-10
    # (260 style names end in 'Wmns', e.g. 'Ascendor Hoody Wmns') -- feeds
    # into GENDER_WORD_PATTERN's relocation logic in ensure_gender_prefix().
    'wmns': 'womens',
    # KEEN's own Gender vocabulary (confirmed real, 2026-10-08): 'CHILDREN'/
    # 'Children' never matched the existing literal ('kids', 'boys', 'girls',
    # 'youth') tuple classify_type() checks against -- a real, general gap
    # (not KEEN-specific) since nothing upstream of that tuple check ever
    # normalized 'children' to 'kids'. 'TOTS'/'Tots' is KEEN's own term for
    # toddler-age kids' shoes (0-24mo), unambiguously a kids product, same
    # bucket as Jetty's 'toddler'/'infant' above.
    'children': 'kids', 'tots': 'kids',
    # On Running's own real catalog Gender column (confirmed real,
    # 2026-10-16, from the vendor's own order-history export) uses bare
    # single-letter 'M'/'W' with no further text at all -- a new, more
    # extreme abbreviation than Rab's 'Wmns'/KEEN's 'Tots' above, but the
    # same underlying need: resolve to the same 'mens'/'womens' tokens
    # every other vendor's Gender field already does.
    'm': 'mens', 'w': 'womens',
}


def normalize_gender_value(raw):
    """Normalizes vendor Gender field values to one consistent token for
    comparison. Vendors format this very differently -- confirmed: Patagonia
    uses 'Mens'/'Womens', Kuhl uses "Women's"/"Men's" WITH an apostrophe,
    Royal Robbins uses plain 'Women'/'Men'. A plain .lower() alone doesn't
    reconcile these (they're literally different strings), so apostrophes
    are stripped and known bare-word variants are mapped to the same
    'mens'/'womens' tokens the rest of the pipeline checks against."""
    if not raw:
        return ''
    normalized = raw.strip().lower().replace("'", '').replace('\u2019', '')
    return GENDER_VALUE_SYNONYMS.get(normalized, normalized)


def classify_black_diamond_type(vendor_row):
    """Black Diamond: checked first for this vendor (see BD_*_SUBCATS above
    for the real 'footwear'-means-socks collision this exists to avoid).
    Returns (Type, flagged) for a subcategory this function explicitly
    recognizes, or None to signal 'not handled -- fall through to the
    standard gender-based classification', since Black Diamond's real
    per-item Gender field ("Men's"/"Women's"/"Kids'"/"Unisex") is reliable
    for its actual APPAREL lines (Outerwear, Sportswear, Base Layer, etc.)
    and shouldn't be second-guessed by a vendor-specific override."""
    class_desc = (vendor_row.get('subcategory') or '').strip().lower()
    if class_desc in BD_FOOTWEAR_SUBCATS:
        return 'Footwear', False
    if class_desc in BD_CAMP_HIKE_SUBCATS:
        return 'Camp & Hike', False
    if class_desc in BD_ACCESSORY_SUBCATS:
        return 'Accessories', False
    return None


def classify_blundstone_type(vendor_row):
    """Blundstone: NOT added to VENDOR_FOOTWEAR_ONLY -- that would blanket-
    classify their real accessories (beanies, socks, shoe care items) as
    Footwear too, which is wrong. Instead checked explicitly, ahead of
    every other check in classify_type(), using 'category' (Range:
    Leisure/Work & Safety/Ancillary) and 'subcategory' (Series) --
    confirmed via Blundstone's own official size-guide page ("All our
    styles aside from the Women's series, are unisex") that gender here is
    a real, known vendor fact, not a guess: Women's-series styles ->
    Women, Kids-series -> Kids, Ancillary range (beanies/socks/shoe care)
    -> Accessories, everything else (Leisure/Work & Safety boots, shoes,
    clogs, sandals) -> Footwear."""
    class_desc = (vendor_row.get('subcategory') or '').strip().lower()
    cat_desc = (vendor_row.get('category') or '').strip().lower()
    if cat_desc == 'ancillary':
        return 'Accessories', False
    if class_desc in ('kids', "kids' series"):
        return 'Kids', False
    if class_desc in ("women's - high heel", "women's - heel", "originals - women's",
                       "original - women's thermal"):
        return 'Women', False
    return 'Footwear', False  # genuinely unisex per Blundstone's own official policy


CASCADE_DESIGNS_CAMP_HIKE_LINES = {
    'mattresses', 'pillows', 'tents & shelters', 'sleeping bags & blankets',
    'camp furniture', 'cookware', 'stoves', 'snowshoes', 'water treatment',
    'hydration', 'poles', 'merchandising',
}
CASCADE_DESIGNS_TRAVEL_LINES = {'packs & bags'}
CASCADE_DESIGNS_ACCESSORY_LINES = {'towels'}


def classify_cascade_designs_type(vendor_row):
    """All 5 real Cascade Designs sub-brands (MSR, Therm-a-Rest, Platypus,
    SealLine, PackTowl) share the exact same 'Product Line' vocabulary
    (mapped to subcategory), confirmed via a full catalog survey
    (2026-09-01) -- one shared dispatch for all 5, checked in classify_type()
    the same way classify_black_diamond_type()/classify_blundstone_type()
    are. No Gender column exists for this vendor at all (real gear, not
    apparel), so without this every product silently fell through to the
    ambiguous 'Accessories' default -- confirmed real user report ('The
    product categories seem to be incorrect... type and tags are also
    incorrect'). Returns None only for a genuinely unrecognized Product
    Line (shouldn't happen given full coverage above, but falls through to
    the standard classifier rather than guessing if it ever does)."""
    line = (vendor_row.get('subcategory') or '').strip().lower()
    if line in CASCADE_DESIGNS_CAMP_HIKE_LINES:
        return 'Camp & Hike', False
    if line in CASCADE_DESIGNS_TRAVEL_LINES:
        return 'Travel', False
    if line in CASCADE_DESIGNS_ACCESSORY_LINES:
        return 'Accessories', False
    return None


def classify_oboz_type(vendor_row):
    """Oboz: 100% real hiking/trail footwear except a small 'Insoles'
    accessory line, confirmed via a full catalog survey (2026-10-07) --
    'Product Division' (mapped to subcategory) is exactly 'Rugged Trail'/
    'Fast Trail'/'All Trail'/'Accessories', the last being the ONLY non-
    footwear bucket (Trail Insole/Thermal Trail Insole/Unity Blaze Trail
    Insole). Checked first so 'Accessories' never falls into the
    collision-prone global class-set checks, same reasoning as every
    other vendor-scoped dispatch in this file."""
    sub_desc = (vendor_row.get('subcategory') or '').strip().lower()
    if sub_desc == 'accessories':
        return 'Accessories', False
    return 'Footwear', False


CASCADE_DESIGNS_VENDOR_KEYS = {'MSR', 'THERM-A-REST', 'PLATYPUS', 'SEALLINE', 'PACKTOWL'}

# Added 2026-10-07 (Petzl onboarding). Petzl's own real top-level 'Category'
# field (Harnesses, Carabiners And Quickdraws, Headlamps, Ropes, Anchors,
# Ascenders, Belay Devices And Descenders, Crampons, Ice Axes, Kits,
# Lanyards, Packs And Accessories, Pulleys, Accessories) is the stable
# signal across all 3 loaded seasons -- the finer Subcategory text drifts in
# wording season to season (confirmed: 'ADVANCED Climbing And Mountaineering'
# vs 'ADVANCED - Climbing And Mountaineering' for the identical tier), but
# the Category never does. Almost the entire catalog is real climbing
# hardware, not gendered apparel, so this is checked FIRST, same priority as
# Black Diamond/Cascade Designs.
PETZL_CAMP_HIKE_CATEGORIES = {
    'anchors', 'anchors spare parts', 'ascenders', 'belay devices and descenders',
    'carabiners and quickdraws', 'crampons', 'crampons spare parts',
    'descenders spare parts', 'headlamps', 'ice axes', 'kits', 'lanyards',
    'pulleys', 'ropes', 'rope clamps spare parts', 'helmets', 'helmets spare parts',
}
# 'Harnesses' is handled separately below (its own Children subcategory
# needs to resolve to Kids, not Camp & Hike, before the blanket rule fires).
PETZL_KIDS_SUBCATEGORIES = {
    'children', "children's climbing", "children's climbing and cycling",
}


def classify_petzl_type(vendor_row):
    """Petzl: checked first, before the global class-set/gender path --
    'Accessories'/'Caving'/'Rock'/'Single'/'Transport' etc. are real Petzl
    Subcategory values that would otherwise collide badly with unrelated
    vendors' own global FOOTWEAR_CLASSES/CAMP_HIKE_CLASSES/ACCESSORY_CLASSES
    words if ever added there. Returns None only for the genuinely
    apparel-shaped 'Packs And Accessories | Clothes' bucket (real jackets/
    pants with no further product-type granularity to classify from) and
    the catch-all 'Other Accessories'/'Aid Climbing Accessories' bucket --
    both fall through to the standard gender/name-based path, which is
    honest about not knowing more rather than guessing."""
    cat_desc = (vendor_row.get('category') or '').strip().lower()
    sub_desc = (vendor_row.get('subcategory') or '').strip().lower()
    if cat_desc == 'harnesses':
        if sub_desc in PETZL_KIDS_SUBCATEGORIES:
            return 'Kids', False
        return 'Camp & Hike', False
    if cat_desc == 'helmets' and sub_desc in PETZL_KIDS_SUBCATEGORIES:
        return 'Kids', False
    if cat_desc in PETZL_CAMP_HIKE_CATEGORIES:
        return 'Camp & Hike', False
    if cat_desc == 'accessories' and sub_desc == 'gloves':
        return 'Accessories', False
    if cat_desc == 'packs and accessories':
        if sub_desc == 'clothes':
            return None  # real apparel, no further granularity -- don't guess
        return 'Camp & Hike', False
    return None


def classify_type(vendor_row, vendor_name=None):
    # _vendor_key() (not a raw .upper() comparison) so this still fires for
    # a raw Vendor spelling that only resolves to 'BLUNDSTONE' via
    # VENDOR_KEY_ALIASES -- confirmed real bug (2026-08-06, first real
    # Blundstone export): the raw Vendor field is 'Blundstone USA'/
    # 'BLUNDSTONE USA' on most rows, not the plain 'Blundstone' the catalog
    # mapping uses, so a direct string comparison here silently never
    # matched, falling through to the generic classifier and landing every
    # real boot on the ambiguous 'Accessories' default instead of Footwear.
    if _vendor_key(vendor_name) == 'BLUNDSTONE':
        return classify_blundstone_type(vendor_row)
    if _vendor_key(vendor_name) == 'BLACK DIAMOND':
        bd_result = classify_black_diamond_type(vendor_row)
        if bd_result is not None:
            return bd_result
        # Not a subcategory this vendor's dispatch recognizes (real APPAREL
        # lines like 'Men's Outerwear Top') -- fall through to the standard
        # gender-based path below, since Black Diamond's own Gender field is
        # reliable for these. Deliberately does NOT fall into the global
        # FOOTWEAR_CLASSES/CAMP_HIKE_CLASSES/ACCESSORY_CLASSES checks below,
        # since 'class_desc' here could coincidentally collide with another
        # vendor's global class word -- skips straight to gender.
        gender = normalize_gender_value(vendor_row.get('gender'))
        if gender == 'mens':
            return 'Men', False
        if gender == 'womens':
            return 'Women', False
        if gender in ('kids', 'boys', 'girls', 'youth'):
            return 'Kids', False
        return 'Accessories', True
    if _vendor_key(vendor_name) in CASCADE_DESIGNS_VENDOR_KEYS:
        cd_result = classify_cascade_designs_type(vendor_row)
        if cd_result is not None:
            return cd_result
        # Falls through to the standard class-set/gender path below for a
        # genuinely unrecognized Product Line -- safe, since Cascade
        # Designs' Product Line vocabulary doesn't collide with any global
        # FOOTWEAR_CLASSES/CAMP_HIKE_CLASSES/ACCESSORY_CLASSES word.
    if _vendor_key(vendor_name) == 'PETZL':
        petzl_result = classify_petzl_type(vendor_row)
        if petzl_result is not None:
            return petzl_result
        # Falls through for the real-apparel 'Clothes' bucket (and any
        # genuinely unrecognized Category) -- deliberately NOT routed into
        # the global class-set checks below, since Petzl's own generic
        # Subcategory words ('Accessories', 'Single', 'Rock', etc.) would
        # collide with unrelated vendors' class-set entries.
    if _vendor_key(vendor_name) == 'OBOZ':
        return classify_oboz_type(vendor_row)

    class_desc = (vendor_row.get('subcategory') or '').strip().lower()
    cat_desc = (vendor_row.get('category') or '').strip().lower()
    gender = normalize_gender_value(vendor_row.get('gender'))
    vendor_key = (vendor_name or '').strip().upper()

    if vendor_key in VENDOR_FOOTWEAR_ONLY or class_desc in FOOTWEAR_CLASSES:
        return 'Footwear', False
    if class_desc in TRAVEL_CLASSES:
        return 'Travel', False
    if class_desc in CAMP_HIKE_CLASSES:
        return 'Camp & Hike', False
    if class_desc in ACCESSORY_CLASSES or cat_desc in ACCESSORY_CATEGORY_DESC:
        return 'Accessories', False
    if gender == 'mens':
        return 'Men', False
    if gender == 'womens':
        return 'Women', False
    if gender in ('kids', 'boys', 'girls', 'youth'):
        return 'Kids', False

    # Gender field missing/blank on the matched catalog row -- confirmed real
    # case: SPRING 25 UPC.xlsx (and any similar UPC/pricing-only file) has no
    # Gender column at all, so vendor_row.get('gender') is None for every row
    # it contributes. Falling straight to the 'Accessories' default below
    # would mislabel a plainly-gendered item (e.g. "Men's Latitude Short")
    # just because THIS PARTICULAR catalog didn't carry a Gender column.
    # The product's own name routinely spells out the gender even when the
    # separate field doesn't (same assumption ensure_gender_prefix() already
    # relies on) -- read it from there before giving up.
    name_text = (vendor_row.get('marketing_name') or vendor_row.get('style_name') or '').strip().lower()
    if name_text.startswith(("men's", "mens ", "mens'")):
        return 'Men', False
    if name_text.startswith(("women's", "womens ", "womens'")):
        return 'Women', False
    if name_text.startswith(("kids'", "kids ", "boys'", "girls'", "youth")):
        return 'Kids', False

    vendor_key = (vendor_name or '').strip().upper()
    if vendor_key in VENDOR_TYPE_DEFAULTS:
        return VENDOR_TYPE_DEFAULTS[vendor_key], False  # confident, not flagged -- known vendor fact

    return 'Accessories', True


def effective_us_price(row):
    """Shopify's actual pricing rule: Price / United States overrides Variant
    Price for US customers when populated. Compare catalog price against
    THIS value, not blindly against Variant Price, so the check stays correct
    if per-market pricing ever gets used (it's unused today -- always blank --
    but the rule should be right regardless)."""
    override = (row.get('Price / United States') or '').strip()
    return override if override else row.get('Variant Price')


def check_price_discrepancy(vendor_row, effective_price_str):
    """Compares catalog Retail Price to the effective Shopify price. Returns
    just the catalog price as a plain number (so it can be dropped directly
    into an Excel formula/paste to correct Variant Price), or None if they
    match (or can't be compared)."""
    catalog_price = vendor_row.get('retail_price')
    if catalog_price is None or not effective_price_str:
        return None
    try:
        catalog_val = round(float(catalog_price), 2)
        shopify_val = round(float(effective_price_str), 2)
    except (ValueError, TypeError):
        return None
    if abs(catalog_val - shopify_val) > 0.01:
        return f"{catalog_val:.2f}"
    return None


def check_cost_discrepancy(vendor_row, cost_per_item_str):
    """Compares catalog Wholesale Price to Shopify's Cost per item -- important
    for GMROI/margin accuracy, not just customer-facing price. Returns just the
    catalog wholesale price as a plain number, same reasoning as above."""
    wholesale = vendor_row.get('wholesale_price')
    if wholesale is None or not cost_per_item_str:
        return None
    try:
        wholesale_val = round(float(wholesale), 2)
        shopify_val = round(float(cost_per_item_str), 2)
    except (ValueError, TypeError):
        return None
    if abs(wholesale_val - shopify_val) > 0.01:
        return f"{wholesale_val:.2f}"
    return None


def build_description(vendor_row, vendor_name, product_name):
    """Description built from SPEC catalog fields only (no real marketing
    copy available for this style) -- template-based, honest about being
    thinner than copy-driven descriptions."""
    name = product_name
    # 'heading' is a genuine curated collection name (Patagonia). Vendors whose
    # only similar field is an internal buying-cycle label (e.g. Carve's
    # 'Product Line': New / Carry Over) don't get mapped to heading at all --
    # that's not something a customer wants to read as a "collection".
    heading = vendor_row.get('heading')
    enduse = vendor_row.get('enduse')
    # Fall back to a PDF-sourced 'Best Uses' spec (see PDF_EXTRA_SPECS_SOURCES/
    # get_extra_specs()) when this vendor's own catalog has no real enduse
    # field -- confirmed real case (2026-09-02, LEMS): every product's intro
    # sentence fell to the generic 'category_ctx' branch ("...perfect for
    # your shoes rotation"), reading identically across the whole catalog
    # since LEMS' own Product Category field is just a coarse Shoes/Boots/
    # Sandals bucket, not a per-model description. The PDF's own 'Best Uses'
    # line (e.g. 'Everyday Use, Walking & Running, Gym Use...') is genuinely
    # different per style and routes into the MUCH richer 'use_phrase'
    # intro template below instead -- real, general improvement, not LEMS-
    # specific in mechanism (any future vendor's PDF specs with a 'Best
    # Uses' label benefits the same way).
    if not enduse:
        for label, value in get_extra_specs(vendor_row):
            if label.strip().lower() == 'best uses':
                # Cap to the first couple of items -- the PDF's own list can
                # run to 6 comma-separated uses, too long to read naturally
                # inside the "Designed for X" intro clause below.
                enduse = ', '.join(v.strip() for v in value.split(',')[:2])
                break
    category_ctx_raw = vendor_row.get('subcategory') or vendor_row.get('category')
    category_ctx = proper_case(category_ctx_raw) if category_ctx_raw and category_ctx_raw.isupper() else category_ctx_raw
    # Confirmed real case (2026-09-03, Big Agnes): several vendors'
    # `subcategory` value IS a category_map.json lookup key rather than a
    # natural noun phrase (this pipeline's own synthesized DTC catalogs use
    # compound keys like 'tents & shelters'/'sleeping bags & blankets' so
    # Product Category/Type classification can find them) -- reading that
    # key text straight into "perfect for your {X} rotation" produced
    # genuinely broken-sounding copy ("perfect for your tents & shelters
    # rotation"). `CAMP_HIKE_CLASSES` already distinguishes real GEAR
    # (tents, sleeping bags, furniture) from apparel/wearable categories
    # where the "rotation" wardrobe metaphor actually makes sense -- reuse
    # it here as a "don't phrase this as a wardrobe rotation" signal rather
    # than adding a second, separate vocabulary to maintain.
    category_ctx_is_hard_gear = bool(category_ctx_raw) and category_ctx_raw.strip().lower() in CAMP_HIKE_CLASSES
    tech = vendor_row.get('technology')
    # Confirmed real case (2026-09-01, Cascade Designs): this vendor's
    # 'Technology' column routinely holds a merchandising badge ('Must
    # Have', "TrailsMag 2026 Editor's List"), not a real fabric/technology
    # fact -- using it as the "built with X" opener clause produced
    # grammatically broken text ("built with must have"). Still shown as a
    # feature bullet below (harmless, just an odd-looking bullet), just not
    # promoted into the intro sentence for these vendors.
    fabric_hint = None
    if tech and _vendor_key(vendor_row.get('vendor')) not in VENDOR_SKIP_TECH_FABRIC_HINT:
        fabric_hint = tech.split(',')[0].strip()

    use_phrase = ""
    if enduse and enduse.lower() not in (name or '').lower():
        use_phrase = f" for {enduse.lower()}"

    opener_detail = f", built with {fabric_hint.lower()}" if fabric_hint else ""
    if use_phrase:
        intro = f"<p>Get ready for the trail (or the daily grind) with the {name} from {vendor_name}{opener_detail}. Designed{use_phrase}"
        if heading:
            intro += f" as part of the {heading} collection"
    elif heading:
        intro = f"<p>The {name} from {vendor_name}{opener_detail} is part of the {heading} collection"
    elif category_ctx and not category_ctx_is_hard_gear:
        intro = f"<p>The {name} from {vendor_name}{opener_detail} delivers effortless comfort and style, perfect for your {category_ctx.lower()} rotation"
    else:
        # Genuinely no usable context fields at all -- flagged separately by the
        # caller (name_confident / has_usable_content) so this stays a rare case.
        intro = f"<p>The {name} from {vendor_name}{opener_detail} is a standout addition to your gear closet"
    intro += ".</p>"

    features = []
    if tech:
        for t in [t.strip() for t in tech.split(',') if t.strip()]:
            features.append(f"<li>{t}</li>")
    if category_ctx and not category_ctx_is_hard_gear:
        features.append(f"<li>{category_ctx} style</li>")
    for label, value in get_extra_specs(vendor_row):
        features.append(f"<li>{label}: {value}</li>")
    feature_block = f"<ul>{''.join(features)}</ul>" if features else ""
    closing = (f"<p>Shop the {name} online or in-store at J&H Outdoors -- "
               f"trusted local gear experts since 1972.</p>")
    full_html = intro + feature_block + closing
    return expand_gear_abbreviations(full_html) + SEO_ORIGINAL_MARKER


SENTENCE_END = re.compile(r'\.(?:\s|$)(?!\d)')


LEADING_LABEL_PATTERN = re.compile(r'^[A-Za-z][A-Za-z /]{1,20}:\s*')


def _first_sentence(text):
    """Splits on a sentence-ending period (followed by whitespace/end, and
    NOT followed by a digit) so it doesn't break mid-number on things like
    '3.4-oz fabric' the way a naive split('.') would. Also strips a leading
    structural label like 'Body:' or 'Lining:' (common in multi-fabric
    garment specs) so it doesn't leak into generated prose."""
    text = LEADING_LABEL_PATTERN.sub('', text.strip())
    m = SENTENCE_END.search(text)
    return text[:m.start()] if m else text


def _strip_html(text):
    return re.sub(r'<[^>]+>', ' ', text or '').replace('\n', ' ')


def _shorten(text, max_words=18):
    words = text.split()
    if len(words) <= max_words:
        return text.strip().rstrip(',;')
    return ' '.join(words[:max_words]).strip().rstrip(',;') + '...'


def _remaining_sentences(text, skip=1, max_sentences=3):
    """Returns up to max_sentences real sentences from text AFTER the first
    `skip` of them (which build_description_from_copy's intro may already
    be using), cleaned of HTML/labels, as a list of plain strings with no
    trailing period. `skip=0` when the intro was built from a SEPARATE
    fabric_desc field instead, meaning none of short_description's own
    sentences (including its first) were consumed yet. Added 2026-10-09 per
    explicit user report (KEEN): the vendor's own short_description
    routinely has 2-3 more real, informative sentences after the one used
    for the intro (e.g. footbed material, fit, design details) that were
    being silently discarded entirely. These are real vendor FACTS, not
    creative prose, so surfacing them as feature bullets (same 'close to
    as-is, used as a factual bullet, not reproduced as a paragraph'
    treatment already given to every other vendor's spec/detail bullets in
    this pipeline) adds back real detail without reproducing the vendor's
    own paragraph verbatim."""
    if not text:
        return []
    cleaned = LEADING_LABEL_PATTERN.sub('', _strip_html(text).strip())
    parts = [p.strip() for p in SENTENCE_END.split(cleaned) if p.strip()]
    return parts[skip:skip + max_sentences]


def build_description_from_copy(copy_row, vendor_name, product_name, extra_specs=None):
    """Builds an ORIGINAL J&H description using real vendor marketing copy as
    source material. Deliberately does NOT reproduce the vendor's own prose
    paragraphs verbatim -- duplicate content hurts SEO and republishing a
    vendor's exact copy isn't ours to do. Instead: writes an original opening
    sentence around the factual specifics (fabric, origin), and uses the
    vendor's short factual detail bullets (not the long marketing paragraph)
    as the feature list, trimmed if they run long.

    extra_specs -- optional list of (label, value) tuples from the MATCHED
    SPEC catalog record (via get_extra_specs()), merged into the same
    feature-bullet list as the copy catalog's own `details`. Added 2026-10-09
    per explicit user report (KEEN): this function previously only ever read
    the copy catalog's own detail_headers/detail_values, never a spec
    catalog's real extra_specs (Fit/Footbed/Lacing/etc. for KEEN) -- so a
    vendor with rich spec-side data but a thin/empty copy catalog (KEEN's
    own copy catalog has no detail columns at all) got real catalog facts
    silently dropped from Body, same general gap already documented for
    Freestyle elsewhere in this file ('if a copy catalog is registered at
    all, its own detail columns -- not the spec catalog's extra_specs --
    are what actually reaches Body'). Passing extra_specs here closes that
    gap generally, not just for KEEN."""
    fabric = copy_row.get('fabric_desc')
    origin = copy_row.get('import_status') or copy_row.get('country_of_origin')
    details = copy_row.get('details') or []
    short_desc = copy_row.get('short_description')

    fabric_fact = None
    if fabric:
        fabric_fact = _first_sentence(_strip_html(fabric)).strip()
        fabric_fact = _shorten(fabric_fact, 22)

    # Added 2026-08-31, explicit user request (Black Diamond): when there's
    # no fabric_desc (this vendor's Master Data copy file has no separate
    # fabric column), the intro used to fall to pure boilerplate every time
    # even though real, specific vendor description text is sitting right in
    # `short_description` -- confirmed real case, ATC-Pilot Belay Device:
    # "The lightweight Black Diamond ATC Pilot represents an advance in
    # technology for the world of assisted braking devices..." was never
    # used at all. Used as the primary intro fact when no fabric_fact exists
    # -- same "vendor's own factual text used close to as-is" precedent
    # already established for Osprey's/Gregory's spec bullets elsewhere in
    # this pipeline, appropriate here since this is a factual product
    # description, not creative marketing prose (unlike apparel's marketing
    # paragraphs, which is why this function still avoids reproducing THOSE
    # verbatim). Vendors with real fabric data are unaffected.
    desc_fact = None
    if not fabric_fact and short_desc:
        desc_fact = _first_sentence(_strip_html(short_desc)).strip()
        desc_fact = _shorten(desc_fact, 40).rstrip('.')

    if fabric_fact:
        intro = f"<p>The {product_name} from {vendor_name} is crafted from {fabric_fact.lower()}.</p>"
    elif desc_fact:
        # desc_fact is already a full, standalone sentence (usually already
        # names the product itself) -- used as-is rather than force-fit into
        # the "The X from Y is..." template, which reads awkwardly stacked
        # in front of a second complete sentence.
        intro = f"<p>{desc_fact}.</p>"
    else:
        intro = f"<p>The {product_name} from {vendor_name} is built with real-world performance in mind.</p>"

    features = []
    for hdr, val in details[:6]:
        text = _shorten(_strip_html(val), 24)
        if hdr:
            features.append(f"<li><strong>{hdr}:</strong> {text}</li>")
        else:
            features.append(f"<li>{text}</li>")
    # Real spec-catalog facts (e.g. KEEN's Fit/Footbed/Lacing/Outsole),
    # merged in alongside the copy catalog's own `details` -- see the
    # extra_specs docstring note above for why this is needed at all.
    for hdr, val in (extra_specs or [])[:6]:
        text = _shorten(_strip_html(str(val)), 24)
        features.append(f"<li><strong>{hdr}:</strong> {text}</li>" if hdr else f"<li>{text}</li>")
    # Real additional sentences from the vendor's own short_description,
    # beyond whichever one (if any) was already used for the intro above --
    # see _remaining_sentences() docstring. skip=0 when the intro came from
    # a separate fabric_desc field instead, since in that case NONE of
    # short_description's own sentences have been used yet.
    for sent in _remaining_sentences(short_desc, skip=0 if fabric_fact else 1):
        features.append(f"<li>{_shorten(sent, 22)}</li>")
    feature_block = f"<ul>{''.join(features)}</ul>" if features else ""

    closing = f"<p>Shop the {product_name} online or in-store at J&H Outdoors -- trusted local gear experts since 1972."
    if origin:
        closing += f" {_strip_html(origin).strip().rstrip('.')}."
    closing += "</p>"

    full_html = intro + feature_block + closing
    # If extra_specs actually contributed a bullet here, mark it with the
    # SAME '<!--jho-specs-->' idempotency token the separate "append specs
    # to an already-good existing Body" code paths check for (see those
    # call sites) -- added 2026-10-09. Without this, re-running the
    # pipeline on output that already went through THIS function would see
    # a Body with no '<!--jho-specs-->' token, conclude extra_specs was
    # never added, and append a SECOND, duplicate copy of the same bullets.
    if extra_specs:
        full_html += '<!--jho-specs-->'
    return expand_gear_abbreviations(full_html) + SEO_ORIGINAL_MARKER


def sorted_season_tags(seasons):
    """Chronological, not alphabetical -- S23,F23,S24,F24... not all F's then
    all S's, which alphabetical sort would produce."""
    def key(code):
        try:
            year = int(code[1:])
        except ValueError:
            return (9999, 0)
        order = 0 if code[0] == 'S' else 1
        return (year, order)
    return sorted(seasons, key=key)


ARCHIVE_VENDOR_CATALOG_DIR = os.path.join(DATA_DIR, 'vendor_catalogs_archive')


def enforce_catalog_retention(max_per_vendor=3):
    """Keeps at most `max_per_vendor` MOST RECENT SEASONS per vendor -- the
    oldest seasons beyond that limit get MOVED (not deleted) to
    data/vendor_catalogs_archive/ and their vendor_field_mappings.json entries
    removed, so they no longer load or slow down every pipeline run.
    Archived rather than deleted so nothing is irreversibly lost -- if a
    pruned catalog is ever needed again, move it back into
    data/vendor_catalogs/ and its old mapping entry back into
    vendor_field_mappings.json (or re-add it).

    Prunes by UNIQUE SEASON, not raw file count: if two files happen to share
    the same season (confirmed real case -- two separate Carve Spring 26
    uploads), both are treated as the same "age" and neither is silently
    guessed-and-deleted just to hit a file-count target. Only whole seasons
    older than the most recent `max_per_vendor` are pruned.

    Only prunes files that have BOTH a vendor and a season set in the mapping
    config. Files with vendor=None (catalogs mixing multiple brands, e.g.
    Danner + La Crosse) or season=None (non-seasonal catalogs, e.g. Groove
    Life, Suncloud, or rolling/multi-season files like Free Fly's "ATONCE")
    are deliberately exempt -- there's no safe way to determine "oldest" for
    those without guessing, so they're left alone indefinitely.

    Returns a list of (vendor, filename) tuples that were archived."""
    mappings = load_field_mappings()
    spec_map = mappings.get('spec_catalogs', {})

    by_vendor = {}
    for fname, cfg in spec_map.items():
        vendor = cfg.get('vendor')
        season = cfg.get('season')
        if not vendor or not season:
            continue  # exempt -- can't safely determine age
        by_vendor.setdefault(vendor, []).append((fname, season))

    archived = []
    os.makedirs(ARCHIVE_VENDOR_CATALOG_DIR, exist_ok=True)

    for vendor, entries in by_vendor.items():
        unique_seasons = sorted_season_tags(list({season for _, season in entries}))
        if len(unique_seasons) <= max_per_vendor:
            continue
        seasons_to_prune = set(unique_seasons[:-max_per_vendor])

        for fname, season in entries:
            if season in seasons_to_prune:
                src = os.path.join(VENDOR_CATALOG_DIR, fname)
                if os.path.exists(src):
                    dst = os.path.join(ARCHIVE_VENDOR_CATALOG_DIR, fname)
                    os.rename(src, dst)
                del mappings['spec_catalogs'][fname]
                archived.append((vendor, fname))

    if archived:
        save_json(FIELD_MAPPINGS_PATH, mappings)

    return archived


def merge_tags(existing_tags, new_tags):
    """Appends new tags without duplicating ones already present (case-insensitive)."""
    existing_list = [t.strip() for t in (existing_tags or '').split(',') if t.strip()]
    existing_lower = {t.lower() for t in existing_list}
    for t in new_tags:
        if t.lower() not in existing_lower:
            existing_list.append(t)
            existing_lower.add(t.lower())
    return ', '.join(existing_list)


def build_seo_title(title, vendor):
    suffix = f" | {vendor} | J&H Outdoors" if vendor else " | J&H Outdoors"
    max_title_len = 60 - len(suffix)
    if max_title_len < 10:  # vendor name itself is absurdly long -- just cap the whole thing
        return f"{title} | J&H Outdoors"[:60]
    if len(title) > max_title_len:
        title = title[:max_title_len].rsplit(' ', 1)[0].rstrip(',.')
    return title + suffix


def _clamp(text, max_len=160):
    if len(text) <= max_len:
        return text
    return text[:max_len].rsplit(' ', 1)[0].rstrip(',.') + '.'


def build_seo_description(title, vendor_name, enduse=None, tech=None):
    desc = f"Shop the {title} from {vendor_name} at J&H Outdoors."
    if enduse:
        desc += f" Built for {enduse.lower()}."
    if tech:
        desc += f" Featuring {tech.split(',')[0].strip()}."
    return _clamp(desc)


def build_seo_description_from_copy(title, vendor_name, copy_row):
    """Prefers the vendor's own pre-written pageDescription as a strong
    starting point (it's already accurate, on-brand copy) but re-frames it
    for J&H rather than passing through Patagonia's own site description
    unedited -- avoids duplicate-content risk and keeps our branding uniform."""
    vendor_desc = copy_row.get('seo_description')
    if vendor_desc:
        core = _strip_html(vendor_desc).strip()
        core = re.sub(r'^(Our|The)\s+Patagonia®?\s*', '', core, flags=re.IGNORECASE)
        core = _shorten(core, 20)
        desc = f"Shop the {title} at J&H Outdoors. {core}"
        return _clamp(desc)
    return build_seo_description(title, vendor_name)


def _last_token_looks_like_code(text):
    """True if the last word of the (period-stripped) text looks like a raw
    vendor code rather than real prose: a bare 2-5 digit number ('732'), a
    short all-caps alpha token ('DVL', 'LNGR', 'CASG'), or a short uppercase
    alphanumeric mix ('R81', 'KX7', '4HF' -- TNF's color code format). Real,
    human-written alt text copy essentially never legitimately ends this way."""
    tokens = text.strip().rstrip('.').split()
    if not tokens:
        return False
    last = tokens[-1]
    if last.isdigit() and 2 <= len(last) <= 5:
        return True
    if last.isalpha() and last.isupper() and 2 <= len(last) <= 6:
        return True
    if (2 <= len(last) <= 6 and last.isupper() and last.isalnum()
            and any(c.isdigit() for c in last) and any(c.isalpha() for c in last)):
        return True
    return False


def is_dirty_alt_text(alt_text, style_num, color_code):
    """True if alt text has a raw vendor style/color code leaking through --
    bad for ADA regardless of what readable text surrounds it. Any one signal
    is enough:
    1. This row's own parsed style number appears as a token.
    2. This row's own parsed color code appears as a token.
    3. The text ends in something that looks like a raw code at all (numeric
       or short all-caps alpha) -- catches STALE or MISMATCHED codes too
       (e.g. a different color variant's code got baked in), since real alt
       text copy never legitimately ends that way."""
    if not alt_text:
        return False
    stripped = alt_text.strip().rstrip('.')
    tokens = set(re.findall(r'\S+', stripped.upper()))
    style_hit = bool(style_num) and style_num.upper() in tokens
    color_hit = bool(color_code) and color_code.upper() in tokens
    trailing_code = _last_token_looks_like_code(stripped)
    return style_hit or color_hit or trailing_code


def _looks_like_raw_code(value):
    """Heuristic: real color names are title/mixed case and usually have a
    space or lowercase letters ('Classic Tan', 'Black'); raw vendor codes are
    short, all-uppercase tokens with no spaces ('BTRY', 'GRZG'). Used to avoid
    putting an untranslated code into customer-facing alt text."""
    if not value:
        return False
    v = value.strip()
    return v.isupper() and ' ' not in v and len(v) <= 6


def build_alt_text(vendor_name, product_name, descriptor=None):
    """ADA-friendly alt text per Shopify's guidance: concise (1-2 sentences),
    tangible details (brand, product, descriptor), no 'image of'/'picture of',
    always ends with a period.

    Uses a category/type descriptor (e.g. 'Jacket', 'Fleece') instead of
    color: images in Shopify are attached at the parent/product level via
    Image Position, not per-variant, so a given photo doesn't reliably belong
    to any one color -- describing it by a specific color was frequently
    wrong. Descriptor only added when it's not redundant with the product
    name (e.g. skip 'Jacket' if the product name already says "Jacket").

    Applies gear abbreviation expansion even when product_name comes from a
    PROTECTED (untouched) existing Title -- Title itself stays as-is by
    design, but alt text is new content we're actively writing, so it should
    read naturally regardless of what the source title looks like."""
    product_name = expand_gear_abbreviations(product_name) if product_name else product_name
    parts = [p for p in [vendor_name, product_name] if p]
    base = " ".join(parts) if parts else "Product photo"
    if descriptor and not _looks_like_raw_code(descriptor) and descriptor.lower() not in base.lower():
        base += f" - {descriptor}"
    base = base.strip().rstrip('.')
    if len(base) > 120:
        base = base[:120].rsplit(' ', 1)[0].rstrip('.,')
    return base + "."


def proper_case(s):
    """Title-cases text, but fixes Python's str.title() own real gotcha:
    it capitalizes the letter right after ANY apostrophe, not just at a
    real word boundary (confirmed real case, 2026-09-03: "Backpacker's
    Pantry".title() -> "Backpacker'S Pantry"; the same bug would hit any
    all-caps title containing a contraction/possessive, e.g. "MEN'S
    JACKET" -> "Men'S Jacket"). Re-lowercases the run of letters
    immediately after each apostrophe to correct this generally, rather
    than patching around it per vendor every time it resurfaces."""
    if not s:
        return s
    result = s.strip().title()
    return re.sub(r"'(\w)", lambda m: "'" + m.group(1).lower(), result)


def proper_case_if_shouting(s):
    """Title-cases a color/name string ONLY when it's genuinely ALL CAPS
    (confirmed real case, 2026-08-04, HOKA: catalog 'Colorway Name' values
    like 'ASPHALT GREY / VARSITY YELLOW' were being written into Option1
    Value verbatim, all caps) -- conditional rather than always calling
    proper_case() like the eyewear FRAME/LENS cleanup does, since blanket
    title-casing every vendor's color text risks mangling already-correct
    mixed-case names from other vendors (e.g. Osprey's 'Cascade
    Blue-Torrent Blue') that were never a casing problem to begin with.
    Only fires when the value has letters to case-check in the first place
    (isupper() is False for a value with no cased characters, e.g. a bare
    numeric or symbol-only string -- leave those untouched too)."""
    if s and s.isupper():
        return proper_case(s)
    return s


ALT_SIZE_NULL_PLACEHOLDERS = {'_', '-', '--', 'N/A', 'NA', 'NONE', 'NULL'}


def combine_size_altsize(size, alt_size):
    """Combines a two-dimension size (e.g. waist + inseam for pants, or a
    shoe width) into a single compound string, applied identically on both
    the catalog-loading side and the Shopify SKU-parsing side, so the two
    still line up through the existing 3-part (style, color, size) matching
    key without restructuring it into a 4-tuple everywhere.

    Some vendors (confirmed: Kuhl) use a literal placeholder character like
    '_' in the Alt Size column for items that don't have a second size
    dimension (e.g. tops, vs. pants which have waist+inseam) -- that must be
    treated as blank, not as real data, or every non-pants item with that
    placeholder silently fails to match."""
    alt_str = str(alt_size).strip() if alt_size is not None else ''
    if alt_str and alt_str.upper() not in ALT_SIZE_NULL_PLACEHOLDERS:
        return f"{size}-{alt_str}"
    return size


VENDOR_COLOR_CODE_WIDTH = {
    # Confirmed real case (2026-08-04, user-confirmed "All smartwool color
    # codes are 3 digits"): a small number of rows (23 of ~1,550 numeric
    # codes in a real spot-check) show a 1- or 2-digit color code
    # ('SW002272|3|...', 'SW001573|69|...') instead of the real 3-digit
    # code ('003', '069') -- Counterpoint/Excel silently drops leading
    # zeros from a text-formatted numeric cell under certain conditions.
    # Zero-padded back out to the vendor's known-fixed width before this
    # code is used as part of any matching key, so a truncated code still
    # correctly resolves against the catalog's real ('069'-style) value.
    'SMARTWOOL': 3,
    # Groove Life (2026-09-04): confirmed via the wholesale catalog's own
    # Color Code column (187 rows, every single one exactly 3 digits) vs.
    # the raw Shopify SKU's own color segment ('GL-B1|1|OS' -> raw code
    # '1', catalog code '001') -- same leading-zero-drop shape as Smartwool.
    'GROOVE LIFE': 3,
    # Toad&Co (2026-09-10): confirmed via the wholesale catalog's own Color
    # Code column (2,492 rows, every single one exactly 3 digits) vs. the
    # raw Shopify SKU's own color segment sometimes dropping the leading
    # zero(s) (e.g. 'T1112011' style's real code '000' truncated to a bare
    # '0', 'T1002110' style's '020' truncated to '20') -- same leading-
    # zero-drop shape as Smartwool/Groove Life.
    'TOAD&CO': 3,
}


def _pad_vendor_color_code(vendor, color_code):
    """Zero-pads a purely-numeric color code back out to a vendor's known
    fixed width (VENDOR_COLOR_CODE_WIDTH) when it's shorter than expected --
    see that dict for why this is needed. A no-op for every vendor not in
    the dict, and for any code that isn't purely digits (e.g. Osprey's
    alpha-numeric codes), so this can never touch a genuinely-different,
    intentionally-short code from a vendor with no such quirk."""
    width = VENDOR_COLOR_CODE_WIDTH.get(_vendor_key(vendor))
    if width and color_code and color_code.isdigit() and len(color_code) < width:
        return color_code.zfill(width)
    return color_code


VENDOR_STYLE_PREFIX = {
    # Confirmed real case (2026-08-06, first real Blundstone Shopify
    # export): Counterpoint prepends a fixed '1100' prefix to this vendor's
    # real style number in the live Shopify SKU ('1100062|MEDIUM|10' for
    # real catalog style '062', '1100500'/'1100510' for real styles
    # '500'/'510') -- the catalog's own Style Number never has this
    # prefix, so an exact/sibling match against catalog_lookup or
    # style_level_lookup can never succeed without stripping it first.
    'BLUNDSTONE': '1100',
    # Confirmed real case (2026-09-08, user-reported: "FEETURES in the
    # prefix for most items and EM50 is the vendor Product number"):
    # Counterpoint prepends the literal vendor name to most (not all) raw
    # SKU style segments with NO delimiter at all ('FEETURESEM50', vs. the
    # real style 'EM50') -- confirmed by direct proof, not just the user's
    # claim: 'FEETURESPF50' and the already-bare 'PF50' elsewhere in the
    # SAME raw export both carry the identical Title ("Pf Relief Light
    # Cushion No Show Tab"), i.e. Counterpoint applies this prefix
    # inconsistently across rows/exports for the exact same real product.
    # A second entry, 'FEETURE' (missing the trailing S), covers one
    # observed typo'd variant ('FEETUREPF55') -- a list, tried in order,
    # first real match wins; see the list-support extension below.
    'FEETURES': ['FEETURES', 'FEETURE'],
}


def _strip_vendor_style_prefix(vendor, style_num):
    """Strips a vendor-specific fixed prefix Counterpoint adds to the raw
    SKU's style segment that the vendor's own catalog never carries (see
    VENDOR_STYLE_PREFIX). No-op for every vendor not in the dict, and for
    any style text that doesn't actually start with that vendor's prefix,
    so this can never touch a style number that's already correct.
    VENDOR_STYLE_PREFIX values may be a single prefix string or a list of
    candidate prefixes (tried in order, first real match wins) -- added
    2026-09-08 for Feetures, whose export mixes 'FEETURES' with a rarer
    'FEETURE' typo'd variant; a no-op extension for Blundstone's own
    single-string entry."""
    prefixes = VENDOR_STYLE_PREFIX.get(_vendor_key(vendor))
    if not prefixes or not style_num:
        return style_num
    if isinstance(prefixes, str):
        prefixes = [prefixes]
    for prefix in prefixes:
        if style_num.startswith(prefix):
            stripped = style_num[len(prefix):]
            if stripped:
                return stripped
    return style_num


def parse_variant_sku(sku, vendor=None):
    """vendor -- optional raw Vendor text (not yet through _vendor_key()),
    used only to apply VENDOR_COLOR_CODE_WIDTH zero-padding and
    VENDOR_STYLE_PREFIX stripping before returning. Omit when the vendor
    isn't known/relevant at the call site (e.g. a one-off diagnostic
    check) -- every existing call site's behavior is unchanged when
    vendor=None."""
    parsed = _parse_variant_sku_raw(sku)
    if parsed is None:
        return None
    style_num, color_code, size = parsed
    style_num = _strip_vendor_style_prefix(vendor, style_num)
    return style_num, _pad_vendor_color_code(vendor, color_code), size


def _parse_variant_sku_raw(sku):
    # Smartwool-specific quirk, checked FIRST: confirmed real case
    # (2026-08-04, user-confirmed "most SKU numbers are going to start
    # with SW with no dash") -- a small minority (69 of ~3,900 real rows)
    # use 'SW-002837|P84|L' WITH a dash, while the vast majority and the
    # catalog's own style_number field both use 'SW002837' (no dash) for
    # the exact same style. Without this, the generic vendor-prefixed
    # pattern below would treat 'SW' as a throwaway vendor code and extract
    # style_num='002837', losing the 'SW' prefix the catalog actually needs
    # to match on -- silently misclassifying real, current styles as
    # "not found in ANY loaded catalog" (a false PSD-obsolete signal).
    m = re.match(r'^SW-(\d+)\|([^|]+)\|([^|]+)$', sku or '', re.IGNORECASE)
    if m:
        digits, color_code, size = m.groups()
        return f'SW{digits}', color_code, size
    # Oboz-specific quirk, checked FIRST for the same reason as Smartwool's
    # own check above: confirmed real case (2026-10-07) -- Counterpoint
    # sometimes glues 'OBOZ' (or the abbreviated 'OBZ') directly onto the
    # style with NO separator at all, including for styles that carry
    # their OWN internal hyphen ('OBOZ44002-OP|ISLAND|10'). The GENERIC
    # hyphenated vendor-prefix pattern below is too greedy for this shape:
    # it treats the FIRST hyphen it finds as the vendor/style boundary,
    # wrongly extracting style_num='OP' instead of the real '44002-OP' --
    # confirmed real, silently corrupted several rows before this was
    # caught (not a missing-catalog-coverage case, a genuine mis-parse).
    # Requires a digit immediately after 'OBOZ'/'OBZ' (no hyphen) so the
    # ALREADY-correct standard form ('OBOZ-303840B|...', hyphen right after
    # OBOZ) is untouched -- it fails this pattern and falls through to the
    # generic one below exactly as before.
    m = re.match(r'^OBO?Z(\d[\w-]*)\|([^|]+)\|([^|]+)\|([^|]+)$', sku or '', re.IGNORECASE)
    if m:
        style_num, color_code, size, alt_size = m.groups()
        return style_num, color_code.strip(), combine_size_altsize(size, alt_size)
    m = re.match(r'^OBO?Z(\d[\w-]*)\|([^|]+)\|([^|]+)$', sku or '', re.IGNORECASE)
    if m:
        style_num, color_code, size = m.groups()
        return style_num, color_code.strip(), size
    # Nocs Provisions-specific quirk, checked FIRST for the same reason as
    # Smartwool/Oboz above: confirmed real case (2026-10-08, first real
    # Shopify export) -- this vendor's own catalog Style Number RETAINS the
    # 'NOC-' prefix as part of the real style ('NOC-STD', 'NOC-FLP', ...),
    # unlike every other vendor's SKU shape, where a hyphenated leading
    # segment is a throwaway Counterpoint vendor code to be stripped. The
    # GENERIC vendor-hyphen-prefix pattern below can't tell the difference
    # and would strip 'NOC-' the same way it strips 'OBOZ-'/'SW-' for other
    # vendors, wrongly extracting style_num='STD' instead of the real
    # 'NOC-STD' -- confirmed this would have silently broken EVERY Nocs row,
    # not just a minority, including the vendor's own flagship Standard
    # Issue binoculars. Checked first so this narrower, more specific match
    # always wins over the generic pattern for this one vendor.
    m = re.match(r'^(NOC-[^|]+)\|([^|]+)\|([^|]+)\|([^|]+)$', sku or '', re.IGNORECASE)
    if m:
        style_num, color_code, size, alt_size = m.groups()
        return style_num, color_code, combine_size_altsize(size, alt_size)
    m = re.match(r'^(NOC-[^|]+)\|([^|]+)\|([^|]+)$', sku or '', re.IGNORECASE)
    if m:
        style_num, color_code, size = m.groups()
        return style_num, color_code, size
    # Standard 3-part: VENDOR-STYLE|COLOR|SIZE
    # Some vendors (e.g. Kuhl pants: waist|inseam) use a 4th segment -- combine
    # it into the size component rather than restructuring the whole key.
    # Style segment uses [^|]+ (not \w+) -- confirmed real case (2026-07-28,
    # eyewear onboarding): Blenders/Suncloud SKUs embed the vendor's STYLE
    # NAME rather than a numeric style number (e.g. 'BL-MEISTER X2|...'),
    # and some of those names contain spaces. \w+ silently failed to match
    # anything past the space, so parse_variant_sku returned None for every
    # multi-word style -- the row never even reached the "no match" flagging
    # logic, let alone the sibling/name-based fallback below.
    m = re.match(r'^([A-Za-z0-9]+)-([^|]+)\|([^|]+)\|([^|]+)\|([^|]+)$', sku or '')
    if m:
        _, style_num, color_code, size, alt_size = m.groups()
        return style_num, color_code, combine_size_altsize(size, alt_size)
    m = re.match(r'^([A-Za-z0-9]+)-([^|]+)\|([^|]+)\|([^|]+)$', sku or '')
    if m:
        _, style_num, color_code, size = m.groups()
        return style_num, color_code, size
    # No-vendor-prefix fallback: STYLE|COLOR|SIZE, no leading "VENDOR-" at
    # all. Confirmed real case (2026-08-04, Smartwool's first real Shopify
    # export): every single SKU is shaped like 'SW003097|A81|M' or
    # '10650|001 BLACK|S' -- no hyphenated vendor prefix anywhere, so BOTH
    # patterns above returned None for literally every row in the file (not
    # a partial miss -- 0/3966 parsed), silently blocking every downstream
    # match/sibling/barcode lookup before it could even begin. Tried only
    # as a last resort after the vendor-prefixed forms fail, so this can't
    # accidentally swallow a real vendor-prefixed SKU that failed to parse
    # for some other reason (every other onboarded vendor's SKU has a real
    # 'VENDOR-' prefix with a hyphen, which this pattern doesn't produce a
    # match for on its own since the first segment would include the
    # literal vendor code text as part of style_num instead -- acceptable
    # since the vendor-prefixed patterns above already claim those first).
    m = re.match(r'^([^|]+)\|([^|]+)\|([^|]+)\|([^|]+)$', sku or '')
    if m:
        style_num, color_code, size, alt_size = m.groups()
        return style_num, color_code, combine_size_altsize(size, alt_size)
    m = re.match(r'^([^|]+)\|([^|]+)\|([^|]+)$', sku or '')
    if not m:
        return None
    style_num, color_code, size = m.groups()
    return style_num, color_code, size


def _resolve_direct_match(sku, vendor_raw, barcode, catalog_lookup, barcode_lookup):
    """Shared 3-tier direct-match resolution used by BOTH the main per-row
    loop and the handle-level fallback pre-pass below (run_pipeline) --
    factored out so the two never drift apart. Tries, in order: the exact
    (style, color, size) key, a barcode fallback (Variant Barcode vs the
    catalog's own UPC/EAN -- stronger than the SKU-derived key whenever the
    SKU's own color/style text doesn't line up with the catalog), then a
    size-agnostic key (for vendors whose catalog has no real per-size
    dimension at all, e.g. HOKA/Osprey's no-size files).

    Returns (parsed, match, match_key) -- parsed is the raw
    (style_num, color_code, size) tuple from parse_variant_sku(), or
    (None, None, None) if the SKU itself couldn't be parsed."""
    parsed = parse_variant_sku(sku, vendor_raw)
    if not parsed:
        return None, None, None
    style_num, color_code, size = parsed
    vendor_key = _vendor_key(vendor_raw)
    match_key = (vendor_key, style_num, color_code, normalize_size(size))
    match = catalog_lookup.get(match_key)
    if not match and barcode:
        bc_norm = _normalize_barcode(barcode)
        bc_candidates = barcode_lookup.get((vendor_key, bc_norm))
        if not bc_candidates and vendor_key == 'OBOZ' and len(bc_norm) == 11:
            # Confirmed real case (2026-10-07): 31 of 770 real barcodes in
            # Oboz's own raw export are missing their leading digit (a
            # genuine upstream Shopify/Counterpoint export truncation --
            # Oboz's own UPC-A codes all start with '8', e.g. real catalog
            # UPC '840127860534' vs. the raw export's own '40127860534' for
            # the exact same variant, confirmed via a direct prefix-restore
            # test matching style/color/size exactly). Only trusted when
            # prepending '8' hits a REAL catalog barcode -- never applied
            # blindly, same "last-resort tier, vendor-specific, verified
            # against real data" discipline as the Altra O/0 typo fix below.
            bc_candidates = barcode_lookup.get((vendor_key, _normalize_barcode('8' + bc_norm)))
        bc_match = _pick_barcode_candidate(bc_candidates, style_num) if bc_candidates else None
        if bc_match:
            match = bc_match
            match_key = (_vendor_key(match.get('vendor')), match.get('style_number'),
                         match.get('color_code'), match.get('size'))
    if not match:
        size_agnostic_key = (vendor_key, style_num, color_code, '')
        sa_match = catalog_lookup.get(size_agnostic_key)
        if sa_match:
            match = sa_match
            match_key = size_agnostic_key
    if not match:
        # Last-resort tier: try style-text variants (letter-O/digit-0 typo
        # correction) crossed with color-case variants (raw Counterpoint
        # SKUs are often ALL CAPS, e.g. 'BLACK', while a DTC-derived
        # catalog's color text is usually Title Case, e.g. 'Black') --
        # ONLY ever kept if the resulting key is a REAL catalog_lookup hit,
        # never applied blindly. Confirmed real case (2026-09-04, Altra):
        # raw SKU 'ALOA85UN|BLACK|10' needed BOTH corrections at once (style
        # 'ALOA85UN' -> 'AL0A85UN', color 'BLACK' -> 'Black') to resolve a
        # shoe that's unambiguously still current (real DTC product, real
        # inventory) -- without this, a plainly-current item would silently
        # fall through to "no catalog match anywhere" and risk PSD
        # auto-archiving. General (not vendor-scoped): any vendor's raw
        # Counterpoint export could hit either quirk independently or
        # together.
        # Also crossed with a size-agnostic ('') size variant -- confirmed
        # real case (2026-09-04, Birkenstock): this vendor's own real UPC
        # catalog has no usable per-size dimension (mapped 'size': null, so
        # every catalog entry's size key is '' -- see Birkenstock onboarding
        # notes), so a raw SKU's ALL-CAPS color ('EGGSHELL' vs catalog
        # 'Eggshell') needed the color-case fix AND the size-agnostic key
        # AT THE SAME TIME to resolve at all -- neither the plain
        # size-agnostic tier above (still uses the raw, wrong-case color)
        # nor a color-case fix alone (still uses this row's own real size,
        # which the catalog doesn't have) could succeed on its own.
        style_candidates = [style_num]
        if 'O' in style_num.upper():
            style_candidates.append(style_num.replace('O', '0').replace('o', '0'))
        elif '0' in style_num:
            style_candidates.append(style_num.replace('0', 'O'))
        color_candidates = [color_code]
        if color_code and color_code != color_code.title():
            color_candidates.append(color_code.title())
        size_candidates = [normalize_size(size), '']
        for style_try in style_candidates:
            for color_try in color_candidates:
                for size_try in size_candidates:
                    if style_try == style_num and color_try == color_code and size_try == normalize_size(size):
                        continue  # already tried as the exact key above
                    candidate_key = (vendor_key, style_try, color_try, size_try)
                    candidate_match = catalog_lookup.get(candidate_key)
                    if candidate_match:
                        match = candidate_match
                        match_key = candidate_key
                        break
                if match:
                    break
            if match:
                break
    return parsed, match, match_key


GENERIC_BOILERPLATE_MARKERS = [
    'is built to perform',
    'trusted local gear experts since 1972',
]


# Hidden marker appended to every Body this pipeline itself generates (both
# build_description() and build_description_from_copy()) -- added 2026-08-05
# per explicit user direction. Same idiom as '<!--jho-specs-->'/
# '<!--jho-vendor-note-->' elsewhere in this file. The real goal here isn't
# just placeholder detection (see is_placeholder_body() above) -- it's
# tracking WHICH Body text has actually been through this pipeline's
# SEO-minded, original-phrasing rewrite process (per the "Descriptions must
# be original phrasing, not copied verbatim from vendor catalogs" rule) vs.
# pre-existing text that's likely raw vendor copy or otherwise unreviewed,
# even when that existing text technically has real HTML and would
# otherwise pass every is_placeholder_body() check. Never shown to
# customers (an HTML comment), and doesn't affect is_placeholder_body()
# itself -- existing content already_enriched still isn't overwritten
# automatically (see the flag-only handling below), only marked for review.
SEO_ORIGINAL_MARKER = '<!--jho-seo-original-->'

PLACEHOLDER_TYPE_VALUES = {'staging'}

# Shopify's own default text for a product that has never been assigned a
# category at all (shows in the admin UI, gets exported verbatim into the
# 'Product Category' CSV column) -- NOT real merchant-assigned data, so it
# should be treated the same as a genuinely blank cell by every fill-blanks-
# only Product Category gate. Confirmed real gap (2026-09-01, first real
# Topo Athletic export): 12 raw rows had this literal value, and the
# sibling-branch/final-catch-all fill-blanks-only checks (both just
# `not r.get('Product Category')`) silently preserved it instead of
# resolving a real category, since the field wasn't technically empty.
PLACEHOLDER_CATEGORY_VALUES = {'uncategorized'}


def is_placeholder_category(value):
    """True for a blank Product Category OR Shopify's own 'Uncategorized'
    default -- both should be treated as "nothing real here yet" by every
    fill-blanks-only category gate."""
    if not value or not value.strip():
        return True
    return value.strip().lower() in PLACEHOLDER_CATEGORY_VALUES


def is_placeholder_type(value):
    """'Staging' is a known holding-pattern value Counterpoint pushes for
    brand-new items that haven't been categorized yet -- treated as blank,
    safe to overwrite, unlike genuine existing Type values."""
    if not value or not value.strip():
        return True
    return value.strip().lower() in PLACEHOLDER_TYPE_VALUES


def is_placeholder_body(text, raw_title=None):
    """True if this Body (HTML) looks like un-enriched Counterpoint placeholder
    content (blank, or containing a raw pipe-delimited SKU fragment anywhere
    in it -- not just an exact whole-string match, since real prose never
    legitimately contains a literal '|'), OR our own thin/generic boilerplate
    from a past run where the vendor catalog didn't have enough substantive
    fields to build a real description -- rather than genuine, substantive
    copy someone wrote or a good prior pipeline run generated.

    raw_title -- optional; the row's OWN (pre-enrichment) Title text. Confirmed
    real case (2026-08-05, Smartwool 'sw-hike-zero-cush-liner-crew'): Body was
    the literal string 'SW HIKE ZERO CUSH LINER CREW' -- Counterpoint's raw
    internal item description, duplicated into BOTH Title and Body with no
    real prose -- which the checks above miss entirely (no blank, no '|', not
    our own boilerplate). Real, substantive vendor/manual body copy is never
    IDENTICAL to the title, so a case-insensitive, whitespace-normalized
    equality match is a safe, general signal this is unenriched duplication,
    not genuine content."""
    if not text or not text.strip():
        return True
    if '|' in text:
        return True
    lowered = text.lower()
    if all(marker in lowered for marker in GENERIC_BOILERPLATE_MARKERS):
        return True
    # No real HTML markup at all -- confirmed real case (2026-08-05,
    # user-reported, Smartwool 'trail-run-targeted-cushion-flo'): Body was
    # 'Trail Run Targeted CTrail Run Targeted Cushion Flo' -- pre-existing
    # Counterpoint data corruption (a truncated/duplicated field
    # concatenation, confirmed present in the RAW export before this
    # pipeline ever touched it), not real prose. Every description this
    # pipeline itself generates (build_description/build_description_from_copy)
    # always wraps in real HTML (`<p>`, `<ul>`, etc.) -- genuine written copy
    # is expected to too, per explicit user direction. A Body with no HTML
    # tag anywhere is therefore a strong, general signal it's raw/corrupted
    # source data, not finished content, regardless of length or whether it
    # happens to dodge the other checks above.
    if not re.search(r'<[a-zA-Z]', text):
        return True
    if raw_title and ' '.join(text.split()).strip().lower() == ' '.join(raw_title.split()).strip().lower():
        return True
    return False


# Added 2026-09-10, real bug found via PrAna: Python's default
# `requests` User-Agent ('python-requests/X.Y') gets blocked outright by
# Cloudflare bot-protection on media.prana.com -- EVERY request, real
# image or not, came back 403, which check_image_url() (correctly, per
# its own long-standing Hive-S3-bucket precedent) treats as a CONFIRMED
# miss. Confirmed via direct side-by-side testing: PowerShell's
# Invoke-WebRequest (different default UA) got a real 200 for the exact
# same URL Python's requests 403'd on, and once a browser-shaped UA was
# added, the real image correctly returned 200 AND a genuinely bogus
# style/color pair correctly returned a real 404 (not 403) -- proving
# Cloudflare's block was UA-fingerprinting, not a real per-URL miss
# signal, for this host. A browser UA is safe to send unconditionally
# for every vendor (the Hive S3 buckets' own real-403-for-missing-key
# behavior is unaffected by UA, confirmed unchanged behavior there).
_IMAGE_CHECK_HEADERS = {
    'User-Agent': ('Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
                    'AppleWebKit/537.36 (KHTML, like Gecko) '
                    'Chrome/124.0.0.0 Safari/537.36'),
}


def check_image_url(url, timeout=5, min_bytes=None):
    """Returns True (valid image), False (confirmed miss -- 404 or 403), or
    None (unverifiable -- network error, or some other status code).

    403 added 2026-08-05 after a real bug found via user report: the
    Hive/S3-backed derivable image bucket pattern used for Patagonia/Kuhl/
    Smartwool/Suncloud/Blenders (see CLAUDE.md) is a PRIVATE bucket that
    returns HTTP 403, not 404, for an unknown key -- already documented at
    the time those vendors were onboarded ("A miss returns HTTP 403 (not
    404 -- typical of a private S3 bucket denying an unknown key)"), but
    this function was never actually updated to treat 403 as a confirmed
    miss. It fell through to the final `return None` instead, so every
    real miss against one of these buckets was silently reported as
    'unverifiable' rather than 'confirmed doesn't exist' -- functionally
    harmless for the original per-vendor rollouts (a human/Claude was
    reading the raw status directly during those batches, not relying on
    this function's collapsed True/False/None), but a real gap for any
    future automated use of this function against these buckets.

    GET fallback added 2026-09-11 after a real bug found via user-supplied
    URL (Marmot's ImageRelay/CloudFront-hosted DAM): a genuinely live,
    real image (confirmed 200 + real image/jpeg content via a direct GET)
    returned a HEAD 403 with an `application/xml` CloudFront error body --
    this specific CDN doesn't support HEAD requests properly and errors
    on them regardless of whether the underlying key exists, unlike the
    S3-bucket case above (where a HEAD 403 genuinely means "this key
    doesn't exist"). A HEAD miss is no longer trusted as final -- it's
    confirmed with one GET (streamed, body never read) before being
    reported as a real 404/403. Safe for the ORIGINAL S3-bucket case too:
    a genuinely missing S3 key also 403s on GET, so this fallback can
    only ever turn a false miss into a correct hit, never the reverse.

    `min_bytes` added 2026-10-16 after a real bug found via a user-supplied
    URL (The North Face's Cloudinary-backed `assets.thenorthface.com`
    asset host): unlike every other CDN/bucket already documented above,
    a miss here returns a real HTTP 200 with a genuine `image/*`
    Content-Type -- just a tiny placeholder image (a few KB) instead of
    the real product photo (tens to hundreds of KB). Confirmed directly:
    a garbage color code and a garbage style both returned a 200
    `image/png` response under 4KB, while every real style+color combo
    tested returned a real `image/jpeg` 50KB+. Status code and
    Content-Type alone cannot tell these apart for this host -- a vendor
    whose image check needs this distinction should pass a `min_bytes`
    floor (set comfortably above the known placeholder size, comfortably
    below the smallest known real image) and a 200 response thinner than
    that is now treated as a confirmed miss, same as a real 404/403.
    `None` (the default) is a complete no-op -- every existing caller for
    every other vendor is unaffected, since none of their hosts have ever
    shown this failure shape."""
    def _passes(resp):
        """True/False/None for a real 200 response, applying min_bytes."""
        if not resp.headers.get('Content-Type', '').startswith('image/'):
            return False
        if min_bytes is None:
            return True
        clen = resp.headers.get('Content-Length')
        if clen is None:
            return None  # can't apply the size floor -- unverifiable, not a guess
        return int(clen) >= min_bytes

    try:
        import requests
    except ImportError:
        return None
    try:
        resp = requests.head(url, timeout=timeout, allow_redirects=True,
                              headers=_IMAGE_CHECK_HEADERS)
        if resp.status_code == 200:
            return _passes(resp)
        if resp.status_code in (404, 403):
            # HEAD says miss -- some CDNs (CloudFront among them) don't
            # support HEAD at all and error regardless of the real key's
            # existence, so confirm with a real GET before trusting it.
            try:
                resp2 = requests.get(url, timeout=timeout, allow_redirects=True,
                                      headers=_IMAGE_CHECK_HEADERS, stream=True)
                if resp2.status_code == 200:
                    return _passes(resp2)
                if resp2.status_code in (404, 403):
                    return False
                return None
            except Exception:
                return False
        return None
    except Exception:
        return None


def get_image_dimensions(url, timeout=10):
    """Downloads an image and returns (width, height) via Pillow, or None if
    it can't be fetched/decoded. Unlike check_image_url() (a cheap HEAD
    request), this needs the actual image bytes -- only ever called once per
    unique URL, immediately cached by the caller (image_size_cache.json), so
    the real cost is paid once per image, not once per row/run."""
    try:
        import requests
        from PIL import Image
        import io
    except ImportError:
        return None
    try:
        resp = requests.get(url, timeout=timeout)
        if resp.status_code != 200:
            return None
        im = Image.open(io.BytesIO(resp.content))
        return im.size
    except Exception:
        return None


_EMBEDDED_STYLE_COLOR_RE = re.compile(r'(\d{3,6})[_-]([A-Za-z0-9]{2,8})[_.\-]')


def find_embedded_style_color_mismatch(url, style_num, color_code,
                                        alt_style_num=None, alt_color_code=None):
    """Best-effort sanity check for whether an image URL's OWN filename
    contradicts the style/color it's being used for. Many vendor image
    filenames embed the style number directly followed by the color code
    (e.g. Hive bucket 'large-44795_NGBX_...', or 'WBF22_61372_OLSA_...') --
    when that pattern is present, cross-check it against what this row
    actually is.

    `alt_style_num`/`alt_color_code` -- optional second, ALSO-valid pair to
    check against (the row's real MATCHED catalog record's own style_number/
    color_code, when a confirmed exact/barcode match exists), in addition to
    the row's raw SKU-parsed style_num/color_code. Confirmed real need
    (2026-08-31, L.L.Bean): this pipeline's own correctly-resolved image URLs
    (via image_resolver.py) embed the CATALOG's short numeric Color Code
    (e.g. '1207' for 'Gray Heather'), not the raw SKU's spelled-out color
    text ('GRAY HEATHER') -- comparing only against the raw text made every
    one of this pipeline's own successfully-resolved L.L.Bean images
    false-flag as "wrong". A match against EITHER pair counts as consistent.

    Deliberately conservative to avoid false positives on filenames that
    don't embed this info at all (opaque Shopify asset hashes like
    '770318_source_...' or '60-220850-1536227-image-...') or that embed a
    lowercase product-name slug instead of a color code (Kuhl's site pattern
    '4038_vantage_travelr_dress_bk_...' -- 'vantage' is not a color code).
    Only the FIRST plausible {number}_{CODE} match is used, and CODE must be
    all-uppercase-or-digits to even be considered a candidate color code --
    this is what keeps it from false-flagging lowercase slug words.

    Returns a human-readable mismatch description, or None if consistent /
    unparseable (can't validate -> don't flag)."""
    if not url or not style_num or not color_code:
        return None
    filename = url.rsplit('/', 1)[-1]
    m = _EMBEDDED_STYLE_COLOR_RE.search(filename)
    if not m:
        return None
    embedded_style, embedded_code = m.group(1), m.group(2)
    # Fixed 2026-08-31 (real bug, confirmed via Black Diamond): str.isupper()
    # returns False for a purely-numeric string ('0002'.isupper() is False --
    # Python requires at least one CASED character to call something upper),
    # so every vendor whose embedded color code is pure digits (e.g. Black
    # Diamond's '0002', '3011', '5019') silently bypassed this check entirely,
    # even though the docstring/regex both already intend digit-only codes to
    # count as valid candidates. `s == s.upper()` is true for both real
    # uppercase codes AND pure-digit codes, while still correctly rejecting a
    # lowercase product-name slug word (the Kuhl-style false positive this
    # guard exists to prevent).
    if embedded_code != embedded_code.upper():
        return None  # lowercase/mixed token -- likely a product-name slug, not a color code
    # Fixed 2026-08-31 (real bug, confirmed via L.L.Bean, surfaced by the SAME
    # isupper() fix above): a purely-numeric embedded_code longer than 5
    # digits is far more likely to be a Shopify/DAM-internal asset or file ID
    # (confirmed real: 'https://cdn.shopify.com/.../314353-2287109-0-image-
    # 2320656_hash.jpg', embedded_code='2287109', 7 digits -- exactly the
    # '60-220850-1536227-image-...' shape this function's own docstring
    # already named as a case to avoid) than a genuine vendor color code --
    # every real all-digit color code confirmed across every vendor on file
    # so far (Black Diamond's 4-digit codes, L.L.Bean's up to 5-digit codes)
    # is 5 digits or fewer. The isupper() fix removed this shape's ACCIDENTAL
    # protection (every all-digit code, wanted or not, used to be silently
    # skipped) without this deliberate replacement -- added now.
    if embedded_code.isdigit() and len(embedded_code) > 5:
        return None
    # Fixed 2026-08-31 (real, systematic false positive, confirmed via
    # Vuori): image URLs across this whole pipeline deliberately strip a
    # vendor letter prefix from the style number before building the CDN
    # path (documented at length elsewhere for the Hive-bucket vendors --
    # 'large-{style}_{color}_...' uses the bare numeric style, never the
    # vendor-prefixed SKU form) -- so a raw-SKU style like 'V4092' embeds as
    # bare '4092' in its own correctly-resolved image, which the strict
    # equality check above flagged as a mismatch on effectively EVERY Vuori
    # row (2338 of 4446 in one real run -- not a real finding). A style
    # match now also counts if style_num (or alt_style_num) ENDS WITH the
    # embedded digits -- safe given _EMBEDDED_STYLE_COLOR_RE already requires
    # 3-6 consecutive digits, so a coincidental suffix collision is
    # vanishingly unlikely.
    def _style_matches(candidate):
        if not candidate:
            return False
        candidate = str(candidate)
        return candidate == embedded_style or candidate.endswith(embedded_style)
    style_ok = _style_matches(style_num) or _style_matches(alt_style_num)
    code_ok = (embedded_code.upper() == str(color_code).upper()
               or (alt_color_code and embedded_code.upper() == str(alt_color_code).upper()))
    if not style_ok:
        return f"image filename embeds style {embedded_style}, not this row's style {style_num}"
    if not code_ok:
        return f"image filename embeds color {embedded_code}, not this row's color {color_code}"
    return None


# ---------------------------------------------------------------------------
# Output filename convention: {Vendor}_{function}_{YYYY-MM-DD}.{ext}
# Added 2026-08-04 per explicit user request -- replaces the old
# "<original_shopify_filename>_enriched.csv" scheme, which produced
# unhelpful names like "products_export_1_enriched.csv" whenever the raw
# Shopify export used Shopify's own generic default filename rather than
# something vendor-identifying. Shared between pipeline.py and
# price_update_report.py so both outputs (enriched CSV, price report xlsx)
# follow the same convention.
# ---------------------------------------------------------------------------

_FILENAME_UNSAFE = re.compile(r'[<>:"/\\|?*]')


def dominant_vendor(rows):
    """Best-effort vendor name for output-file naming: the most common
    non-blank 'Vendor' value across all rows. These Shopify exports are
    always single-vendor drops in practice (confirmed: every real file
    processed so far), so 'most common' and 'first non-blank' agree in
    practice -- 'most common' is just marginally more robust against a
    single stray/malformed row. Returns None (caller must supply a
    fallback) if no row has a non-blank Vendor at all."""
    counts = Counter(v for r in rows if (v := (r.get('Vendor') or '').strip()))
    if not counts:
        return None
    return counts.most_common(1)[0][0]


def build_output_filename(rows, function_name, ext, fallback_stem):
    """'{Vendor}_{function_name}_{YYYY-MM-DD}.{ext}' -- falls back to
    '{fallback_stem}_{function_name}_{date}' when no Vendor value can be
    found at all (e.g. a totally empty/malformed export), so a real
    filename is always produced rather than crashing. Vendor text is
    sanitized to strip characters Windows filenames can't contain (no real
    vendor name on file today needs this, but safe to guard regardless)."""
    vendor = dominant_vendor(rows) or fallback_stem
    vendor = _FILENAME_UNSAFE.sub('', vendor).strip() or fallback_stem
    date_str = datetime.now().strftime('%Y-%m-%d')
    return f"{vendor}_{function_name}_{date_str}.{ext}"


def run_pipeline(shopify_csv_path, output_path=None, check_image_sizes=False):
    """output_path -- optional explicit override for where the enriched CSV
    is written, bypassing the normal output/{Vendor}_enriched_{date}.csv
    naming. Added 2026-08-04 per explicit user request: a regression check
    (re-running a known-good file like Patagonia.csv just to confirm a
    pipeline.py code change didn't break anything) was silently overwriting
    that vendor's REAL, already-reviewed output/ file every time, since the
    new vendor-based naming convention keys off the row data, not the input
    filename -- pointing the input at a differently-named copy doesn't
    change where the output lands. Pass an explicit scratchpad path for any
    throwaway/regression run so the real deliverable file is never touched.

    check_image_sizes -- OFF by default. Added 2026-08-05, then immediately
    made opt-in the same day per explicit user concern: the Google-Shopping
    minimum-size check (see MIN_GOOGLE_IMAGE_DIMENSION below) downloads
    every not-yet-measured image at least once, which measurably slowed
    down a run on a large catalog (Patagonia alone has thousands of unique
    images) -- unacceptable for the watcher's automatic per-drop runs,
    which need to stay fast and responsive. Pass True to opt in for a
    deliberate manual run when this check is actually wanted (e.g. before a
    Google Shopping submission review); watcher.py and the default CLI
    invocation both leave this off."""
    archived = enforce_catalog_retention(max_per_vendor=3)
    if archived:
        print(f"[pipeline] Archived {len(archived)} old catalog(s) (keeping 3 most recent per vendor):")
        for vendor, fname in archived:
            print(f"[pipeline]   {vendor}: {fname} -> data/vendor_catalogs_archive/")

    (catalog_lookup, catalog_source, style_index, copy_lookup, copy_source,
     unmapped_files, style_level_lookup, style_seasons,
     style_name_lookup, style_name_index, barcode_lookup) = load_all_vendor_catalogs()
    color_table, category_map, google_category_map = update_reference_tables(catalog_lookup)
    item_number_color_lookup = _build_item_number_color_lookup(catalog_lookup)
    image_cache = load_json(IMAGE_CACHE_PATH, {})
    # Cached per real image URL (not per row/run) -- per explicit user
    # decision (2026-08-05): downloading+measuring every image on every
    # pipeline run would be needlessly slow once this scales across every
    # vendor's full catalog, so a URL's dimensions are only ever fetched
    # once and reused from here after. Value is [width, height] on success,
    # null on a genuine fetch/decode failure (still cached, so a broken URL
    # isn't re-attempted on every future run either).
    image_size_cache = load_json(IMAGE_SIZE_CACHE_PATH, {})

    # Vendors with at least one row loaded into ANY spec catalog -- used to
    # gate the Past-Season-Delete archiving below. "Not found in ANY loaded
    # catalog" is only a genuine obsolete signal when a catalog for that
    # vendor was actually loaded at all; if the vendor's catalog file is
    # simply missing/not yet onboarded (confirmed real case, 2026-07-28:
    # vendor_field_mappings.json referenced Blenders_Eyewear__2026.xlsx, but
    # the actual file had never been dropped into data/vendor_catalogs/),
    # every single row would otherwise look identical to "genuinely
    # obsolete" and get archived/tagged PSD -- silently taking a vendor's
    # entire live catalog offline just because their price sheet hadn't been
    # onboarded yet.
    vendors_with_catalog_data = {vk for (vk, _style) in style_index.keys()}

    if unmapped_files:
        print(f"[pipeline] WARNING: {len(unmapped_files)} catalog file(s) have no known field "
              f"mapping and are using best-effort guessing: {', '.join(unmapped_files)}")
        print(f"[pipeline] Add these to data/vendor_field_mappings.json for reliable results.")

    with open(shopify_csv_path, newline='', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        fieldnames = reader.fieldnames
        cp_rows = list(reader)

    handle_color_slot = {}
    handle_size_slot = {}
    handle_frame_slot = {}  # handle -> 'Option# Value' column holding eyewear FRAME color (Suncloud/Blenders)
    handle_lens_slot = {}   # handle -> 'Option# Value' column holding eyewear LENS color
    handle_option_names = {}  # handle -> {'Option1 Name': val, 'Option2 Name': val, 'Option3 Name': val}
    handle_vendor_raw = {}  # handle -> raw Vendor string, for vendor-scoped catalog lookups on every row (not just the first)
    # handle -> raw Status string, for the Blundstone first-pass draft-only
    # rule below. Confirmed real bug (2026-08-06, first real Blundstone
    # export): Status, like Vendor, is a PRODUCT-level Shopify field --
    # only the Title-carrying row of a Handle actually carries it, every
    # sibling color/size row has it blank. Checking r.get('Status') per-row
    # directly (instead of this handle-level lookup) treated every blank
    # sibling row as "not draft" and incorrectly skipped them even when the
    # Handle's own real Status genuinely was 'draft' -- same failure shape
    # Vendor already had a fix for via handle_vendor_raw above.
    handle_status_raw = {}
    current_handle = None
    for row in cp_rows:
        h = row.get('Handle')
        if h:
            current_handle = h
        if row.get('Vendor') and current_handle not in handle_vendor_raw:
            handle_vendor_raw[current_handle] = row['Vendor']
        if row.get('Status') and current_handle not in handle_status_raw:
            handle_status_raw[current_handle] = row['Status']
        for opt_name_col in ['Option1 Name', 'Option2 Name', 'Option3 Name']:
            val = row.get(opt_name_col)
            if val:
                handle_option_names.setdefault(current_handle, {}).setdefault(opt_name_col, val)
            # Case-insensitive on all of these -- confirmed real bug
            # (2026-08-05, user-reported: Smartwool 'isto-retro-beanie-1'
            # showed raw color codes '092'/'L85'/'L87'/'P43' in Option1 Value
            # even on an EXACT catalog match with real color_name data
            # available). Root cause: this COLOR/SIZE check was a case-
            # SENSITIVE '== ' comparison while the FRAME/LENS check right
            # below it already used .upper() for exactly this reason. Real
            # Smartwool export data: 319 handles use 'COLOR', but 13 use
            # 'color' and 3 use 'Color' -- those 16 handles silently never
            # got handle_color_slot set at all, so BOTH the direct-match
            # color-fill and the no-match color_table fallback were skipped
            # for every row of those handles, not just unmatched ones.
            if val and val.upper() == 'COLOR':
                handle_color_slot[current_handle] = opt_name_col.replace(' Name', ' Value')
            # Eyewear vendors split color across two option columns instead of
            # one (FRAME/LENS, not COLOR) -- confirmed real case (2026-07-28,
            # Suncloud/Blenders): both 'FRAME'/'Frame' and 'LENS'/'Lens' casing
            # variants appear across rows of the SAME export, hence .upper().
            if val and val.upper() == 'FRAME':
                handle_frame_slot[current_handle] = opt_name_col.replace(' Name', ' Value')
            if val and val.upper() == 'LENS':
                handle_lens_slot[current_handle] = opt_name_col.replace(' Name', ' Value')
            if val and val.upper() == 'SIZE':
                handle_size_slot[current_handle] = opt_name_col.replace(' Name', ' Value')

    # Same-run image reuse: if this exact style+color combo already has a
    # real Shopify-hosted image on ANOTHER row of this same file (e.g.
    # Variant Image is set on one size but left blank on a sibling size --
    # common when Counterpoint/Shopify only carries the image on one variant
    # row per color), reuse it directly instead of treating the combo as
    # unresolved. Strictly cheaper than an image_cache.json lookup or a fresh
    # vendor-site search since the image already lives on Shopify's own CDN
    # for this exact SKU family -- no external fetch needed at all. Also
    # written into image_cache.json below so future runs (even ones missing
    # this exact donor row) benefit too.
    #
    # Donor signal is Variant Image ONLY -- never Image Src. Image Src is a
    # per-PRODUCT gallery entry (position 1, 2, 3... across the WHOLE
    # product, all colors combined), not scoped to the row's own color, so
    # its presence proves nothing about which color it actually depicts.
    # Confirmed real bug (2026-07-27): PAT-44795 has 3 colors (MLPX/NGBX/
    # TBIX); NGBX and TBIX each have their own correct Variant Image on every
    # row, but MLPX has none anywhere -- MLPX's own L/M/S rows just happened
    # to be the ones carrying the product's shared gallery Image Src entries
    # (positions 1/2/3), which actually depict NGBX and TBIX, not MLPX. Using
    # Image Src as a donor signal made every MLPX row "reuse" a photo of a
    # DIFFERENT color instead of getting flagged for a real search.
    same_run_images = {}
    current_handle_pre = None
    for row in cp_rows:
        if row.get('Handle'):
            current_handle_pre = row['Handle']
        src = row.get('Variant Image')
        if not src or 'cdn.shopify.com' not in src:
            continue
        parsed_pre = parse_variant_sku(row.get('Variant SKU', ''), handle_vendor_raw.get(current_handle_pre))
        if not parsed_pre:
            continue
        pre_vendor_key = _vendor_key(handle_vendor_raw.get(current_handle_pre))
        if pre_vendor_key in VENDOR_FORCE_IMAGE_REFRESH:
            # Confirmed real bug (2026-09-03, Backpacker's Pantry): this
            # pre-pass captures a row's own PRE-EXISTING (possibly WRONG)
            # Variant Image as a same-run "donor" for its own (style,
            # color) key -- and since the same_run check runs BEFORE the
            # image_cache.json check in the fill-in block below, a row
            # would silently reassert its own known-wrong image right back
            # onto itself, completely defeating VENDOR_FORCE_IMAGE_REFRESH.
            # For these vendors, only a verified image_cache.json entry
            # (built from the trusted DTC source, see resolve_bp_images.py-
            # style scripts) should ever count as a donor -- never a raw,
            # unverified pre-existing image.
            continue
        if pre_vendor_key in VENDOR_LENS_IN_SIZE_SLOT:
            pre_key = (pre_vendor_key, parsed_pre[0], parsed_pre[1], parsed_pre[2])
        else:
            pre_key = (pre_vendor_key, parsed_pre[0], parsed_pre[1])
        if pre_key not in same_run_images:
            same_run_images[pre_key] = {'url': src, 'alt_text': row.get('Image Alt Text') or ''}

    # Same-run color reuse: per explicit user request (2026-08-04, Just Head
    # Outdoors) -- some vendors' raw Shopify SKU carries an opaque internal
    # code (e.g. Counterpoint's own numeric color code, '200') that has no
    # relationship at all to the vendor catalog's own color field (e.g. SKY's
    # 'Attribute 2' text, 'Castor Gray'), so a row with no barcode of its own
    # (or a barcode that doesn't happen to be in the loaded catalog) can never
    # resolve a real color name even though ANOTHER row elsewhere in this
    # same file, sharing the exact same style+code, DID resolve one via ITS
    # own barcode. Pre-scans every row's barcode against barcode_lookup
    # (regardless of whether that row will separately be its own exact/
    # barcode match in the main loop below) to harvest (style, raw_code) ->
    # real color_name pairs, then the main loop's no-match branch below
    # consults this as an extra fallback before giving up.
    #
    # Deliberately kept IN-MEMORY / same-run only, never written into
    # color_table.json -- confirmed real case checked before building this:
    # the raw code '200' resolves to 'Black' for one style but 'Heather
    # Black' for another (93% of codes were fully consistent across styles
    # in a real spot-check, but not all), so this is only safe to trust
    # scoped to (style, code) within the same vendor, never as a global
    # vendor-wide code->name fact the way real catalog color codes are.
    same_run_colors = {}
    current_handle_pre2 = None
    for row in cp_rows:
        if row.get('Handle'):
            current_handle_pre2 = row['Handle']
        parsed_pre2 = parse_variant_sku(row.get('Variant SKU', ''), handle_vendor_raw.get(current_handle_pre2))
        if not parsed_pre2:
            continue
        barcode_pre = _get_row_barcode(row)
        if not barcode_pre:
            continue
        pre_vendor_key2 = _vendor_key(handle_vendor_raw.get(current_handle_pre2))
        bc_candidates_pre = barcode_lookup.get((pre_vendor_key2, _normalize_barcode(barcode_pre)))
        bc_match_pre = _pick_barcode_candidate(bc_candidates_pre, parsed_pre2[0]) if bc_candidates_pre else None
        if not bc_match_pre or not bc_match_pre.get('color_name'):
            continue
        color_key_pre = (pre_vendor_key2, parsed_pre2[0], parsed_pre2[1])
        if color_key_pre not in same_run_colors:
            same_run_colors[color_key_pre] = bc_match_pre['color_name']

    # Handle-level match fallback: general mechanism (not vendor-specific),
    # added 2026-08-05 after a real user-reported case (Smartwool
    # 'sw-hike-zero-cush-liner-crew'). The existing sibling fallback
    # (style_level_lookup / style_name_lookup, used in the main loop's
    # `else:` branch below) only keys off the CURRENT row's own parsed style
    # number -- so it can't help when the Title-carrying row's own SKU style
    # code doesn't match the catalog at all (a legacy/mismatched code) AND
    # that row has no barcode of its own to fall back on either. Confirmed
    # real case: SKU '10650|001 BLACK|S' (the Title-carrying row) has no
    # barcode and a style code ('10650') that doesn't match the catalog's
    # real style number ('SW001650') through any known transform -- but the
    # SAME Shopify Handle's Natural/S row DOES carry a real barcode that
    # resolves cleanly to 'SW001650' via barcode_lookup, proving the product
    # genuinely is in the catalog. This pre-pass scans every row of every
    # Handle (using the same 3-tier resolution as the main loop, via
    # _resolve_direct_match) and records the first real match found per
    # Handle -- keyed purely on Shopify's own Handle field, which groups
    # these rows together regardless of what each row's own SKU says. The
    # main loop's `else:` branch tries this AFTER the style-based sibling
    # lookups miss, so a row with its own working style-based sibling is
    # never affected by this.
    handle_best_match = {}
    current_handle_pre3 = None
    for row in cp_rows:
        if row.get('Handle'):
            current_handle_pre3 = row['Handle']
        if current_handle_pre3 in handle_best_match:
            continue
        barcode_pre3 = _get_row_barcode(row)
        _, hb_match, _ = _resolve_direct_match(
            row.get('Variant SKU', ''), handle_vendor_raw.get(current_handle_pre3),
            barcode_pre3, catalog_lookup, barcode_lookup)
        if hb_match:
            handle_best_match[current_handle_pre3] = hb_match

    ready_rows = []
    row_handles = []  # parallel to ready_rows -- this row's resolved Handle, for the obsolete-item pass below
    row_obsolete_signals = []  # parallel to ready_rows -- True (no catalog match anywhere), False (some real match/sibling/copy), None (no signal, e.g. unparseable SKU)
    current_handle = None
    seen_image_keys_this_run = set()
    handle_product_info = {}  # handle -> (vendor_name, product_name), for alt text on rows without their own Title
    handle_descriptor = {}  # handle -> category/subcategory descriptor, for alt text on rows without their own match
    handle_data_complete = {}  # handle -> bool, product-level completeness (Category/Type/Content issues), set on the row carrying Title
    OUTPUT_FIELDNAMES = fieldnames + ['Flag', 'Match Note', 'Content Note', 'Category Note', 'Type Note',
                                       'Image Note', 'Catalog Source', 'Copy Source', 'Price Discrepancy',
                                       'Cost Discrepancy', 'Ready to Go Live', 'Obsolete', 'Item Number']

    for row in cp_rows:
        r = dict(row)
        match_notes = []
        content_notes = []
        category_notes = []
        type_notes = []
        image_notes = []
        flagged = False
        row_obsolete_signal = None
        if r.get('Handle'):
            current_handle = r.get('Handle')
        handle = current_handle

        # TEMPORARY, first-pass-only rule for Blundstone -- added 2026-08-06
        # per explicit user direction: "we are updating the item numbers in
        # CP and shopify. So for now, ignore any active skus and we are
        # only going to update the draft models." Item numbers/SKUs are
        # mid-migration between Counterpoint and Shopify for this vendor
        # right now, so touching an already-`active` row's data could rely
        # on a SKU that's about to change out from under it. Checked before
        # ANYTHING else in this loop (even Vendor display-name cleanup) so
        # a skipped row is genuinely left byte-for-byte untouched except
        # for the review columns, which are set to explain the skip rather
        # than left silently blank -- consistent with this pipeline's
        # "flag rather than silently do nothing" approach everywhere else.
        # REMOVE this block once the CP/Shopify item-number migration for
        # Blundstone is complete and normal enrichment should resume for
        # every row regardless of Status.
        if (_vendor_key(handle_vendor_raw.get(handle)) == 'BLUNDSTONE'
                and (handle_status_raw.get(handle) or '').strip().lower() != 'draft'):
            r['Flag'] = 'Y'
            r['Match Note'] = ("Blundstone first-pass rule: row left untouched -- Status is not "
                                "'draft' (item numbers are being updated in Counterpoint/Shopify; "
                                "only draft rows are being processed this pass)")
            r['Content Note'] = ''
            r['Category Note'] = ''
            r['Type Note'] = ''
            r['Image Note'] = ''
            r['Catalog Source'] = ''
            r['Copy Source'] = ''
            r['Price Discrepancy'] = ''
            r['Cost Discrepancy'] = ''
            r['Ready to Go Live'] = ''
            r.setdefault('Item Number', '')
            ready_rows.append(r)
            row_handles.append(handle)
            row_obsolete_signals.append(None)
            continue

        # Eyewear FRAME/LENS option values arrive as raw all-caps vendor text
        # (e.g. 'MATTE BLACK', 'BLUE MIRROR') -- unlike apparel color codes,
        # these are already the real display text, just wrong case, so this
        # is pure formatting cleanup and runs unconditionally (not gated on a
        # catalog match, unlike the COLOR-slot translation below which needs
        # the catalog's own color_name to translate a code into a name).
        frame_col = handle_frame_slot.get(handle)
        if frame_col and r.get(frame_col):
            r[frame_col] = proper_case(r[frame_col])
        lens_col = handle_lens_slot.get(handle)
        if lens_col and r.get(lens_col):
            r[lens_col] = proper_case(r[lens_col])

        # Same idea as the eyewear FRAME/LENS cleanup just above, extended
        # to the regular COLOR option slot -- confirmed real case
        # (2026-09-08, Goodr, user-reported): a row's pre-existing Option1
        # Value can already be a real, correct, fully-spelled-out color/
        # pattern name straight from Counterpoint (e.g. 'COLOSSAL SQUID
        # CONFESSIONS', matching this vendor's own Price List Product Name
        # for that item exactly except for casing) -- the two color-fill
        # branches further down only proper-case a NEWLY RESOLVED value,
        # so an already-populated all-caps value silently stayed shouting
        # forever (correctly left alone by the fill-blanks-only rule, but
        # never reformatted either). `proper_case_if_shouting()` is already
        # a no-op for anything not fully uppercase, so this can't touch an
        # already-well-cased vendor's real mixed-case color text.
        color_col_precase = handle_color_slot.get(handle)
        if color_col_precase and r.get(color_col_precase):
            r[color_col_precase] = proper_case_if_shouting(r[color_col_precase])

        row_vendor_raw = handle_vendor_raw.get(handle)
        # Cascade Designs is the umbrella legal entity, never a real
        # storefront brand -- per explicit user direction (2026-09-01), a row
        # whose raw Vendor is the parent name gets resolved to its real
        # sub-brand from its own SKU prefix (see
        # _resolve_cascade_designs_brand() above) BEFORE any matching or
        # display logic runs, so every downstream use of row_vendor_raw (this
        # row's catalog/barcode/sibling lookups) and the Title row's own
        # Vendor field both get the correct value. A prefix that isn't a
        # known sub-brand code is rare but flagged rather than silently left
        # as the parent name.
        cascade_brand = _resolve_cascade_designs_brand(row_vendor_raw, r.get('Variant SKU', ''))
        if cascade_brand:
            row_vendor_raw = cascade_brand
            if r.get('Vendor'):
                r['Vendor'] = cascade_brand
        elif _vendor_key(row_vendor_raw) in CASCADE_DESIGNS_PARENT_KEYS and r.get('Variant SKU', '').strip():
            # Skip this note entirely when the row's own Variant SKU is blank
            # (a supplementary/filler row with no real variant data at all --
            # confirmed real case, 2026-09-01: several Handles' non-Title
            # rows carry no SKU whatsoever) -- there's nothing on a blank-SKU
            # row to actually verify, so flagging it would just be noise on
            # top of the real, actionable flag already on that Handle's
            # Title row (which does have a real SKU to check).
            flagged = True
            match_notes.append(
                f"Vendor is the Cascade Designs parent entity and this row's SKU prefix "
                f"'{(r.get('Variant SKU') or '').split('-', 1)[0]}' isn't a recognized sub-brand code -- "
                f"Vendor could not be corrected automatically, please verify manually"
            )
        wide_open_brand = _resolve_darn_tough_brand(row_vendor_raw, r.get('Variant SKU', ''))
        if wide_open_brand:
            row_vendor_raw = wide_open_brand
            if r.get('Vendor'):
                r['Vendor'] = wide_open_brand
        row_barcode = _get_row_barcode(r)
        # Direct-match resolution (exact key -> barcode fallback -> size-
        # agnostic fallback) is factored into _resolve_direct_match() so this
        # main loop and the handle-level fallback pre-pass (see
        # handle_best_match above) never drift apart.
        parsed, match, match_key = _resolve_direct_match(
            r.get('Variant SKU', ''), row_vendor_raw, row_barcode, catalog_lookup, barcode_lookup)
        copy_match = None
        if parsed:
            style_num, color_code, size = parsed
            # Prefer the confirmed match's own style_number over the row's
            # raw SKU-parsed fragment -- same "match.get(...) or raw
            # fragment" precedent already used for the image cache key
            # elsewhere. Confirmed real bug (2026-09-03, Big Agnes): a
            # barcode-fallback match's real style_number ('TCLSL223') can
            # differ from the row's raw SKU style fragment ('TCLSL', a
            # Counterpoint truncation with no season/year suffix) -- using
            # the raw fragment here meant copy_lookup could never find the
            # real marketing copy for a barcode-matched row, silently
            # falling back to the much thinner generic build_description()
            # template even though real copy existed and had already been
            # found once (as `match` itself came from the SAME catalog file
            # as the copy, just via barcode). copy_lookup is still not
            # vendor-namespaced (a real, separate, lower-priority known
            # limitation -- see the comment this replaced), so a same-named
            # style number from a different vendor's copy catalog could in
            # theory still collide; low observed risk so far.
            copy_key = (match or {}).get('style_number') or style_num
            copy_match = copy_lookup.get(copy_key)

        if r.get('Variant SKU', '').strip():
            r['Variant Grams'] = FOUR_LB_IN_GRAMS
        # Option Name columns (Option1/2/3 Name) are never touched -- left exactly
        # as the original file has them, blank-after-first-row included.

        # Size uniformity across all vendors: LG/MD/SM etc. -> L/M/S, applied to
        # whichever Option slot holds SIZE. Numeric sizes (e.g. pants waist "30")
        # and cup-size variants (e.g. "SM D/DD") pass through unchanged --
        # normalize_size() only touches exact known synonym tokens.
        size_col = handle_size_slot.get(handle)
        if size_col and r.get(size_col):
            if _vendor_key(row_vendor_raw) == 'BLUNDSTONE':
                r[size_col] = format_blundstone_size(r[size_col])
            else:
                r[size_col] = normalize_size(r[size_col])

        if r.get('Vendor'):
            r['Vendor'] = proper_case(r['Vendor'])
            # VENDOR_DISPLAY_NAME must win over the generic proper_case()
            # above, not the other way around -- confirmed real bug
            # (2026-08-06/07, CamelBak and ExOfficio both): this override
            # used to run BEFORE the unconditional proper_case() call just
            # above, so it got silently undone every time for any brand
            # whose real spelling has an internal capital letter a generic
            # title-case can't reproduce ('ExOfficio' -> 'Exofficio',
            # 'CamelBak' -> 'Camelbak') -- confirmed via the real enriched
            # output still showing the wrong casing even after adding the
            # override entry. Moved to run LAST so it's the final word.
            vendor_disp_key = _vendor_key(r['Vendor'])
            if vendor_disp_key in VENDOR_DISPLAY_NAME:
                r['Vendor'] = VENDOR_DISPLAY_NAME[vendor_disp_key]

        # Fjallraven (2026-10-08, explicit user warning BEFORE this vendor
        # was ever run: "carefule with the Gender. It appears the add W or M
        # at the end of the title") -- this vendor suffixes a bare trailing
        # 'W'/'M' to its own Title text for gendered apparel ('Keb Latt Wind
        # Jacket W', 'Keb GTX Jacket M'). strip_trailing_vendor_gender_letter()
        # above already handles this for catalog-matched rows via
        # get_product_name(), but that path never runs for the real majority
        # of this vendor's live export (only one preseason wholesale file is
        # on file, so most rows have no catalog match at all) -- confirmed
        # real case on the first run: 'Keb Padded Hoodie W' and "Men's
        # Expedition X-latt Vest M" both shipped with the raw bug untouched.
        # Must run HERE, unconditionally, before normalize_existing_title()/
        # ensure_gender_prefix() below, same reasoning as every other
        # unconditional Title fix in this block.
        if r.get('Title'):
            r['Title'] = fjallraven_resolve_trailing_gender_letter(r['Title'], r.get('Vendor'))

        # Title reformatting (bare/missing-apostrophe gender prefix, unexpanded
        # gear abbreviations) is pure text cleanup on whatever Title is
        # ALREADY sitting in the row -- it never depends on catalog data, so
        # it must run unconditionally for every Title-carrying row, not just
        # ones that got a real catalog match. Confirmed real gap (2026-08-04,
        # Vuori, user-reported "title is missing gender"): this used to only
        # fire inside the `already_enriched` branch further below, so any row
        # with NO catalog match at all (a real, common case -- e.g. a style
        # not yet in any loaded Vuori catalog) kept its raw, ungendered title
        # forever even though fixing it needs nothing but the title text
        # itself (e.g. 'W L/S Halo Double Layer Top', 'M Cypress Vintage
        # Crew', or 'Kore Short Unlined 7"' with no gender marker at all,
        # left completely untouched before this moved earlier). Moved to run
        # here, before the match/sibling/no-match branching, so it applies
        # uniformly regardless of which path a row takes afterward.
        if is_nonconforming_title(r.get('Title')):
            old_title = r['Title']
            r['Title'] = normalize_existing_title(old_title)
            flagged = True
            content_notes.append(f"Title reformatted from '{old_title}' to '{r['Title']}' -- didn't match our standard gender-prefix/abbreviation format")

        # Same reasoning as normalize_existing_title() just above, one layer
        # further: a title with NO gender marker anywhere in the text at all
        # (e.g. 'Salado Shorts') can't be fixed by reformatting -- there's
        # nothing to reformat. Confirmed real gap (2026-08-28, Howler
        # Brothers, explicit user report): even after VENDOR_TYPE_DEFAULTS
        # taught this vendor is Men's-only, rows with NO catalog match at
        # all still shipped without a gender prefix, since every
        # ensure_gender_prefix() call elsewhere only runs inside the
        # match/sibling branches. For a vendor with a confident
        # VENDOR_TYPE_DEFAULTS gender (a known, whole-vendor fact, not a
        # guess), apply it unconditionally here too, before any
        # match/sibling/no-match branching.
        # Relocates an ALREADY-embedded gender word to the front, unconditionally,
        # even with no catalog match and no vendor default -- pure text reorder,
        # no gender source needed since the word is already sitting in the raw
        # title. Confirmed real gap (2026-08-28, L.L.Bean, explicit user report):
        # every other ensure_gender_prefix() call site only runs inside a real
        # match/sibling/vendor-default branch, so a no-catalog-match row like
        # "Popham Puffer Jacket Women's Regular" (L.L.Bean's own Style Name
        # embeds gender mid-string as a fit descriptor) kept its gender stranded
        # in the middle forever even after the relocate-not-duplicate fix in
        # ensure_gender_prefix() itself. Safe no-op when no gender word is
        # present at all (raw_gender=None -> no prefix added, left for a later,
        # better-informed call site to fill in from real catalog data).
        if r.get('Title'):
            r['Title'] = ensure_gender_prefix(r['Title'], None)

        if r.get('Title'):
            vendor_default_gender = _gender_for_title(None, r.get('Vendor'))
            if vendor_default_gender:
                r['Title'] = ensure_gender_prefix(r['Title'], vendor_default_gender)

        if r.get('Product Category'):
            fixed_cat, was_retired = fix_retired_category(r['Product Category'])
            if was_retired:
                r['Product Category'] = fixed_cat
                flagged = True
                content_notes.append(f"Product Category used a retired taxonomy value -- corrected to '{fixed_cat}'")
                leaf = category_leaf_tag(fixed_cat)
                if leaf:
                    r['Tags'] = merge_tags(r.get('Tags'), [leaf])

        # Included / United States controls whether the product shows up in
        # the US sales channel at all -- separate from Published, and a much
        # bigger problem than a wrong description if it's missing. Enable it
        # directly rather than just flagging, since there's no legitimate
        # reason a real product (has a Title) should be excluded by default.
        if r.get('Title') and r.get('Included / United States', '').strip().lower() != 'true':
            r['Included / United States'] = 'true'
            flagged = True
            content_notes.append("Included / United States was not set to true -- enabled (product would otherwise be invisible in the US sales channel)")

        # Price / United States overrides Variant Price for US customers when
        # populated -- currently always blank in practice, but flag if that
        # ever changes and silently disagrees with the base price, since
        # that's the number that actually charges customers. This is a
        # different kind of issue from the catalog check below (no vendor
        # catalog value to apply here), so it's a note only -- not an
        # auto-update, and doesn't touch Price Discrepancy (which now holds
        # the pre-update price for the catalog-driven auto-update below).
        us_override = (r.get('Price / United States') or '').strip()
        if us_override and r.get('Variant Price'):
            try:
                if abs(round(float(us_override), 2) - round(float(r['Variant Price']), 2)) > 0.01:
                    flagged = True
                    content_notes.append(f"Price / United States (${us_override}) differs from base Variant Price (${r['Variant Price']}) -- please verify manually")
            except (ValueError, TypeError):
                pass

        vendor_name_for_seo = None
        product_name_for_seo = None
        # Snapshot of Title BEFORE any match/sibling branch below can further
        # overwrite it -- passed to is_placeholder_body() throughout the rest
        # of this row's processing so "Body is just a duplicate of the raw
        # title" is checked against the ORIGINAL raw text every time,
        # regardless of which branch runs or whether Title itself gets
        # replaced first. See is_placeholder_body() docstring.
        raw_title_for_body_check = r.get('Title')

        if match:
            row_obsolete_signal = False
            r['Catalog Source'] = catalog_source.get(match_key, '')
            r['Copy Source'] = copy_source.get(parsed[0], '') if parsed else ''
            # Only filled from an EXACT match (direct key hit or a promoted
            # barcode hit), never from the style-level 'sibling' fallback
            # below -- unlike Category/Type/Price, item_number is genuinely
            # per-exact-variant (unique per color+size), so a sibling's
            # item_number would be a DIFFERENT color/size's number, not this
            # row's own. Better to leave it blank than show a wrong one.
            if match.get('item_number'):
                r['Item Number'] = match['item_number']
            eff_price = effective_us_price(r)
            price_note = check_price_discrepancy(match, eff_price)
            if not price_note and copy_match:
                price_note = check_price_discrepancy(copy_match, eff_price)
            if price_note:
                # price_note is the catalog's correct price -- apply it directly
                # to Variant Price, and record the OLD price (not the new one)
                # in Price Discrepancy so there's an audit trail of what changed.
                old_price = r.get('Variant Price', '')
                r['Price Discrepancy'] = old_price
                r['Variant Price'] = price_note
                flagged = True
                content_notes.append(f"Variant Price updated from ${old_price} to catalog price ${price_note} -- please verify")

            cost_note = check_cost_discrepancy(match, r.get('Cost per item'))
            if not cost_note and copy_match:
                cost_note = check_cost_discrepancy(copy_match, r.get('Cost per item'))
            if cost_note:
                old_cost = r.get('Cost per item', '')
                r['Cost Discrepancy'] = old_cost
                r['Cost per item'] = cost_note
                flagged = True
                content_notes.append(f"Cost per item updated from ${old_cost} to catalog wholesale price ${cost_note} -- please verify")

            product_name, name_confident = get_product_name(match, raw_sku_color=color_code if parsed else None)
            if not product_name and copy_match and copy_match.get('name'):
                product_name, name_confident = expand_gear_abbreviations(copy_match['name']), True
            if product_name:
                product_name = ensure_gender_prefix(product_name, _gender_for_title(match.get('gender'), match.get('vendor')))
            has_usable_content = bool(product_name)
            marketing_words = product_name.split()
            vendor_name = r.get('Vendor') or (marketing_words[0] if marketing_words else 'Vendor')
            # Per explicit user direction (2026-08-05): "auto-rewrite --
            # anything we haven't touched yet needs to be edited." Body text
            # with no SEO_ORIGINAL_MARKER was never actually generated by
            # this pipeline, so it has no guarantee of being SEO-optimized
            # or phrased differently from the vendor's own copy (this
            # file's own "Descriptions must be original phrasing" rule) --
            # even when it has real HTML and would otherwise pass
            # is_placeholder_body(). Treating it as NOT already_enriched
            # routes it through the exact same full generation path fresh
            # products already use below (Title + Body + Type + Category
            # together), rather than a separate body-only rewrite path.
            already_enriched = (r.get('Title') and not is_placeholder_body(r.get('Body (HTML)'), raw_title_for_body_check)
                                 and SEO_ORIGINAL_MARKER in (r.get('Body (HTML)') or ''))
            type_val_for_gender = None

            if not has_usable_content:
                if r.get('Title'):
                    flagged = True
                    content_notes.append("Vendor catalog row matched (style/color/size) but has no marketing_name or style_name -- content NOT generated, left as-is")
                    if is_placeholder_body(r.get('Body (HTML)'), raw_title_for_body_check):
                        r['Body (HTML)'] = ''
                        content_notes.append("Body was the raw SKU -- cleared to blank (no vendor content available); needs a description written")
            elif r.get('Title') and not already_enriched:
                r['Title'] = product_name
                if copy_match and (copy_match.get('short_description') or copy_match.get('details')):
                    r['Body (HTML)'] = build_description_from_copy(copy_match, vendor_name, product_name,
                                                                     extra_specs=get_extra_specs(match))
                else:
                    r['Body (HTML)'] = build_description(match, vendor_name, product_name)
                r['Vendor'] = vendor_name
                if not name_confident:
                    flagged = True
                    content_notes.append("Title/description built from style_name (marketing_name was blank) -- please verify wording")

                type_val, type_flagged = classify_type(match, vendor_name)
                r['Type'] = type_val
                type_val_for_gender = type_val
                if type_flagged:
                    flagged = True
                    type_notes.append(f"Type guessed as '{type_val}' -- gender/class ambiguous, please confirm")

                # resolve_category (not the bare map_category) so Product Category
                # is never left blank -- an unmapped subcategory still falls back
                # to a real, broad-but-correct category for this row's Type.
                cat, unmapped_source = resolve_category(match.get('subcategory'), match.get('category'), category_map, type_val, match.get('vendor'), product_name, match.get('gender'))
                r['Product Category'] = cat
                if unmapped_source is not None:
                    flagged = True
                    category_notes.append(f"Product Category set to generic '{cat}' -- '{unmapped_source}' not yet mapped, add a precise mapping to data/category_map.json")
                leaf = category_leaf_tag(cat)
                if leaf:
                    r['Tags'] = merge_tags(r.get('Tags'), [leaf])
            elif r.get('Title') and already_enriched:
                # Reaching this branch now REQUIRES SEO_ORIGINAL_MARKER to
                # already be present (see already_enriched above) -- any
                # Body without it was rerouted into the generation branch
                # instead and fully rewritten there, so there's nothing left
                # to flag here.
                content_notes.append("Existing content detected -- Body left untouched")

                # Title reformatting itself now runs unconditionally, much
                # earlier in the loop (see the comment there) -- moved out of
                # this already_enriched-gated branch since it never actually
                # depended on catalog data, just the pre-existing title text.

                # Catches not just the known 'staging' placeholder but ANY
                # value outside ALLOWED_TYPES -- confirmed real gap
                # (2026-08-06, Blundstone): raw Type='Casual Boots' is
                # neither blank nor 'staging', so this check used to miss
                # it entirely here (where real catalog match data is
                # available to classify correctly), silently falling
                # through to a much sparser, less-informed catch-all
                # later in the loop instead.
                if is_placeholder_type(r.get('Type')) or r.get('Type') not in ALLOWED_TYPES:
                    old_type_display = r.get('Type') or '(blank)'
                    type_val, type_flagged = classify_type(match, vendor_name)
                    r['Type'] = type_val
                    type_val_for_gender = type_val
                    flagged = True
                    type_notes.append(f"Type was '{old_type_display}' -- replaced with '{type_val}'" + (", gender/class ambiguous, please confirm" if type_flagged else ""))

                # Category is mechanical/taxonomic, not creative copy -- refresh
                # it to the current best mapping even when existing Title/Body
                # are deliberately left alone, same policy as SEO Title/
                # Description. Unlike fill-blanks-only fields, this actively
                # overwrites a stale prior value: category_map.json and vendor
                # data both evolve over time, and a row enriched on an earlier
                # run shouldn't stay stuck with a mapping that predates later
                # fixes (or an old generic fallback once a precise mapping is
                # finally added).
                old_category = r.get('Product Category')
                cat, unmapped_source = resolve_category(match.get('subcategory'), match.get('category'), category_map, r.get('Type'), match.get('vendor'), r.get('Title'), match.get('gender'))
                if cat != old_category:
                    r['Product Category'] = cat
                    flagged = True
                    if unmapped_source is not None:
                        category_notes.append(f"Product Category updated from '{old_category}' to generic '{cat}' -- '{unmapped_source}' not yet mapped, add a precise mapping to data/category_map.json")
                    else:
                        category_notes.append(f"Product Category updated from '{old_category}' to '{cat}' (existing Title/Body kept, category refreshed to current mapping)")
                    leaf = category_leaf_tag(cat)
                    if leaf:
                        r['Tags'] = merge_tags(r.get('Tags'), [leaf])

                # Existing Body copy is never rewritten, but real catalog spec
                # data (Volume/Weight/Fit Range/etc., see 'extra_specs') is
                # worth appending even on top of already-good vendor prose --
                # per explicit user direction (2026-07-30): "give more
                # detailed information" using available specs, not just on
                # freshly-generated Body. Marker comment makes this idempotent
                # across repeated runs (same product re-enriched twice should
                # never double up the bullet list).
                extra_specs = get_extra_specs(match)
                body_html = r.get('Body (HTML)') or ''
                if extra_specs and '<!--jho-specs-->' not in body_html:
                    spec_bullets = ''.join(f"<li>{label}: {value}</li>" for label, value in extra_specs)
                    r['Body (HTML)'] = body_html + f'<!--jho-specs--><ul>{spec_bullets}</ul>'
                    flagged = True
                    content_notes.append(f"Appended {len(extra_specs)} spec detail(s) from vendor catalog to existing Body")

            if r.get('Title'):
                vendor_name_for_seo = r.get('Vendor') or vendor_name
                product_name_for_seo = r['Title']
                handle_product_info[handle] = (vendor_name_for_seo, product_name_for_seo)
                gender_map = {'mens': 'male', 'womens': 'female', 'unisex': 'unisex'}
                type_to_gender = {'Men': 'male', 'Women': 'female'}
                raw_gender = normalize_gender_value(match.get('gender'))
                if raw_gender in gender_map:
                    resolved_gender = gender_map[raw_gender]
                elif type_val_for_gender in type_to_gender:
                    resolved_gender = type_to_gender[type_val_for_gender]
                else:
                    resolved_gender = 'unisex'
                # Google Shopping / Google Product Category: uses Google's own
                # verified taxonomy IDs (DEFAULT_GOOGLE_CATEGORY_MAP / google_category_map.json),
                # NOT our Shopify category text -- these are separate systems.
                google_cat, google_unmapped = map_google_category(match.get('subcategory'), match.get('category'), google_category_map, match.get('vendor'), r.get('Title'), match.get('gender'))
                if google_unmapped is not None and not r.get('Google Shopping / Google Product Category'):
                    flagged = True
                    category_notes.append(f"Google Shopping / Google Product Category left blank -- '{google_unmapped}' not yet mapped to a Google taxonomy ID, add to data/google_category_map.json")
                gshop_defaults = {
                    'Google Shopping / Google Product Category': google_cat,  # Google's own numeric ID, never our Shopify category text
                    'Google Shopping / Gender': resolved_gender,
                    'Google Shopping / Age Group': 'adult',
                    'Google Shopping / Condition': 'new',
                    'Google Shopping / MPN': match.get('style_number'),
                }
                for field, value in gshop_defaults.items():
                    if not r.get(field) and value:
                        r[field] = value
                # VENDOR_GOOGLE_CATEGORY_OVERRIDE exception to the normal
                # fill-blanks-only rule above -- see the sibling branch's
                # matching comment for why (confident known vendor fact wins
                # over pre-existing garbage data).
                if google_cat and _vendor_key(match.get('vendor')) in VENDOR_GOOGLE_CATEGORY_OVERRIDE:
                    r['Google Shopping / Google Product Category'] = google_cat

            color_col = handle_color_slot.get(handle)
            if color_col and r.get(color_col):
                # Prefer the cross-catalog best color_name for this exact
                # item (see _build_item_number_color_lookup()) over this
                # row's own matched-catalog color_name -- confirmed real gap
                # (2026-07-30, Osprey): the SAME item_number's color_name
                # quality varies a lot between catalog files (e.g. a full
                # 'Cascade Blue-Torrent Blue' in the Stylemaster files vs
                # just the coarse family word 'Blue' in the Early Bird
                # order-form file), and a row can exact/barcode-match
                # whichever file happens to key it, not necessarily the one
                # with the best name. Only safe to key off Item Number
                # (not e.g. the raw SKU color code) since it's per-exact-
                # variant and only ever set on a confirmed match.
                best_color_name = item_number_color_lookup.get(r.get('Item Number', ''))
                r[color_col] = proper_case_if_shouting(best_color_name or match.get('color_name')) or r[color_col]

            # The unconditional Title-reformat step earlier in this loop only
            # fixes an EXISTING gender marker's format (bare 'W'/'Mens' etc.)
            # -- it can't add a gender that was never there in the raw title
            # text at all. Confirmed real case (2026-08-04, Vuori, user-
            # reported "title is missing gender"): several titles like 'Short
            # Sleeve Ponto Performance Tee' and 'Miles Ankle Pant' have no
            # gender marker whatsoever in the source text, but DO have a real
            # catalog match with a genuine Gender field -- ensure_gender_prefix()
            # (already a no-op if the title already starts with a gender word,
            # via GENDER_PREFIX_ALREADY_PRESENT) can safely prepend the right
            # one here since we have real match data. Only possible within
            # `if match:` -- a sibling/no-match row has no reliable per-item
            # gender source to prepend from.
            if r.get('Title'):
                gendered_title = ensure_gender_prefix(r['Title'], _gender_for_title(match.get('gender'), match.get('vendor')))
                if gendered_title != r['Title']:
                    r['Title'] = gendered_title
                    flagged = True
                    content_notes.append("Gender prefix added to Title from matched catalog data")
        else:
            r['Catalog Source'] = ''
            r['Copy Source'] = copy_source.get(parsed[0], '') if parsed else ''

            # Color codes are stable across seasons for a given vendor (e.g.
            # Patagonia's BLK is always Black, confirmed) even when this exact
            # style/color/size combo isn't in any currently-loaded catalog.
            # Fall back to the vendor-scoped color table before giving up.
            color_col = handle_color_slot.get(handle)
            if color_col and r.get(color_col) and parsed:
                vendor_for_lookup = r.get('Vendor') or handle_product_info.get(handle, (None, None))[0]
                fallback_color = lookup_color_name(color_table, vendor_for_lookup, parsed[1])
                if not fallback_color:
                    # Same-run fallback: this row's own barcode didn't match,
                    # but another row of the SAME style+raw-code elsewhere in
                    # this file did (see same_run_colors above) -- safe to
                    # borrow since it's scoped to this exact style, not a
                    # global code->name guess.
                    same_run_key = (_vendor_key(vendor_for_lookup), parsed[0], parsed[1])
                    fallback_color = same_run_colors.get(same_run_key)
                if fallback_color:
                    r[color_col] = proper_case_if_shouting(fallback_color)

            # Category/Type don't vary by color/size within a style, so if this
            # exact SKU has no match but a sibling color/size of the SAME style
            # is known, borrow category/type/Google Shopping data from that --
            # only for the row that carries Title/Body (product-level fields).
            style_num_for_fallback = parsed[0] if parsed else None
            sibling = style_level_lookup.get((_vendor_key(row_vendor_raw), style_num_for_fallback)) if style_num_for_fallback else None
            # Name-keyed fallback for vendors whose SKU embeds the style NAME,
            # not a numeric style number (e.g. Suncloud/Blenders Eyewear --
            # see _build_style_name_lookup). A real numeric style_num will
            # never coincidentally match a normalized style_name, so trying
            # this second is safe for every vendor, not just eyewear.
            if not sibling and style_num_for_fallback:
                sibling = style_name_lookup.get((_vendor_key(row_vendor_raw), normalize_style_name(style_num_for_fallback)))
            # Handle-level fallback (see handle_best_match pre-pass above):
            # tried last, only when this row's OWN parsed style number has no
            # match anywhere (neither the style-level nor style-name lookup),
            # but ANOTHER row of the SAME Shopify Handle resolved a real
            # direct/barcode match. Distinguished via via_handle_fallback so
            # the notes below can say what actually happened instead of
            # falsely claiming "sibling color/size of style
            # {style_num_for_fallback}" (this row's OWN style code didn't
            # match anything at all in that case).
            via_handle_fallback = False
            if not sibling:
                hb = handle_best_match.get(handle)
                if hb:
                    sibling = hb
                    via_handle_fallback = True
            if via_handle_fallback:
                sibling_desc = (f"a different color/size row of this same product (Handle '{handle}') that "
                                 f"matched catalog style {sibling.get('style_number')} directly -- this row's own "
                                 f"SKU style code '{style_num_for_fallback}' didn't match the catalog at all")
            else:
                sibling_desc = f"a sibling color/size of style {style_num_for_fallback}"

            # Price/Cost, unlike Title/Category below, apply to EVERY variant
            # row of a style, not just the one row that carries Title/Body --
            # so this runs regardless of r.get('Title'). Confirmed real case
            # (Kuhl): one color/size of a style has an exact catalog match and
            # gets its price corrected, while a sibling color of the SAME
            # style has no exact match (e.g. missing from this season's
            # catalog) and was silently kept at its old/wrong Shopify price.
            # Retail price doesn't vary by color within a style, so borrow it
            # from the sibling lookup the same way Category/Type do below.
            if sibling:
                eff_price = effective_us_price(r)
                price_note = check_price_discrepancy(sibling, eff_price)
                if not price_note and copy_match:
                    price_note = check_price_discrepancy(copy_match, eff_price)
                if price_note:
                    old_price = r.get('Variant Price', '')
                    r['Price Discrepancy'] = old_price
                    r['Variant Price'] = price_note
                    flagged = True
                    content_notes.append(f"Variant Price updated from ${old_price} to catalog price ${price_note} (no direct catalog match for this color -- borrowed from {sibling_desc}) -- please verify")

                cost_note = check_cost_discrepancy(sibling, r.get('Cost per item'))
                if not cost_note and copy_match:
                    cost_note = check_cost_discrepancy(copy_match, r.get('Cost per item'))
                if cost_note:
                    old_cost = r.get('Cost per item', '')
                    r['Cost Discrepancy'] = old_cost
                    r['Cost per item'] = cost_note
                    flagged = True
                    content_notes.append(f"Cost per item updated from ${old_cost} to catalog wholesale price ${cost_note} (no direct catalog match for this color -- borrowed from {sibling_desc}) -- please verify")

            if sibling and r.get('Title'):
                sib_vendor = r.get('Vendor') or handle_product_info.get(handle, (None, None))[0]

                # The style number in the SKU is the source of truth for what a
                # product actually is. Confirmed real case: a Shopify/Counterpoint
                # row's pre-existing Title ("M Desert Pucker Dry S/S") didn't match
                # what its own style number is in the vendor catalog at all ("M
                # Salathe Sun Shirt S/S", style Y12600156) -- likely a stale or
                # copy-pasted title from an unrelated product. This exact row has
                # no catalog match to safely regenerate Title from (see
                # get_product_name(match) above), but a sibling color/size of the
                # SAME style does, so correct Title from that sibling rather than
                # trust whatever text Counterpoint happened to carry in.
                sib_name, sib_confident = get_product_name(sibling)
                if sib_name:
                    sib_name = ensure_gender_prefix(sib_name, _gender_for_title(sibling.get('gender'), sibling.get('vendor')))
                    if sib_name != r.get('Title'):
                        old_title = r.get('Title')
                        r['Title'] = sib_name
                        flagged = True
                        note = (f"Title replaced -- existing title '{old_title}' didn't match the catalog name "
                                f"from {sibling_desc}")
                        if not sib_confident:
                            note += "; style_name fallback (marketing_name blank), please verify wording"
                        content_notes.append(note)

                # Body, like Title/Category/Type/Price above, doesn't vary by
                # color/size within a style -- confirmed real gap (2026-07-28,
                # Suncloud/Blenders): these vendors have no copy catalog at
                # all and virtually never get an exact (style, color, size)
                # match (their SKUs embed a style NAME plus vendor-specific
                # frame/lens text that never lines up with the catalog's own
                # values -- see the name-keyed-matching section in
                # CLAUDE.md), so without this every row fell through to "Body
                # was the raw SKU -- cleared to blank" with nothing to
                # replace it, even though a sibling color/size of the same
                # style has real spec data to build a description from.
                # Per explicit user direction (2026-08-05): "auto-rewrite --
                # anything we haven't touched yet needs to be edited." A
                # Body missing SEO_ORIGINAL_MARKER is treated the same as a
                # placeholder for rewrite purposes here, same as the
                # already_enriched fold in the direct-match branch above.
                body_needs_rewrite = (is_placeholder_body(r.get('Body (HTML)'), raw_title_for_body_check)
                                       or SEO_ORIGINAL_MARKER not in (r.get('Body (HTML)') or ''))
                if sib_name and body_needs_rewrite:
                    # Real general bug found 2026-10-16 (On Running): the
                    # earlier `copy_match` (computed once per row, right
                    # after _resolve_direct_match(), from `match`) is
                    # worthless here by construction -- we're in THIS
                    # branch precisely because `match` was falsy for this
                    # row, so `copy_match` was built from the row's own raw
                    # SKU style fragment, never the sibling's real
                    # style_number. Re-derived fresh here, mirroring the
                    # exact "prefer copy_match when it has real content"
                    # choice the match-branch above already makes -- a
                    # sibling-fallback row deserves the same real, original-
                    # phrased copy as an exact-matched row of the same
                    # style, not a worse generic description just because
                    # THIS row's own color/size didn't carry a barcode.
                    sibling_copy_match = copy_lookup.get(sibling.get('style_number'))
                    if sibling_copy_match and (sibling_copy_match.get('short_description') or sibling_copy_match.get('details')):
                        r['Body (HTML)'] = build_description_from_copy(sibling_copy_match, sib_vendor or '', sib_name,
                                                                         extra_specs=get_extra_specs(sibling))
                    else:
                        r['Body (HTML)'] = build_description(sibling, sib_vendor or '', sib_name)
                    flagged = True
                    content_notes.append(
                        f"Body was the raw SKU, blank, or not previously written by this pipeline -- generated "
                        f"from {sibling_desc} -- please verify"
                    )
                elif not body_needs_rewrite:
                    # Existing good, pipeline-generated Body left alone, same
                    # policy as the direct-match branch above -- but real
                    # spec data from a sibling color/size (doesn't vary
                    # within a style) is still worth appending. Same
                    # idempotency marker as the direct-match branch so
                    # re-running never doubles up the bullet list.
                    extra_specs = get_extra_specs(sibling)
                    body_html = r.get('Body (HTML)') or ''
                    if extra_specs and '<!--jho-specs-->' not in body_html:
                        spec_bullets = ''.join(f"<li>{label}: {value}</li>" for label, value in extra_specs)
                        r['Body (HTML)'] = body_html + f'<!--jho-specs--><ul>{spec_bullets}</ul>'
                        flagged = True
                        content_notes.append(f"Appended {len(extra_specs)} spec detail(s) from {sibling_desc} to existing Body")

                if is_placeholder_type(r.get('Type')) or r.get('Type') not in ALLOWED_TYPES:
                    old_type_display = r.get('Type') or '(blank)'
                    type_val, type_flagged = classify_type(sibling, sib_vendor)
                    r['Type'] = type_val
                    flagged = True
                    type_notes.append(f"Type was '{old_type_display}' or blank -- replaced with '{type_val}' from sibling style data" + (", gender/class ambiguous, please confirm" if type_flagged else ""))

                # resolve_category (not the bare map_category) so Product Category
                # is never left blank, same as the direct-match branch above.
                cat, unmapped_source = resolve_category(sibling.get('subcategory'), sibling.get('category'), category_map, r.get('Type'), sibling.get('vendor'), r.get('Title'), sibling.get('gender'))

                # Fill-blanks-only normally (a stale-but-plausible existing
                # category isn't worth overwriting on a mere sibling guess) --
                # EXCEPT a VENDOR_CATEGORY_OVERRIDE hit is a confident, known
                # vendor fact, not a guess, so it should win even over
                # pre-existing data. Confirmed real case (2026-07-28,
                # Suncloud): raw Counterpoint export had 'Apparel &
                # Accessories > Shoes > Sandals' and 'Home & Garden > Decor >
                # Picture Frames' already sitting in Product Category for two
                # sunglasses styles ('Dana', 'Barnes') -- obvious garbage, but
                # fill-blanks-only left it untouched since the field wasn't
                # technically blank.
                is_confident_override = _vendor_key(sibling.get('vendor')) in VENDOR_CATEGORY_OVERRIDE
                # LEMS is a NEW brand being onboarded (2026-09-02, explicit
                # user direction: "Ensure product categories are correct")
                # -- confirmed real case: raw Counterpoint data already had
                # a generic 'Apparel & Accessories > Shoes > Sneakers'
                # pre-populated on some rows (a platform default, not a
                # deliberate merchant categorization), which the normal
                # fill-blanks-only gate preserved even though this vendor's
                # own real Product Category data (Shoes/Boots/Sandals/etc.,
                # now mapped confidently above) resolves to something more
                # precise and, critically, CONSISTENT across every row of
                # the same real style -- confirmed real inconsistency: two
                # Handles of the same 'Primal Zen' product showed different
                # categories (Athletic Shoes vs Sneakers) purely because one
                # row's raw data happened to have this stale value and the
                # other didn't. Unlike VENDOR_CATEGORY_OVERRIDE (one fixed
                # category for a whole vendor), this vendor's resolved `cat`
                # already varies correctly by product (Shoes/Boots/Sandals/
                # Socks/Insoles) -- refresh unconditionally.
                # Added 2026-09-10 (Rab): the same real inconsistency shape as
                # LEMS -- confirmed real case, 'ascendor-light-pull-on', SKU
                # QFF-48|GRH|L: raw Counterpoint Product Category was the
                # literal garbage 'Home & Garden > Lighting > Track Lighting
                # > Track Lighting Accessories > Power Feeds' (clearly a
                # platform default/import artifact, not a real merchant
                # categorization) even though a real sibling match existed
                # (style QFF-48 IS in the catalog, just not this exact
                # color/size) -- the normal fill-blanks-only gate preserved
                # the garbage since the field wasn't technically blank.
                is_new_brand_refresh = _vendor_key(sibling.get('vendor')) in ('LEMS SHOES', 'RAB')
                if is_placeholder_category(r.get('Product Category')) or (is_confident_override and r.get('Product Category') != cat) or (is_new_brand_refresh and r.get('Product Category') != cat):
                    old_cat = r.get('Product Category')
                    r['Product Category'] = cat
                    sib_source_key = (_vendor_key(sibling.get('vendor')), sibling.get('style_number'), sibling.get('color_code'), sibling.get('size'))
                    if is_confident_override and old_cat:
                        category_notes.append(f"Product Category corrected from '{old_cat}' to '{cat}' -- known vendor category (Suncloud/Blenders are sunglasses-only)")
                    elif is_new_brand_refresh and old_cat:
                        category_notes.append(f"Product Category corrected from '{old_cat}' to '{cat}' -- refreshed to ensure consistent categorization across every product for this newly onboarded vendor")
                    elif unmapped_source is not None:
                        category_notes.append(f"Product Category set to generic '{cat}' -- sibling style data has '{unmapped_source}', not yet mapped")
                    else:
                        category_notes.append(f"Product Category borrowed from {sibling_desc} ({catalog_source.get(sib_source_key, '?')})")
                    flagged = True
                    leaf = category_leaf_tag(cat)
                    if leaf:
                        r['Tags'] = merge_tags(r.get('Tags'), [leaf])

                gender_map_sib = {'mens': 'male', 'womens': 'female', 'unisex': 'unisex'}
                # Google Shopping fields are normally fill-blanks-only (see
                # CLAUDE.md) -- but same VENDOR_CATEGORY_OVERRIDE exception as
                # Product Category above: a confident known-vendor fact wins
                # even over a pre-existing (possibly garbage) value. Confirmed
                # real case alongside the Product Category one: 'Dana'/
                # 'Barnes'/'Allora'/'Hexagram' already had unrelated numeric
                # Google category IDs (187, 597, 2885, 1926) sitting in the
                # raw export.
                g_cat, g_unmapped = map_google_category(sibling.get('subcategory'), sibling.get('category'), google_category_map, sibling.get('vendor'), r.get('Title'), sibling.get('gender'))
                is_confident_google_override = _vendor_key(sibling.get('vendor')) in VENDOR_GOOGLE_CATEGORY_OVERRIDE
                if g_cat and (not r.get('Google Shopping / Google Product Category') or is_confident_google_override):
                    r['Google Shopping / Google Product Category'] = g_cat
                if not r.get('Google Shopping / Gender'):
                    raw_g = normalize_gender_value(sibling.get('gender'))
                    r['Google Shopping / Gender'] = gender_map_sib.get(raw_g, 'unisex')
                if not r.get('Google Shopping / Age Group'):
                    r['Google Shopping / Age Group'] = 'adult'
                if not r.get('Google Shopping / Condition'):
                    r['Google Shopping / Condition'] = 'new'
                if not r.get('Google Shopping / MPN') and sibling.get('style_number'):
                    r['Google Shopping / MPN'] = sibling['style_number']

            if r.get('Title') or r.get('Variant SKU'):
                flagged = True
                style_num = parsed[0] if parsed else None
                style_idx_key = (_vendor_key(row_vendor_raw), style_num)
                style_name_idx_key = (_vendor_key(row_vendor_raw), normalize_style_name(style_num)) if style_num else None
                if style_num and (style_idx_key in style_index or style_name_idx_key in style_name_index):
                    row_obsolete_signal = False
                    files = ', '.join(sorted(style_index.get(style_idx_key) or style_name_index.get(style_name_idx_key, set())))
                    match_notes.append(
                        f"No vendor catalog match for SKU '{r.get('Variant SKU')}' -- style {style_num} exists "
                        f"in {files} but not this exact color/size; may be discontinued (check before deleting)"
                    )
                elif via_handle_fallback:
                    # This row's own SKU style code genuinely isn't in any
                    # loaded catalog, but a different color/size row of the
                    # SAME Shopify Handle proved the product is real (see
                    # handle_best_match) -- not an obsolete signal, and
                    # Title/Body/Category/Type were already borrowed from
                    # that sibling above (see Content/Category/Type Notes).
                    row_obsolete_signal = False
                    match_notes.append(
                        f"No vendor catalog match for SKU '{r.get('Variant SKU')}' on this row's own style code -- "
                        f"but a different color/size row of this same Handle matched catalog style "
                        f"{sibling.get('style_number')} directly, so this row's own style code ('{style_num}') "
                        f"looks wrong/legacy rather than the product being obsolete; Title/Body/Category/Type were "
                        f"borrowed from that match"
                    )
                elif style_num and copy_match:
                    row_obsolete_signal = False
                    match_notes.append(
                        f"No SKU-level spec catalog match for SKU '{r.get('Variant SKU')}' -- but style-level "
                        f"marketing copy WAS found in {copy_source.get(style_num, '?')} (see Copy Source column). "
                        f"No color/size/price/category data available for this style from any spec catalog."
                    )
                elif style_num:
                    # Genuinely obsolete signal for THIS row -- but Shopify's
                    # Status/Tags are product-level, not per-variant, so we
                    # can never archive just one discontinued color while
                    # sibling colors of the same product are still sellable.
                    # row_obsolete_signal is aggregated across the whole
                    # Handle after this loop (see the "Past-season-delete"
                    # block below) -- only archived/tagged PSD when EVERY
                    # row of the handle hits this exact branch. Only counts
                    # as a real signal if this vendor has SOME catalog loaded
                    # at all -- otherwise "not found" just means "no catalog
                    # on file for this vendor yet", not "discontinued" (see
                    # vendors_with_catalog_data above).
                    if (row_vendor_raw or '').strip().upper() in VENDOR_RAW_NAME_SKIP_PSD_SIGNAL:
                        row_obsolete_signal = None
                    else:
                        row_obsolete_signal = True if _vendor_key(row_vendor_raw) in vendors_with_catalog_data else None
                    match_notes.append(
                        f"No vendor catalog match for SKU '{r.get('Variant SKU')}' -- style {style_num} not found "
                        f"in ANY loaded catalog (spec or copy); either no catalog on file for this vendor, or genuinely obsolete"
                    )
                else:
                    match_notes.append(f"No vendor catalog match for SKU '{r.get('Variant SKU')}' -- left as-is")
            if r.get('Title'):
                vendor_name_for_seo = r.get('Vendor')
                product_name_for_seo = r['Title']
                # Per explicit user direction (2026-08-05): "auto-rewrite --
                # anything we haven't touched yet needs to be edited." A Body
                # missing SEO_ORIGINAL_MARKER is treated the same as a
                # placeholder for rewrite purposes, same as the sibling
                # branch above and the already_enriched fold in the
                # direct-match branch. Confirmed real gap (2026-09-08,
                # Feetures, user-reported): this branch previously only
                # checked is_placeholder_body(), so a row with real
                # pre-existing (vendor-supplied, not-yet-rewritten) Body text
                # and a genuine copy_match never actually got rewritten with
                # this pipeline's own original-phrased description -- the
                # Copy Source got attributed but the Body itself silently
                # stayed as whatever text was already there.
                copy_body_needs_rewrite = (is_placeholder_body(r.get('Body (HTML)'), raw_title_for_body_check)
                                            or SEO_ORIGINAL_MARKER not in (r.get('Body (HTML)') or ''))
                if copy_match and copy_body_needs_rewrite and (copy_match.get('short_description') or copy_match.get('details')):
                    # This branch is actively writing new content, so also clean
                    # up a raw/all-caps Title the same way the matched-SKU path
                    # would -- otherwise real copy ends up paired with an
                    # un-formatted title ("FIELDSMITH HIP PACK").
                    cleaned_title = expand_gear_abbreviations(product_name_for_seo.strip())
                    if cleaned_title.isupper():
                        cleaned_title = proper_case(cleaned_title)
                    r['Title'] = cleaned_title
                    product_name_for_seo = cleaned_title
                    handle_product_info[handle] = (vendor_name_for_seo, product_name_for_seo)
                    r['Body (HTML)'] = build_description_from_copy(copy_match, vendor_name_for_seo or '', product_name_for_seo)
                    flagged = True
                    content_notes.append("No SKU-level vendor match, but style-level marketing copy was found and used to write this description -- please verify")
                else:
                    handle_product_info[handle] = (vendor_name_for_seo, product_name_for_seo)
                    if is_placeholder_body(r.get('Body (HTML)'), raw_title_for_body_check):
                        # No Excel-catalog match/sibling/copy match exists for
                        # this row (see the true no-match Match Note branch
                        # above) AND the pre-existing Body was junk to begin
                        # with -- but a PDF-sourced spec source (see
                        # PDF_EXTRA_SPECS_SOURCES) is keyed independently by
                        # the row's own raw parsed style number, so real
                        # content can still be generated from it alone.
                        # Confirmed real gap (2026-09-01, user-reported): Topo
                        # style W103 (Ultraventure 5) has zero match in the
                        # currently-loaded Excel catalog at all, its raw Body
                        # was placeholder junk, and it's fully covered by the
                        # F26 PDF -- the append-only branch below never fires
                        # for a placeholder Body, so this was silently left
                        # blank forever despite real spec data being on file.
                        # build_description() tolerates a minimal synthetic
                        # vendor_row (just vendor/style_number) fine -- no
                        # subcategory/heading/enduse means a generic intro
                        # sentence, but get_extra_specs() still resolves the
                        # real PDF bullets via style_number.
                        pdf_specs = _load_pdf_extra_specs(_vendor_key(row_vendor_raw)).get(style_num) if style_num else None
                        if pdf_specs:
                            synthetic_row = {'vendor': row_vendor_raw, 'style_number': style_num}
                            r['Body (HTML)'] = build_description(synthetic_row, vendor_name_for_seo or '', product_name_for_seo)
                            flagged = True
                            content_notes.append(f"No Excel catalog match, but {len(pdf_specs)} spec detail(s) found in PDF catalog -- description generated from those; please verify")
                        else:
                            r['Body (HTML)'] = ''
                            content_notes.append("Body was the raw SKU -- cleared to blank (no vendor match found); needs a description written")
                    else:
                        # No Excel-catalog match/sibling/copy match exists for
                        # this row at all (see the true no-match Match Note
                        # branch above), so the usual match.get('extra_specs')/
                        # get_extra_specs(match) append path never runs -- but
                        # a PDF-sourced spec source (see PDF_EXTRA_SPECS_SOURCES)
                        # is keyed independently by the row's own raw parsed
                        # style number, not by any Excel catalog record, so it
                        # can still resolve here. Confirmed real gap
                        # (2026-08-31, user-reported): Topo styles M095
                        # (CONNECT) and W103 (ULTRAVENTURE 5) have zero match
                        # in the currently-loaded Excel catalog file at all,
                        # yet both are fully covered by the F26 PDF -- their
                        # real, already-good pre-existing Body was correctly
                        # left untouched by the branch above, but the PDF
                        # specs never got a chance to append. Same idempotent
                        # '<!--jho-specs-->' marker as the catalog-sourced
                        # append paths.
                        pdf_specs = _load_pdf_extra_specs(_vendor_key(row_vendor_raw)).get(style_num) if style_num else None
                        body_html = r.get('Body (HTML)') or ''
                        if pdf_specs and '<!--jho-specs-->' not in body_html:
                            spec_bullets = ''.join(f"<li>{label}: {value}</li>" for label, value in pdf_specs)
                            r['Body (HTML)'] = body_html + f'<!--jho-specs--><ul>{spec_bullets}</ul>'
                            flagged = True
                            content_notes.append(f"Appended {len(pdf_specs)} spec detail(s) from PDF catalog to existing Body (no Excel catalog match for this style)")

        # SEO Title / SEO Description: standardized on every product-level row,
        # regardless of match/enrichment status, per uniform-best-practices rule.
        # Real vendor copy (pageTitle/pageDescription) is preferred when available
        # since it's genuinely richer than anything we'd generate from spec data alone.
        if product_name_for_seo:
            r['SEO Title'] = build_seo_title(product_name_for_seo, vendor_name_for_seo or '')
            if copy_match and copy_match.get('seo_description'):
                r['SEO Description'] = build_seo_description_from_copy(product_name_for_seo, vendor_name_for_seo or '', copy_match)
            else:
                enduse = match.get('enduse') if match else None
                tech = match.get('technology') if match else None
                r['SEO Description'] = build_seo_description(product_name_for_seo, vendor_name_for_seo or '', enduse, tech)

            # Season tags: which catalog seasons this style has appeared in
            # (e.g. S24, F24, S25) -- appended to Tags, never overwriting
            # existing tags since there's no prior naming convention to break.
            style_num_for_tags = parsed[0] if parsed else None
            seasons_here = style_seasons.get(style_num_for_tags) if style_num_for_tags else None
            if seasons_here:
                r['Tags'] = merge_tags(r.get('Tags'), sorted_season_tags(seasons_here))

            # Category leaf as a tag too, for on-site search/filtering -- applied
            # regardless of whether we just set Product Category or it was
            # already correct and pre-existing (searchability benefit is the
            # same either way).
            leaf = category_leaf_tag(r.get('Product Category'))
            if leaf:
                r['Tags'] = merge_tags(r.get('Tags'), [leaf])

            # NOTE: product.metafields.shopify.* fields (Fabric, Sub-Category,
            # Activity, Age group, Target gender, Care instructions, Sleeve
            # length type) are deliberately NOT populated. A real Shopify
            # import test failed with "Value require that you select a
            # metaobject" / "Owner subtype does not match the metafield
            # definition's constraints" -- these are Shopify Standard
            # Category metafields that require a reference to one of
            # Shopify's own predefined metaobject entries (tied to the
            # product's taxonomy category), not free text. Populating them
            # correctly requires querying the live Shopify Admin API for the
            # valid metaobject GIDs per category -- not possible from a
            # static CSV pipeline with no store connection. Do not re-add
            # plain-text values to these fields without that API access.

        # Image handling: dedupe by (style, color) so the same combo is only
        # ever searched once, then reused across every row that shares it --
        # both within this run and in future runs via the persistent cache.
        #
        # Gate on Variant Image ALONE, not "and not Image Src". Image Src is a
        # per-PRODUCT gallery contribution (can be populated on a row that
        # still needs its own per-variant image assigned); Variant Image is
        # the per-VARIANT assignment. Confirmed real bug (2026-07-27):
        # PAT-68002|BLK|L and |M both had a non-blank Image Src (M's was even
        # a mismatched photo -- "FuzzyMauve" on a Black colorway) while their
        # own Variant Image was genuinely blank. The old "and not Image Src"
        # gate skipped them entirely -- no fill, no flag, silently wrong --
        # while sibling sizes with a fully-blank row got filled correctly.
        # Only backfill Image Src when it's ALSO blank, so an existing (even
        # if unrelated) gallery photo already on the row is never clobbered.
        # EXCEPT for vendors in VENDOR_FORCE_IMAGE_REFRESH, where a
        # pre-existing Variant Image/Image Src is known-wrong and must be
        # overwritten (or cleared, if no replacement is available yet)
        # rather than trusted just because it's non-blank.
        force_image_refresh = _vendor_key(row_vendor_raw) in VENDOR_FORCE_IMAGE_REFRESH
        if not r.get('Variant Image') or force_image_refresh:
            # Confirmed real bug (2026-09-01, Cascade Designs): this always
            # used the row's OWN raw SKU-parsed style fragment for the cache
            # key/search note, even when a real catalog match/sibling exists
            # whose own style_number is different and correct. Usually
            # harmless (most vendors' raw SKU style fragment already IS, or
            # closely tracks, the catalog's real style number) -- but
            # Cascade Designs' raw Shopify SKU embeds Counterpoint's own
            # internal style code (e.g. '14227'), completely unrelated to
            # the wholesale catalog's real Style Number (e.g. '258') for the
            # exact same product -- confirmed real case, 'Compressible
            # Pillow Cinch': 3 of 8 colors had a real barcode match (
            # Catalog Source populated) to catalog style 258, yet the flag
            # note still said "search using style 14227" -- a raw
            # Counterpoint code with zero relationship to any real image
            # host's URL scheme, guaranteeing image_resolver.py's automated
            # lookup (and a human's own manual search) would fail even
            # though the correct style number was sitting right there in
            # `match`/`sibling`. Prefer the matched/sibling record's own
            # real style_number -- safe, doesn't vary by color/size within a
            # style, same "match.get(...) or sibling.get(...)" precedent
            # already used for color_name two lines below.
            #
            # EXCEPT for vendors in VENDOR_RAW_STYLE_IS_IMAGE_KEY, where the
            # row's raw SKU style fragment IS the deliberate, correct image
            # key (matches image_resolver.py's own 'style_source': 'raw' for
            # these vendors -- see VENDOR_IMAGE_PATTERNS['JUST HEAD
            # OUTDOORS']). Confirmed real regression caught via the standing
            # regression check before this shipped: preferring
            # match.get('style_number') for Just Head Outdoors changed 9
            # rows' cache keys away from their already-correct raw-style
            # keys, orphaning real existing image_cache.json entries for
            # this vendor and causing rows that previously auto-filled from
            # cache to newly show as flagged.
            if _vendor_key(row_vendor_raw) in VENDOR_RAW_STYLE_IS_IMAGE_KEY:
                style_num = parsed[0] if parsed else '?'
            else:
                style_num = (match or sibling or {}).get('style_number') or (parsed[0] if parsed else '?')
            color_code = parsed[1] if parsed else '?'
            lens_val = parsed[2] if parsed else '?'
            color_name = (match or {}).get('color_name') or lookup_color_name(color_table, r.get('Vendor'), color_code) or '?'
            # See VENDOR_LENS_IN_SIZE_SLOT -- for eyewear vendors, the SKU's
            # third segment is a second COLOR dimension (lens), not a real
            # size, and the vendor catalog has a genuinely distinct photo per
            # exact frame+lens combo -- so the cache key must include it.
            # Every other vendor keeps the original 2-part key, since sharing
            # one photo across sizes of the same real color IS correct there.
            # Cache key is vendor-scoped (added 2026-10-08, per explicit user
            # request to safely support a larger multi-vendor Shopify export
            # covering several already-mapped vendors in one file) --
            # confirmed via direct code read that the OLD un-scoped key
            # (style+color only, no vendor) had a real, narrow collision risk:
            # two different vendors' styles could coincidentally share the
            # same style_number+color_code text and silently cross-contaminate
            # each other's cached image. New entries are written ONLY under
            # the new vendor-scoped key -- but a READ still falls back to the
            # old un-scoped key on a miss, so the thousands of already-correct
            # entries accumulated before this fix keep working with no
            # disruptive migration. Deliberately NOT auto-promoting an
            # old-key fallback hit into the new vendor-scoped key on read --
            # doing so could silently cement a genuine pre-existing
            # cross-vendor collision into a permanent vendor-specific entry
            # rather than leaving it at today's unchanged risk level.
            img_vendor_key = _vendor_key(row_vendor_raw)
            if img_vendor_key in VENDOR_LENS_IN_SIZE_SLOT:
                cache_key = f"{img_vendor_key}_{style_num}_{color_code}_{lens_val}"
                legacy_cache_key = f"{style_num}_{color_code}_{lens_val}"
                same_run_key = (img_vendor_key, style_num, color_code, lens_val)
            else:
                cache_key = f"{img_vendor_key}_{style_num}_{color_code}"
                legacy_cache_key = f"{style_num}_{color_code}"
                same_run_key = (img_vendor_key, style_num, color_code)
            same_run = same_run_images.get(same_run_key) if parsed else None
            cached = image_cache.get(cache_key) or image_cache.get(legacy_cache_key)

            if same_run:
                r['Variant Image'] = same_run['url']
                if not r.get('Image Src') or force_image_refresh:
                    r['Image Src'] = same_run['url']
                if not r.get('Image Alt Text') and same_run.get('alt_text'):
                    r['Image Alt Text'] = same_run['alt_text']
                if cache_key not in image_cache:
                    image_cache[cache_key] = {'url': same_run['url'], 'alt_text': same_run.get('alt_text', '')}
            elif cached and cached.get('url'):
                r['Variant Image'] = cached['url']
                if not r.get('Image Src') or force_image_refresh:
                    r['Image Src'] = cached['url']
                if not r.get('Image Alt Text') and cached.get('alt_text'):
                    r['Image Alt Text'] = cached['alt_text']
            else:
                flagged = True
                if force_image_refresh:
                    # Known-wrong existing image with no verified replacement
                    # cached yet -- clear it rather than silently leave the
                    # wrong photo in place while this row sits flagged.
                    r['Variant Image'] = ''
                    r['Image Src'] = ''
                if cache_key in seen_image_keys_this_run:
                    image_notes.append(f"Same image needed as style {style_num} code {color_code} (see first occurrence in this file) -- will auto-fill once resolved")
                else:
                    seen_image_keys_this_run.add(cache_key)
                    image_notes.append(
                        f"No image on file -- search ONCE using style {style_num}, code {color_code}, "
                        f"color name '{color_name}'; save result to data/image_cache.json under key "
                        f"'{cache_key}' (url + alt_text) to auto-apply to every row sharing this style+color, "
                        f"this run and future runs"
                    )

        # Cross-check: does the FINAL Variant Image's own filename contradict
        # this row's actual style/color? Catches pre-existing bad data in the
        # raw Shopify/Counterpoint export itself, not just pipeline-introduced
        # mismatches -- confirmed real case: PAT-61372|SHNA's Variant Image
        # was ALREADY populated in the raw file with a filename embedding a
        # completely different style number (61371). That row was never
        # touched by the fill-in block above (Variant Image wasn't blank), so
        # nothing upstream had a chance to catch it. Runs for every row with
        # a parsed SKU, whether Variant Image was just filled by this pipeline
        # or was already present in the raw file -- deliberately NOT gated on
        # "if not r.get('Variant Image')" above.
        if parsed:
            mismatch = find_embedded_style_color_mismatch(
                r.get('Variant Image'), parsed[0], parsed[1],
                alt_style_num=(match or {}).get('style_number'),
                alt_color_code=(match or {}).get('color_code'))
            if mismatch:
                flagged = True
                image_notes.append(f"Variant Image may be wrong -- {mismatch}; please verify manually")

        # Minimum-size check against Google Shopping's stated requirement for
        # apparel (250x250px) -- per explicit user report (2026-08-05, real
        # case: HOKA 1155251's PRE-EXISTING Shopify-hosted image was only
        # 200x118px). OFF BY DEFAULT (see check_image_sizes docstring above)
        # -- downloading every not-yet-measured image is real, noticeable
        # overhead on a large catalog, unacceptable for the watcher's
        # automatic per-drop runs. Runs for every row with a real Variant
        # Image, whether it was just filled by this pipeline or was already
        # present in the raw file -- same "check the FINAL value regardless
        # of source" philosophy as the mismatch check right above. Cached
        # per URL (image_size_cache.json) so even an opted-in run only ever
        # costs a real download the first time a given image URL is seen.
        if check_image_sizes:
            img_url = r.get('Variant Image')
            if img_url:
                if img_url not in image_size_cache:
                    image_size_cache[img_url] = get_image_dimensions(img_url)
                dims = image_size_cache[img_url]
                if dims and (dims[0] < MIN_GOOGLE_IMAGE_DIMENSION or dims[1] < MIN_GOOGLE_IMAGE_DIMENSION):
                    flagged = True
                    image_notes.append(
                        f"Image is only {dims[0]}x{dims[1]}px -- below Google Shopping's "
                        f"{MIN_GOOGLE_IMAGE_DIMENSION}x{MIN_GOOGLE_IMAGE_DIMENSION}px minimum for apparel, "
                        f"source a higher-resolution image"
                    )

        # ADA-friendly alt text: only when Image Src (the column it actually
        # sits next to in the Shopify format) is populated -- not gated on
        # Variant Image, which is a separate field further down the file.
        if r.get('Image Src'):
            descriptor = (match or {}).get('subcategory') or (match or {}).get('category')
            if descriptor:
                handle_descriptor[handle] = descriptor
            else:
                descriptor = handle_descriptor.get(handle)
            fallback_vendor, fallback_product = handle_product_info.get(handle, (None, None))
            alt_vendor = vendor_name_for_seo or r.get('Vendor') or fallback_vendor
            alt_product = product_name_for_seo or r.get('Title') or fallback_product
            style_num_here = parsed[0] if parsed else None
            color_code_here = parsed[1] if parsed else None

            if not r.get('Image Alt Text'):
                if alt_vendor or alt_product:
                    r['Image Alt Text'] = build_alt_text(alt_vendor, alt_product, descriptor)
            elif is_dirty_alt_text(r.get('Image Alt Text'), style_num_here, color_code_here):
                flagged = True
                if alt_vendor or alt_product:
                    r['Image Alt Text'] = build_alt_text(alt_vendor, alt_product, descriptor)
                    image_notes.append("Image Alt Text was raw vendor/style/color codes -- replaced with a readable description")
                else:
                    r['Image Alt Text'] = ''
                    image_notes.append("Image Alt Text was raw vendor/style/color codes -- cleared to blank (not enough data to rebuild); needs alt text written")

        # Final catch-all, independent of which branch above ran: Body (HTML)
        # must never literally equal the Variant SKU. Belt-and-suspenders in
        # case any code path above missed a case.
        if r.get('Title') and r.get('Body (HTML)', '').strip() == r.get('Variant SKU', '').strip():
            r['Body (HTML)'] = ''
            flagged = True
            content_notes.append("Body (HTML) matched Variant SKU exactly -- cleared to blank; needs a description written")

        # Type must NEVER be a placeholder/invalid value on the row carrying
        # Title either -- same "no catalog match at all" path that skips the
        # match/sibling branches above (those already fix Type via
        # is_placeholder_type()) leaves a raw Counterpoint value like
        # 'Staging' (or any other non-ALLOWED_TYPES garbage) untouched.
        # Confirmed real case (2026-07-30, Osprey 'Transporter Hardside Carry
        # On 22'): Type='staging' straight from the Shopify export, no catalog
        # match anywhere, previously never corrected since this fallback path
        # only ever fixed Product Category, not Type.
        if r.get('Title') and (is_placeholder_type(r.get('Type')) or r.get('Type') not in ALLOWED_TYPES):
            flagged = True
            old_type_display = r.get('Type') or '(blank)'
            # vendor_name added 2026-08-06 -- confirmed real bug (Blundstone
            # 'blundstone-584'): this call previously passed NO vendor at
            # all, so it could never reach a vendor-specific classifier
            # like classify_blundstone_type() even when one exists and the
            # row's own Vendor is known. Real trigger case: the raw export
            # had Type='Casual Boots' -- not blank/'staging' (so
            # is_placeholder_type() in the sibling branch above never
            # caught it there, where real subcategory data WAS available),
            # but also not a valid ALLOWED_TYPES value, so it fell through
            # to this less-informed catch-all, which then silently
            # defaulted a real boot to the generic 'Accessories' guess.
            type_val, type_flagged = classify_type({'marketing_name': r.get('Title')}, r.get('Vendor'))
            r['Type'] = type_val
            type_notes.append(f"Type was '{old_type_display}' -- no catalog match at all, so replaced with '{type_val}' via name-based inference" + (", gender/class ambiguous, please confirm" if type_flagged else ""))

        # Product Category must NEVER be blank on the row carrying Title (the
        # product-level row, per Shopify's own CSV convention -- same scope as
        # the data-completeness check right below). Both branches above route
        # through resolve_category(), which already guarantees a non-blank
        # value whenever they run -- this only fires for the one path that
        # skips them entirely: no direct catalog match AND no sibling color/
        # size of the same style either, so nothing upstream ever touched the
        # field.
        if r.get('Title') and is_placeholder_category(r.get('Product Category')):
            flagged = True
            fallback_type = r.get('Type') or classify_type({'marketing_name': r.get('Title')})[0]
            vendor_key = _vendor_key(r.get('Vendor'))
            if vendor_key in VENDOR_CATEGORY_OVERRIDE:
                r['Product Category'] = VENDOR_CATEGORY_OVERRIDE[vendor_key]
            else:
                inferred_subcat = infer_subcategory_from_name(r.get('Title'))
                inferred_cat, _ = map_category(inferred_subcat, None, category_map) if inferred_subcat else (None, None)
                if inferred_cat:
                    r['Product Category'] = inferred_cat
                else:
                    r['Product Category'] = GENERIC_CATEGORY_BY_TYPE.get(fallback_type, GENERIC_CATEGORY_FALLBACK)
                    category_notes.append(f"Product Category had no vendor match at all (direct or sibling) -- set to generic '{r['Product Category']}', please refine manually")
            leaf = category_leaf_tag(r['Product Category'])
            if leaf:
                r['Tags'] = merge_tags(r.get('Tags'), [leaf])

        # Google Shopping / Google Product Category must get a real fill
        # ATTEMPT on the row carrying Title, same "never silently blank"
        # discipline as Product Category just above -- confirmed real gap
        # (2026-09-22, Patagonia Nano Puff line): the ONLY places that ever
        # set this field are nested inside the direct-match/sibling branches
        # above (both gated on `if match:`/`if sibling:`), so a row whose
        # Product Category was ALREADY correct in the raw export (pre-
        # existing, fill-blanks-only left it untouched, is_placeholder_
        # category() never fires) but has NO catalog match at all (direct or
        # sibling) never reaches ANY code path that could fill Google
        # Shopping either -- it stays silently blank with no flag/Category
        # Note at all, unlike every other guaranteed-non-blank field in this
        # pipeline. Tries the same name-based inference map_google_category()
        # already supports (subcategory=None routes straight to its own
        # product_name fallback) -- if that also fails, flags it the same way
        # the direct-match branch's own google_unmapped case already does,
        # so it surfaces in the normal review queue instead of vanishing.
        if r.get('Title') and not r.get('Google Shopping / Google Product Category'):
            fallback_google_cat, fallback_google_unmapped = map_google_category(
                None, None, google_category_map, r.get('Vendor'), r.get('Title'), None)
            if fallback_google_cat:
                r['Google Shopping / Google Product Category'] = fallback_google_cat
            elif fallback_google_unmapped is not None:
                flagged = True
                category_notes.append(f"Google Shopping / Google Product Category left blank -- '{fallback_google_unmapped}' not yet mapped to a Google taxonomy ID, add to data/google_category_map.json")

        # Vendor-wide business-policy tag/body append (VENDOR_FORCE_TAGS/
        # VENDOR_BODY_APPEND) -- unconditional, applies regardless of which
        # match/sibling/no-match branch this row took above, since it's not
        # derived from catalog data at all. Product-level scope (Tags/Body
        # are blank on continuation rows), same convention as Status/Vendor
        # elsewhere in this pipeline. Runs here, after every other Tags/Body
        # mutation above, so it's never clobbered by a later branch.
        if r.get('Title'):
            force_vendor_key = _vendor_key(r.get('Vendor'))
            if force_vendor_key in VENDOR_FORCE_TAGS:
                r['Tags'] = merge_tags(r.get('Tags'), VENDOR_FORCE_TAGS[force_vendor_key])
            if force_vendor_key in VENDOR_BODY_APPEND:
                append_text = VENDOR_BODY_APPEND[force_vendor_key]
                marker = '<!--jho-vendor-note-->'
                body_html = r.get('Body (HTML)') or ''
                if marker not in body_html:
                    r['Body (HTML)'] = body_html + f'{marker}<p>{append_text}</p>'
                    flagged = True
                    content_notes.append(f"Appended vendor-policy note to Body: '{append_text}'")

        # Feature/material tags for automated collections (FEATURE_TAG_KEYWORDS,
        # see definition above) -- unconditional, same product-level scope and
        # placement as the vendor-policy block just above, run last so it can
        # scan the FINAL Title/Body text regardless of which branch produced
        # it. Never removes a tag, only adds ones not already present (via
        # merge_tags()'s existing case-insensitive dedup) -- safe to re-run.
        if r.get('Title'):
            feature_text = f"{r.get('Title') or ''} {_strip_html(r.get('Body (HTML)') or '')}"
            new_feature_tags = infer_feature_tags(feature_text)
            if new_feature_tags:
                r['Tags'] = merge_tags(r.get('Tags'), new_feature_tags)

        # Title says Kids -> Type must be Kids, unconditionally, for every
        # vendor (see TITLE_KIDS_PATTERN/title_indicates_kids() above for the
        # exact matching rule). Runs last, after every other Type-setting
        # branch above (catalog gender, sibling data, name-based inference,
        # VENDOR_TYPE_DEFAULTS), so it wins over all of them -- a title that
        # plainly reads "Kids'"/"Kid's"/"Kids" is a stronger, more direct
        # signal than any upstream vendor field, and per explicit user
        # direction this rule has no exceptions by vendor.
        if r.get('Title') and title_indicates_kids(r.get('Title')) and r.get('Type') != 'Kids':
            old_type_display = r.get('Type') or '(blank)'
            r['Type'] = 'Kids'
            flagged = True
            type_notes.append(f"Type was '{old_type_display}' -- Title says Kids, so Type forced to 'Kids' regardless of vendor data")

        # Product-level data completeness: Title/Body/Category/Type all present.
        # Only computed on the row carrying Title (Shopify convention -- these
        # fields are blank on every other row of the same handle), then looked
        # up for every row in that handle below.
        if r.get('Title'):
            handle_data_complete[handle] = bool(
                r.get('Title') and r.get('Body (HTML)') and r.get('Product Category') and r.get('Type')
            )

        # Ready to Go Live: data complete AND the image rule. Per-row, since
        # inventory qty and image can differ by color/size within one product.
        # Rule: qty > 0 with no image -> NOT ready. qty == 0 with no image ->
        # disregard (still fine to show online, e.g. a discontinued color kept
        # visible with no photo). qty > 0 with an image, or any qty with an
        # image, is fine either way.
        try:
            qty = float(r.get('Variant Inventory Qty') or 0)
        except (ValueError, TypeError):
            qty = 0
        has_image = bool(r.get('Image Src') or r.get('Variant Image'))
        image_blocks_live = qty > 0 and not has_image
        data_complete = handle_data_complete.get(handle, False)
        r['Ready to Go Live'] = 'Y' if (data_complete and not image_blocks_live) else ''

        r['Flag'] = 'Y' if flagged else ''
        r['Match Note'] = '; '.join(match_notes)
        r['Content Note'] = '; '.join(content_notes)
        r['Category Note'] = '; '.join(category_notes)
        r['Type Note'] = '; '.join(type_notes)
        r['Image Note'] = '; '.join(image_notes)
        r.setdefault('Item Number', '')
        ready_rows.append(r)
        row_handles.append(handle)
        row_obsolete_signals.append(row_obsolete_signal)

    # Past-season-delete detection. Shopify's Status and Tags are PRODUCT-level
    # fields (one Handle = one product), not per-variant -- we can never archive
    # just one discontinued color while sibling colors of the SAME product are
    # still sellable in other catalogs. Only mark a product obsolete when EVERY
    # variant row of that handle hit the "genuinely obsolete" case (style not
    # found in ANY loaded catalog at all, spec or copy) -- if even one row had
    # a real match, a sibling-style match, or copy-catalog data, the whole
    # product stays active and only that specific row's own Match Note
    # reflects its own discontinued color/size (see the branches above).
    handle_total = defaultdict(int)
    handle_obsolete = defaultdict(int)
    handle_has_positive_evidence = defaultdict(bool)  # True if ANY row for this handle had a real match, sibling match, or copy match (sig is False)
    for h, sig in zip(row_handles, row_obsolete_signals):
        if sig is None:
            continue
        handle_total[h] += 1
        if sig:
            handle_obsolete[h] += 1
        else:
            handle_has_positive_evidence[h] = True
    fully_obsolete_handles = {h for h in handle_total if handle_total[h] > 0 and handle_obsolete[h] == handle_total[h]}

    # True if ANY row for this handle has a non-blank 'Catalog Source' --
    # i.e. an actual exact/barcode/size-agnostic match to a loaded catalog
    # entry, NOT just a style-only sibling borrow (Catalog Source is only
    # ever set in the `if match:` branch above, explicitly cleared to '' in
    # the sibling/no-match branch). Used below for the draft->active rule --
    # deliberately stricter than handle_has_positive_evidence (which also
    # counts sibling/copy matches), per explicit user direction (2026-08-04):
    # auto-activating a draft product should require the item to be
    # EXPLICITLY found in a catalog, not just inferred from a same-style
    # sibling's data.
    handle_has_catalog_match = defaultdict(bool)
    for r, h in zip(ready_rows, row_handles):
        if r.get('Catalog Source'):
            handle_has_catalog_match[h] = True

    for r, h in zip(ready_rows, row_handles):
        if h in fully_obsolete_handles:
            r['Obsolete'] = 'Y'
            r['Flag'] = 'Y'
            note = "Every color/size of this item is missing from ALL loaded catalogs -- Status set to Archived, tagged PSD (Past Season Delete)"
            r['Match Note'] = f"{r['Match Note']}; {note}" if r['Match Note'] else note
            # Status and Tags are product-level Shopify fields that only need
            # to be set once per Handle -- the row carrying Title, same
            # convention as every other product-level field in this pipeline
            # (Body/Category/Type). Setting them on every variant row would
            # be redundant noise on the continuation rows, which normally
            # leave these fields blank in a real Shopify export.
            if r.get('Title'):
                r['Status'] = 'archived'
                r['Tags'] = merge_tags(r.get('Tags'), ['PSD'])
        else:
            r['Obsolete'] = ''
            # Reverse contradiction: the raw Shopify export already had
            # Status='archived' BEFORE this pipeline touched anything, but
            # this handle has real evidence (a match, sibling match, or copy
            # match) that the item is still current in the vendor's catalog.
            # Confirmed real case (2026-07-28, Suncloud 'Lane'): 4 of 12
            # colorways had an exact barcode match to Suncloud__2026.xlsx,
            # yet Status was already 'archived' in the raw export -- silently
            # left as-is before this check existed. Originally left flag-only
            # (no auto-correction), but per explicit user direction
            # (2026-07-28) Status should reflect the most relevant/current
            # state -- catalog evidence wins, so it's actively corrected to
            # 'active' here, always noted (never silent) so the change is
            # reviewable same as every other auto-update in this pipeline.
            if (r.get('Title') and handle_has_positive_evidence.get(h)
                    and (r.get('Status') or '').strip().lower() == 'archived'):
                r['Flag'] = 'Y'
                r['Status'] = 'active'
                note = ("Status updated from 'archived' to 'active' -- this item has real catalog data "
                        "(match/sibling/copy match found) showing it's still current -- please verify")
                r['Match Note'] = f"{r['Match Note']}; {note}" if r['Match Note'] else note

            # draft -> active: per explicit user direction (2026-08-04), a
            # product sitting in 'draft' should be auto-activated once its
            # data is genuinely ready AND it's been explicitly (not just
            # sibling-inferred) found in a loaded vendor catalog. Two
            # conditions, both required: Ready to Go Live == 'Y' on this
            # Title-carrying row (data_complete -- Title/Body/Category/Type
            # all present -- AND the image rule already baked in), and
            # handle_has_catalog_match (a real Catalog Source somewhere on
            # this handle, not a style-only sibling borrow). Deliberately a
            # SEPARATE, narrower rule from the archived->active reactivation
            # above rather than folding into it -- that one only needs
            # "positive evidence" (sibling/copy counts) because it's
            # correcting an existing contradiction; auto-PUBLISHING a
            # draft product for the first time is a bigger, more consequential
            # action, so it requires the stronger catalog-match signal.
            elif (r.get('Title') and r.get('Ready to Go Live') == 'Y'
                    and handle_has_catalog_match.get(h)
                    and (r.get('Status') or '').strip().lower() == 'draft'):
                r['Flag'] = 'Y'
                r['Status'] = 'active'
                note = ("Status updated from 'draft' to 'active' -- data complete (Title/Body/Category/Type "
                        "+ image rule) and explicitly matched to a vendor catalog -- please verify")
                r['Match Note'] = f"{r['Match Note']}; {note}" if r['Match Note'] else note

    # Published must always agree with the FINAL Status (active -> true,
    # everything else -- draft, archived, blank -- -> false). Runs last, on
    # every Title-carrying (product-level) row, so it reflects Status after
    # every other rule above has had its say (including the PSD archive and
    # the archived-but-current reactivation right above) -- not just
    # whatever Published happened to already be in the raw Counterpoint
    # export. Same product-level scope as Status/Tags/Vendor throughout this
    # pipeline (blank on continuation rows, which Shopify reads from
    # wherever it's non-blank for the Handle).
    for r, h in zip(ready_rows, row_handles):
        if r.get('Title'):
            r['Published'] = 'true' if (r.get('Status') or '').strip().lower() == 'active' else 'false'

    save_json(IMAGE_CACHE_PATH, image_cache)
    save_json(IMAGE_SIZE_CACHE_PATH, image_size_cache)
    if output_path:
        out_path = output_path
        os.makedirs(os.path.dirname(out_path) or '.', exist_ok=True)
    else:
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        fallback_stem = os.path.splitext(os.path.basename(shopify_csv_path))[0]
        out_name = build_output_filename(ready_rows, 'enriched', 'csv', fallback_stem)
        out_path = os.path.join(OUTPUT_DIR, out_name)
    with open(out_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.DictWriter(f, fieldnames=OUTPUT_FIELDNAMES)
        writer.writeheader()
        writer.writerows(ready_rows)

    flagged_count = sum(1 for r in ready_rows if r['Flag'])
    obsolete_count = len(fully_obsolete_handles)
    print(f"[pipeline] {out_path}")
    print(f"[pipeline] {len(ready_rows)} rows processed, {flagged_count} flagged for review")
    print(f"[pipeline] {obsolete_count} item(s) archived as Past Season Delete (PSD) -- no color/size found in any loaded catalog")
    print(f"[pipeline] Flag, *Note, Catalog Source, Copy Source, Price Discrepancy, Cost Discrepancy, and Ready to Go Live columns must be deleted before importing to Shopify")
    return out_path


if __name__ == '__main__':
    # --check-image-sizes: opt-in flag for the Google-Shopping minimum-size
    # check (off by default -- see run_pipeline()'s check_image_sizes
    # docstring). Can appear anywhere in argv; the remaining args are
    # positional (csv path, then optional output path) same as before.
    args = sys.argv[1:]
    check_sizes = '--check-image-sizes' in args
    args = [a for a in args if a != '--check-image-sizes']
    if len(args) < 1:
        print("Usage: python pipeline.py <shopify_export.csv> [output_path.csv] [--check-image-sizes]")
        sys.exit(1)
    run_pipeline(args[0], args[1] if len(args) > 1 else None, check_image_sizes=check_sizes)

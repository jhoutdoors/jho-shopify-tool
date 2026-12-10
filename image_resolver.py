"""
image_resolver.py -- automated follow-up to pipeline.py for vendors with a
KNOWN, blindly-derivable product image URL pattern (documented in CLAUDE.md,
confirmed via real testing across multiple onboarding sessions).

Reads an already-ENRICHED CSV (pipeline.py's own output), finds every
still-unresolved "No image on file" combo, and for any vendor with a known
pattern in VENDOR_IMAGE_PATTERNS below: constructs the real candidate URL,
verifies it with a live HEAD request (pipeline.check_image_url), and writes
confirmed hits directly into data/image_cache.json -- the exact same cache
pipeline.py itself reads, so a follow-up pipeline.py run picks these up
automatically.

Deliberately scoped to vendors where the URL is 100% derivable from data
already on file -- no browsing, no swatch-clicking, no visual judgment call.
Vendors that need an interactive step (Osprey's NuOrder zoom, Royal Robbins'
first-visit-to-learn-the-slug) or have a known image-quality problem (Vuori's
line-art contamination -- see CLAUDE.md) are deliberately EXCLUDED here and
still need a real Claude Code session with browser access.

Two hard-learned rules from the sessions that built these patterns, both
enforced here:
  - The URL's STYLE segment must be the CATALOG's own style_number field
    (safe to borrow from a sibling color/size of the same style -- doesn't
    vary within a style), never the row's raw SKU-parsed style fragment,
    which can be truncated/prefix-stripped and simply wrong (confirmed real
    case, Smartwool 'SW-0SW956' parses to '0SW956', but the real catalog/
    image style token is 'SW0SW956').
  - The URL's COLOR segment must ALWAYS come from the row's OWN raw parsed
    SKU color code, NEVER borrowed from a sibling's color_code (per-exact-
    variant data -- a sibling's color is a DIFFERENT color, confirmed real
    near-miss caught before it could write 4 wrong-color cache entries).

Output: a separate, distinctly-named report (NOT the enriched CSV) --
{Vendor}_image_autoresolve_{date}.xlsx -- one row per combo actually
attempted, so it's immediately visible which ones were resolved
automatically vs. which still need a real Claude Code session (no known
pattern for that vendor, or the pattern resolved to a confirmed miss).

Run directly:  python image_resolver.py <path-to-enriched-output.csv>
Or let watcher.py call resolve_images() automatically after every pipeline run.
"""
import csv, os, re, sys
from datetime import date
import openpyxl
from openpyxl.styles import PatternFill

import pipeline

BASE = pipeline.BASE
DATA_DIR = pipeline.DATA_DIR
OUTPUT_DIR = pipeline.OUTPUT_DIR
IMAGE_CACHE_PATH = pipeline.IMAGE_CACHE_PATH


# Every entry here is a CONFIRMED, tested pattern -- see CLAUDE.md for the
# real testing that established each one (batch-tested against known real
# style+color combos before being trusted, per this project's own "test
# before rolling out" discipline).
#
#   url_template   -- {style} and {color} placeholders (color omitted for
#                      vendors with no color dimension in the URL, e.g. Danner).
#   style_source   -- 'catalog' (resolve the real style_number via a sibling
#                      match, safe -- style doesn't vary within a style) or
#                      'raw' (use the row's own raw SKU-parsed style fragment
#                      directly -- for vendors whose image host uses the raw
#                      Counterpoint code, not the wholesale catalog's own
#                      style number, e.g. Just Head Outdoors/Sky).
#   needs_color    -- False for vendors with no color dimension in the URL
#                      (Danner/La Crosse -- one style number per colorway).
#   min_bytes      -- optional; passed straight through to
#                      pipeline.check_image_url(). Only needed for a host
#                      that returns a real HTTP 200 + image/* Content-Type
#                      for a MISS too (a small placeholder image rather
#                      than a 404/403) -- e.g. The North Face's Cloudinary
#                      CDN below. Omit entirely for every other vendor;
#                      check_image_url() treats a missing min_bytes as a
#                      complete no-op.
VENDOR_IMAGE_PATTERNS = {
    'OBOZ': {
        # Same Hive PIM bucket family as every other vendor in this file.
        # User-supplied 2026-10-07, verified real (27001/10783 matches the
        # catalog exactly: 'Bridger Peak GTX' in 'Bison Brown') and
        # confirmed 15/15 on a diverse batch before rollout, ALL tested
        # using the catalog's own numeric Color Code directly. Note the
        # bucket's own folder slug is 'ripcurl' (not 'oboz') -- same
        # "the Hive folder slug isn't always the storefront brand name"
        # pattern already seen for Smith Optics (Suncloud/Blenders) and
        # Roark ('arch').
        #
        # 'color_source': 'catalog_name_match' -- confirmed real, required:
        # the first live rollout (no color_source, raw SKU color text used
        # directly) resolved 0 of 27 combos, all false "confirmed miss"
        # results -- the raw SKU's own color segment is a spelled-out name
        # ('PRONGHORN', 'HAZY GRAY'), but the real URL key is the catalog's
        # short NUMERIC Color Code ('10611', '10179'). Same translation
        # need as L.L.Bean/Cascade Designs above.
        'url_template': 'https://us-east-2-production4-hive-20191017205612511800000002.s3.amazonaws.com/import-files/ripcurl/product_images/large-{style}_{color}_P_1.png',
        'style_source': 'catalog',
        'needs_color': True,
        'color_source': 'catalog_name_match',
    },
    'NOCS PROVISIONS': {
        # Same Hive PIM bucket family as Patagonia/Kuhl/Smartwool/Vuori/Rab/
        # Cascade Designs/Roark elsewhere in this file. User-supplied
        # 2026-10-07, verified real (NOC-STD/Cypress2 matches the catalog
        # exactly) and confirmed 8/8 on a diverse batch (including a raw,
        # unencoded space in a color name -- S3 tolerates it, no need to
        # URL-encode) before rollout.
        # 'color_source': 'catalog_name_match' -- added 2026-10-08, first
        # real Shopify export: the URL's {color} segment needs the catalog's
        # own SHORT Color Code ('Cobalt2'), but this vendor's raw SKU color
        # segment is the full spelled-out marketing name ('COBALT BLUE') --
        # same exact bug shape already confirmed for Oboz above. Without
        # this, the raw SKU text would be substituted directly, building a
        # URL that 404s for nearly every real colorway.
        'url_template': 'https://us-east-2-production1-hive-20190501031443711100000002.s3.amazonaws.com/import-files/nocs/product_images/large-{style}_{color}_P_1.png',
        'style_source': 'catalog',
        'needs_color': True,
        'color_source': 'catalog_name_match',
    },
    'ROARK': {
        # Same Hive PIM bucket family as Patagonia/Kuhl/Smartwool/Vuori/Rab/
        # Cascade Designs elsewhere in this file. User-supplied 2026-09-11,
        # verified real (RA276/BLK matches the catalog exactly: "Accomplice
        # Mule 45L Bag" in Black) and confirmed 11/12 on a random diverse
        # batch before rollout. Note the bucket's own folder slug is 'arch'
        # (not 'roark') -- Roark's parent/legal entity name, same "bucket
        # folder slug isn't always the storefront brand name" pattern
        # already seen for Smith Optics (Suncloud/Blenders).
        'url_template': 'https://us-east-2-production3-hive-20190912222531516900000004.s3.amazonaws.com/import-files/arch/product_images/large-{style}_{color}_P_1.png',
        'style_source': 'catalog',
        'needs_color': True,
    },
    'FJALLRAVEN': {
        # Same Hive PIM bucket family as Patagonia/Kuhl/Smartwool/Vuori/Rab/
        # Cascade Designs/Roark/Oboz elsewhere in this file. User-supplied
        # 2026-10-08 (large-F86126_118FR_P_1.png) -- confirmed real and
        # verified 13/13 on a diverse batch (including the user's own
        # example, which isn't in the one catalog file on hand, plus a
        # compound two-tone code '452-118FR') before rollout.
        #
        # The literal 'FR' suffix is baked directly into the template as
        # plain text, NOT read from {color} -- confirmed real: this
        # vendor's own catalog Color Code ALWAYS carries a trailing 'FR'
        # (e.g. '118FR'), but the live Shopify SKU's own color segment
        # never does ('118'). pipeline.py's catalog loader already strips
        # this exact suffix at load time via "strip_color_code_suffix":
        # "FR" in this vendor's mapping config (so MATCHING works -- raw
        # SKU '118' now equals the catalog's own stored, stripped code) --
        # which means, for any row that got a real catalog match at all,
        # the raw SKU color text and the catalog's stored code are
        # IDENTICAL by definition, so no color_source translation is
        # needed here (unlike Oboz/Nocs, where the raw text and catalog
        # code never fully reconcile even after accounting for known
        # quirks) -- just append the literal 'FR' back for the real image
        # host's own naming convention.
        'url_template': 'https://us-east-2-production2-hive-20190725222010852800000002.s3.amazonaws.com/import-files/fjallraven/product_images/large-{style}_{color}FR_P_1.png',
        'style_source': 'catalog',
        'needs_color': True,
    },
    'SMARTWOOL': {
        'url_template': 'https://us-east-2-production2-hive-20190725222010852800000002.s3.amazonaws.com/import-files/smartwoolb2b/product_images/large-{style}_{color}_P_1.png',
        'style_source': 'catalog',
        'needs_color': True,
    },
    'KUHL': {
        'url_template': 'https://us-east-2-production2-hive-20190725222010852800000002.s3.amazonaws.com/import-files/kuhl/product_images/large-{style}_{color}_P_1.png',
        'style_source': 'catalog',
        'needs_color': True,
    },
    'PATAGONIA': {
        'url_template': 'https://us-east-2-production7-hive-20200303194307196200000002.s3.amazonaws.com/import-files/patagonia/product_images/large-{style}_{color}_P.png',
        'style_source': 'catalog',
        'needs_color': True,
    },
    'HOKA': {
        'url_template': 'https://dms.deckers.com/hoka/image/upload/t_slider-grid-tile-wp/v1778171319/{style}-{color}_1.png',
        'style_source': 'catalog',
        'needs_color': True,
    },
    'DANNER': {
        'url_template': 'https://i.lfi.media/detl/image/Danner/{style}',
        'style_source': 'catalog',
        'needs_color': False,
    },
    'PRANA': {
        # Confirmed 2026-09-10, user-supplied pattern, verified against a
        # diverse 15-item batch (14/15 real 200s, 1 genuine confirmed 404
        # -- not a pattern failure). Needed a fix to check_image_url()
        # itself first: Python's default requests User-Agent was getting
        # blocked outright by Cloudflare (see CLAUDE.md), which made every
        # test come back a false 403 "confirmed miss" until that was fixed.
        'url_template': 'https://media.prana.com/i/prana/{style}_{color}_f_om',
        'style_source': 'catalog',
        'needs_color': True,
    },
    'RAB': {
        # Confirmed 2026-09-10, user-supplied pattern, verified against a
        # diverse 15-item batch from the real catalog before trusting it
        # (all 15 real 200s once the mapping's own color_code bug -- see
        # CLAUDE.md -- was fixed to point at the catalog's real short
        # 'Color Code' column instead of the coincidental 'Colour' column).
        'url_template': 'https://eu-central-1-production1-hive-20190701111757607800000001.s3.amazonaws.com/import-files/rab/product_images/large-{style}_{color}_P_1.png',
        'style_source': 'catalog',
        'needs_color': True,
    },
    'L.L.BEAN': {
        # Confirmed 2026-08-28, user-supplied pattern, verified against a
        # diverse 15-item batch from the real catalog before trusting it
        # (all 15 real 200s): fully derivable from the catalog's own Style
        # Number (full, NOT truncated -- despite the user's shorthand
        # "style 4" wording, testing showed the full 6-digit number is what
        # actually resolves, not a 4-digit truncation) + Color Code. The
        # trailing '_41' is a fixed view/angle suffix, confirmed constant
        # across all 15 test items.
        # 'color_source': 'catalog_name_match' -- confirmed real, GENERAL
        # need (not just L.L.Bean, but the first vendor onboarded whose raw
        # Shopify SKU color segment IS the full display color NAME, e.g.
        # 'GRAY HEATHER', not a short internal code): the CDN URL needs the
        # catalog's own opaque numeric Color Code ('1207'), which can't be
        # derived from the raw text directly. Resolved by matching the raw
        # SKU color text (case/whitespace-insensitive) against every
        # catalog colorway's own Color Name for that row's real resolved
        # style, then using THAT colorway's own Color Code -- scoped to the
        # exact style (never borrowed across styles), so this is a safe
        # same-style name->code translation, not a guess. Confirmed real
        # example: raw SKU color 'GRAY HEATHER' under style 525913 exact-
        # matches catalog Color Name 'Gray Heather' -> Color Code '1207'.
        # Second template ('wim' host) added 2026-08-31, user-supplied
        # backup source -- confirmed real via style 524348 color code
        # 58659 ('Faded Rosewood Plaid'), tried AFTER the primary 'llbstage'
        # host since that's still the higher-confidence/first-established
        # source; kept as a fallback for whatever asset gap prompted the
        # user to find this alternate host in the first place.
        'url_template': [
            'https://cdni.llbean.net/is/image/llbstage/{style}_{color}_41',
            'https://cdni.llbean.net/is/image/wim/{style}_{color}_41',
        ],
        'style_source': 'catalog',
        'needs_color': True,
        'color_source': 'catalog_name_match',
    },
    'LACROSSE': {
        'url_template': 'https://i.lfi.media/detl/image/Danner/{style}',
        'style_source': 'catalog',
        'needs_color': False,
    },
    'JUST HEAD OUTDOORS': {
        # Confirmed real exception to the usual rule (see CLAUDE.md): this
        # vendor's own consumer storefront image filenames were built from
        # Counterpoint's own raw codes, NOT the wholesale catalog's style/
        # color fields -- so style is 'raw' here, unlike every other vendor
        # in this registry. TWO real patterns confirmed 2026-08-05, tried in
        # order -- some images are named by the raw numeric code + '_1100x'
        # suffix ('MPTCN3-117_1100x.png'), others by the resolved COLOR
        # NAME with spaces stripped and no suffix at all
        # ('MPTCN3-LegionBlue.png', for 'Legion Blue') -- use `{name}` (not
        # `{color}`) for the latter.
        'url_template': [
            'https://skymanufacturing.store/cdn/shop/files/{style}-{color}_1100x.png',
            'https://skymanufacturing.store/cdn/shop/files/{style}-{name}.png',
        ],
        'style_source': 'raw',
        'needs_color': True,
    },
    'OUTDOOR RESEARCH': {
        # THREE real, confirmed patterns, tried in order -- url_template can
        # be a single string or a LIST of candidate templates, tried in
        # order until one 200s. Added 2026-08-05 after user-supplied
        # testing found a SECOND pattern: '/cdn/shop/files/{style}{color}
        # E1.png' (note the different path segment, 'files' not 'products',
        # AND the literal 'E1' suffix -- confirmed BOTH parts are required
        # together, neither alone works) resolved 62 of 132 previously-
        # unresolved combos at scale (47%), a huge jump from the original
        # '/cdn/shop/products/{style}{color}.png' pattern's 1-of-133 (which
        # only ever matched an OLDER/back-catalog style number). A THIRD
        # variant confirmed the same day (user-supplied): the separator
        # before 'E1' is INCONSISTENT per item -- some use no separator
        # ('...2998E1.png'), others need an underscore ('...2289_E1.png'),
        # confirmed via a direct side-by-side test where only one of the
        # two 200s for a given combo, never both. All three are tried in
        # order (no-separator E1 first since it was already confirmed
        # higher-yield, then underscore-E1, then a FOURTH variant --
        # user-supplied: '/cdn/shop/files/{style}{color}.png', the SAME
        # 'files' path as the E1 variants but with NO suffix at all
        # (confirmed real, distinct from the 'products/' path below which
        # also has no suffix) -- then the original no-suffix 'products/'
        # fallback for older styles.
        'url_template': [
            'https://www.outdoorresearch.com/cdn/shop/files/{style}{color}E1.png',
            'https://www.outdoorresearch.com/cdn/shop/files/{style}{color}_E1.png',
            'https://www.outdoorresearch.com/cdn/shop/files/{style}{color}.png',
            'https://www.outdoorresearch.com/cdn/shop/products/{style}{color}.png',
        ],
        'style_source': 'catalog',
        'needs_color': True,
    },
    'TOPO ATHLETIC': {
        # Confirmed 2026-08-31, user-supplied example
        # 'W087.Clay-Rose_00.jpg': {style} is the catalog's own short style
        # code (e.g. 'W087'), {color} is the catalog's DESCRIPTIVE Color Name
        # slugified (spaces/slashes -> hyphens, e.g. 'Grey / Blue' ->
        # 'Grey-Blue') -- NOT the raw code substituted directly, unlike
        # every other vendor in this registry. 'catalog_descriptive_slug'
        # resolves the real descriptive name first (via the raw SKU color
        # text matching either the catalog's own short code -- confirmed
        # real for several styles, e.g. W087/PURBLU -- or, whitespace-
        # insensitively, the catalog's descriptive name itself -- confirmed
        # real for others, e.g. W090's raw 'GREY/BLUE' vs catalog 'Grey /
        # Blue'), THEN slugifies it. Verified against 4 of 5 real colorways
        # for style W087 (Black/White, Grey/Grey, Purple/Blue, Salt/Natural
        # all real 200s; 'Dusty Blue / Pink' didn't resolve under this exact
        # slug rule -- left as a known, narrow gap rather than guessed at
        # further) plus the user's own worked example.
        'url_template': 'https://www.topoathletic.com/sca-product-images/{style}.{color}_00.jpg',
        'style_source': 'catalog',
        'needs_color': True,
        'color_source': 'catalog_descriptive_slug',
    },
    'THE NORTH FACE': {
        # Cloudinary-backed, NOT a Hive S3 bucket -- a genuinely different
        # host family from every other vendor in this registry. User-
        # supplied 2026-10-16: `https://assets.thenorthface.com/images/
        # t_img/c_fill,ar_4:5,f_auto,h_1140,e_sharpen:60,w_912/dpr_2.0/
        # v1778196053/NF0A831MRF2-HERO/Mens-GORETEX-Mountain-Jacket-TNF-
        # HERO.png` -- confirmed via direct testing (not assumed) which of
        # its 5 path segments actually matter:
        #   - the Cloudinary transformation chain (c_fill,ar_4:5,...) and
        #     the `dpr_2.0` segment are both cosmetic -- dropping either
        #     changes resolution/format but never existence.
        #   - `v1778196053` (the Cloudinary asset version) is cosmetic --
        #     any value, or none at all, still resolves.
        #   - the trailing filename slug (`Mens-GORETEX-...png`) is
        #     IGNORED ENTIRELY by the CDN -- any text works as long as
        #     SOME non-blank filename segment is present (confirmed: a
        #     garbage slug still returns the real photo; omitting the
        #     segment outright breaks it). Using a fixed dummy
        #     (`image.png`) rather than trying to derive the real slug.
        #   - the folder segment is `{style}{color}-HERO` (style+color
        #     concatenated with NO separator, matching the catalog's own
        #     `Style Number`+`Color Code` fields directly, then a literal
        #     `-HERO` view-code suffix) -- THIS is the real, load-bearing
        #     key. Confirmed at least one other real view code exists
        #     (`-ALT1`, a secondary angle) but `-HERO` is the vendor's own
        #     primary/hero shot and resolved 55 of 62 real flagged combos
        #     tested from `output/Bulk Update_split_by_vendor/The North
        #     Face_img-checked.csv` -- by far the best hit rate of any
        #     vendor's first rollout in this registry. The handful of
        #     misses are real, disclosed gaps (a color code containing a
        #     literal `/`, from a raw multi-word color name the Image Note
        #     regex didn't fully capture; and a few O/0 or 1/I look-alike
        #     mismatches between the raw SKU text and the real code,
        #     the same ambiguity already documented for Altra elsewhere in
        #     this file) -- not a pattern failure.
        #
        # 'min_bytes': this CDN does NOT 403/404 on a miss -- it returns a
        # real HTTP 200 with a genuine `image/*` Content-Type, just a tiny
        # (3-8KB) placeholder image instead of the real photo (50KB+ for
        # every real combo tested). check_image_url() gained a `min_bytes`
        # parameter specifically for this (see its docstring) -- set well
        # above the largest confirmed placeholder and well below the
        # smallest confirmed real image.
        'url_template': 'https://assets.thenorthface.com/images/t_img/c_fill,ar_4:5,f_auto,h_1140,e_sharpen:60,w_912/{style}{color}-HERO/image.png',
        'style_source': 'catalog',
        'needs_color': True,
        'min_bytes': 30000,
    },
}

# Cascade Designs' 5 real sub-brands (MSR, Therm-a-Rest, Platypus, SealLine,
# PackTowl) -- one shared entry per sub-brand vendor key, all pointing at the
# SAME Hive S3 bucket (same "Hive" PIM bucket family as Patagonia/Kuhl/Vuori/
# Smartwool elsewhere in this file, `large-{style}_{color}_P_1.png` filename
# convention). User-supplied example confirmed 2026-09-01
# ('large-228_SolarFlare_P_1.png' for style 228/Solar Flare) and verified via
# a 15-item batch spanning all 5 sub-brands before rollout (15/15 real 200s).
# Same 'catalog_name_match' need as L.L.Bean above -- the raw Shopify SKU
# color segment is the full spaced-out display name ('OUTER SPACE'), but the
# URL needs the catalog's own compact Color Code ('OuterSpace'); resolved via
# the same same-style name->code translation.
CASCADE_DESIGNS_IMAGE_PATTERN = {
    'url_template': 'https://us-east-2-production11-hive-20220621213348363500000001.s3.amazonaws.com/import-files/cascadedesigns/product_images/large-{style}_{color}_P_1.png',
    'style_source': 'catalog',
    'needs_color': True,
    'color_source': 'catalog_name_match',
}
for _cd_brand_key in ('MSR', 'THERM-A-REST', 'PLATYPUS', 'SEALLINE', 'PACKTOWL'):
    VENDOR_IMAGE_PATTERNS[_cd_brand_key] = CASCADE_DESIGNS_IMAGE_PATTERN

# Fixed 2026-08-28 (general bug, not L.L.Bean-specific): 'code (\S+)' only
# ever captured a single whitespace-delimited token, silently truncating any
# vendor whose raw SKU color segment contains a space (confirmed real case,
# L.L.Bean: 'code BRIGHT INDIGO' captured only 'BRIGHT'). '(.+?)' captures
# everything up to the next ', color name' regardless of internal spaces.
IMAGE_NOTE_PATTERN = re.compile(r"search ONCE using style (\S+), code (.+?), color name '([^']*)'")


def _load_catalogs_once():
    (catalog_lookup, catalog_source, style_index, copy_lookup, copy_source,
     unmapped_files, style_level_lookup, style_seasons,
     style_name_lookup, style_name_index, barcode_lookup) = pipeline.load_all_vendor_catalogs()
    return style_level_lookup, style_name_lookup, catalog_lookup


def _resolve_style(vendor_key, style_frag, style_level_lookup, style_name_lookup):
    """Real catalog style_number for a style fragment, via the same sibling
    lookups the main pipeline uses -- None if genuinely not found anywhere."""
    match = style_level_lookup.get((vendor_key, style_frag))
    if not match:
        match = style_name_lookup.get((vendor_key, pipeline.normalize_style_name(style_frag)))
    return match.get('style_number') if match else None


def _normalize_color_text(s):
    return re.sub(r'\s+', ' ', (s or '').strip().lower())


def _build_color_name_index(catalog_lookup):
    """(vendor_key, style_number, normalized color name) -> catalog's own
    Color Code -- for vendors whose raw Shopify SKU color segment is a full
    display name (e.g. L.L.Bean's 'GRAY HEATHER') rather than a short code,
    so the real CDN Color Code can't be read off the SKU directly. Scoped to
    the exact style (never borrowed across styles) -- safe same-style
    name->code translation, not a guess."""
    index = {}
    for (vendor_key, style_num, color_code, size_val), rec in catalog_lookup.items():
        name = rec.get('color_name')
        if name:
            index[(vendor_key, style_num, _normalize_color_text(name))] = color_code
    return index


def _build_color_candidates_by_style(catalog_lookup):
    """(vendor_key, style_number) -> [(normalized color name, color_code), ...]
    -- every colorway's own name/code pair for that style, used for the
    unambiguous-prefix fallback in `_translate_color_code()` below (the
    exact-match index above only ever exposes ONE code per exact name, not
    every candidate for a style)."""
    by_style = {}
    for (vendor_key, style_num, color_code, size_val), rec in catalog_lookup.items():
        name = rec.get('color_name')
        if name:
            by_style.setdefault((vendor_key, style_num), []).append(
                (_normalize_color_text(name), color_code))
    return by_style


def _translate_color_code(vendor_key, real_style, raw_color_text, color_name_index, color_candidates_by_style,
                           resolved_color_name=None):
    """Real catalog Color Code for a raw SKU color-name fragment, or None if
    it can't be resolved confidently.

    Tries THREE tiers, most-confident first:
    1. `resolved_color_name` -- the row's own ALREADY-CONFIRMED catalog Color
       Name, when pipeline.py had a real exact/barcode match for this row
       (surfaced as the 3rd field in the "No image on file" Image Note, not
       a placeholder '?'). This is not a guess at all -- it's pipeline.py's
       own disambiguated resolution -- so an exact match against it is tried
       BEFORE anything derived from the raw SKU text. Confirmed real need
       (2026-08-31, L.L.Bean, user-supplied example): raw SKU color
       'MARINER BLUE' is genuinely AMBIGUOUS between two real colorways of
       style 524348 ('Mariner Blue Buffalo' code 58661, 'Mariner Blue Plaid'
       code 1006) -- neither exact nor prefix matching on the raw text alone
       can safely pick one. But this exact row already matched via barcode
       fallback in the main pipeline, which correctly resolved it to
       'Mariner Blue Plaid' -- using that directly resolves it with zero
       ambiguity risk.
    2. Exact (case/whitespace-insensitive) match on the raw SKU text itself.
    3. An UNAMBIGUOUS prefix match (either text is a prefix of the other) --
       ONLY when exactly one distinct color_code among that style's own
       colorways satisfies it (confirmed real need, 'FADED ROSE' -> 'Faded
       Rosewood Plaid') -- same 'only resolve when exactly one candidate
       survives' discipline already used for Suncloud/Blenders eyewear
       abbreviation matching elsewhere in this project, never a guess when
       more than one candidate could plausibly match."""
    if resolved_color_name and resolved_color_name != '?':
        exact = color_name_index.get((vendor_key, real_style, _normalize_color_text(resolved_color_name)))
        if exact:
            return exact
    raw_norm = _normalize_color_text(raw_color_text)
    exact = color_name_index.get((vendor_key, real_style, raw_norm))
    if exact:
        return exact
    candidates = color_candidates_by_style.get((vendor_key, real_style), [])
    prefix_hits = {code for name, code in candidates
                   if name.startswith(raw_norm) or raw_norm.startswith(name)}
    if len(prefix_hits) == 1:
        return next(iter(prefix_hits))
    return None


def _build_style_color_records(catalog_lookup):
    """(vendor_key, style_number) -> [(color_code, color_name), ...] -- every
    colorway's own raw code alongside its descriptive name, for vendors whose
    image host needs the DESCRIPTIVE name turned into a URL slug (Topo
    Athletic) rather than a code substituted directly (L.L.Bean)."""
    by_style = {}
    for (vendor_key, style_num, color_code, size_val), rec in catalog_lookup.items():
        name = rec.get('color_name')
        if name:
            by_style.setdefault((vendor_key, style_num), []).append((color_code, name))
    return by_style


def _tight_normalize(s):
    """Lowercase with ALL whitespace removed (slashes kept as-is) -- needed
    because the same colorway can appear as a catalog code with no
    delimiter ('GRYBLU') alongside a raw Shopify SKU that instead spells out
    an abbreviated slash-joined form ('GREY/BLUE') matching the catalog's
    descriptive name ('Grey / Blue') once whitespace differences are
    ignored. Confirmed real case (2026-08-31, Topo Athletic, style W090):
    'GREY/BLUE' (raw SKU) only reconciles with 'Grey / Blue' (catalog Color
    Name) after both are stripped of internal spacing -- ' / ' vs '/' would
    otherwise never compare equal under the looser _normalize_color_text()."""
    return re.sub(r'\s+', '', (s or '').strip().lower())


def _resolve_descriptive_color_name(vendor_key, real_style, raw_color_text, style_color_records,
                                     resolved_color_name=None):
    """Real catalog Color Name (descriptive, e.g. 'Grey / Blue') for a raw
    SKU color fragment.

    If `resolved_color_name` is given (the row's own ALREADY-CONFIRMED
    catalog Color Name, from a real exact/barcode match pipeline.py already
    made -- see `_translate_color_code()`'s docstring above for the full
    'Mariner Blue' rationale, same principle applies here), it's returned
    directly with no further lookup needed -- it already IS the descriptive
    name, not something to derive.

    Otherwise tries an exact match against the catalog's own Color CODE
    first (confirmed real case, Topo: several styles' raw SKU color segment
    already IS the catalog's own concatenated code, e.g. 'PURBLU'), then
    falls back to a whitespace-insensitive match against the catalog's
    descriptive Color NAME (confirmed real case, Topo style W090: raw
    'GREY/BLUE' vs catalog name 'Grey / Blue' -- different delimiter
    conventions for the literal same colorway). No prefix fallback here
    (unlike _translate_color_code above) -- not yet confirmed necessary for
    this vendor and slugifying an ambiguous partial name into a URL carries
    more risk than substituting a code, so kept conservative."""
    if resolved_color_name and resolved_color_name != '?':
        return resolved_color_name
    records = style_color_records.get((vendor_key, real_style), [])
    raw_tight = _tight_normalize(raw_color_text)
    for code, name in records:
        if (code or '').strip().lower() == (raw_color_text or '').strip().lower():
            return name
    for code, name in records:
        if _tight_normalize(name) == raw_tight:
            return name
    return None


def _slugify_color_name(name):
    """'Grey / Blue' -> 'Grey-Blue' -- confirmed real convention (2026-08-31,
    Topo Athletic, user-supplied example 'W087.Clay-Rose_00.jpg'): the
    catalog's own descriptive Color Name, slash-joined halves replaced with a
    single hyphen, remaining spaces also replaced with hyphens, casing left
    exactly as the catalog already has it (already Title Case)."""
    return re.sub(r'\s*/\s*', '-', name).replace(' ', '-')


IMAGE_CHECKED_MARKER = '_img-checked'


def resolve_images(enriched_csv_path, output_report_path=None):
    """Reads an enriched CSV, resolves every eligible unresolved image combo
    via VENDOR_IMAGE_PATTERNS, updates image_cache.json in place, and writes
    a distinctly-named report. Returns a summary dict.

    Also renames the enriched CSV itself on disk to insert
    IMAGE_CHECKED_MARKER before the extension (e.g.
    'Smartwool_enriched_2026-08-05.csv' ->
    'Smartwool_enriched_2026-08-05_img-checked.csv') -- added 2026-08-05 per
    explicit user request: a plain '{Vendor}_enriched_{date}.csv' produced
    straight from pipeline.py (no resolver run yet) and one that's already
    been through this automated image-resolve pass were otherwise
    byte-identical in NAME (only the file's own contents differed), so
    there was no way to tell them apart without opening the file. The
    marker is added regardless of how many combos were actually resolved
    (0 still means "checked, nothing more to find automatically right
    now" -- a real, useful distinction from "never checked at all"). A
    file that already carries the marker is left as-is (no double-marking
    on a repeat run against the same file)."""
    with open(enriched_csv_path, newline='', encoding='utf-8') as f:
        rows = list(csv.DictReader(f))

    vendor_raw_by_handle = {}
    current_handle = None
    for r in rows:
        if r.get('Handle'):
            current_handle = r['Handle']
        if r.get('Vendor') and current_handle not in vendor_raw_by_handle:
            vendor_raw_by_handle[current_handle] = r['Vendor']

    combos = {}  # cache_key -> (handle, vendor_raw, style_frag, color_code, color_name)
    current_handle = None
    for r in rows:
        if r.get('Handle'):
            current_handle = r['Handle']
        note = r.get('Image Note') or ''
        m = IMAGE_NOTE_PATTERN.search(note)
        if not m:
            continue
        style_frag, color_code, color_name = m.groups()
        # Cache key is vendor-scoped (added 2026-10-08, matching the same fix
        # in pipeline.py's own fill-in block) -- new entries written here
        # must land under the same key pipeline.py will look up on the next
        # run, or they'd be silently orphaned.
        vendor_key_for_combo = pipeline._vendor_key(vendor_raw_by_handle.get(current_handle))
        cache_key = f"{vendor_key_for_combo}_{style_frag}_{color_code}"
        if cache_key not in combos:
            combos[cache_key] = (current_handle, vendor_raw_by_handle.get(current_handle),
                                  style_frag, color_code, color_name)

    style_level_lookup, style_name_lookup, catalog_lookup = _load_catalogs_once()
    color_name_index = _build_color_name_index(catalog_lookup)
    color_candidates_by_style = _build_color_candidates_by_style(catalog_lookup)
    style_color_records = _build_style_color_records(catalog_lookup)
    image_cache = pipeline.load_json(IMAGE_CACHE_PATH, {})

    report_rows = []
    resolved_count = 0
    for cache_key, (handle, vendor_raw, style_frag, color_code, color_name) in combos.items():
        vendor_key = pipeline._vendor_key(vendor_raw)
        pattern = VENDOR_IMAGE_PATTERNS.get(vendor_key)
        if not pattern:
            report_rows.append([handle, vendor_raw, style_frag, color_code, color_name,
                                 'No', 'no known derivable pattern for this vendor', ''])
            continue

        real_style = None
        if pattern['style_source'] == 'catalog':
            real_style = _resolve_style(vendor_key, style_frag, style_level_lookup, style_name_lookup)
        else:
            real_style = style_frag
        if not real_style:
            report_rows.append([handle, vendor_raw, style_frag, color_code, color_name,
                                 'No', 'no catalog data anywhere for this style -- cannot construct URL', ''])
            continue

        url_color_code = color_code
        if pattern.get('color_source') == 'catalog_name_match':
            translated = _translate_color_code(vendor_key, real_style, color_code,
                                                color_name_index, color_candidates_by_style,
                                                resolved_color_name=color_name)
            if not translated:
                report_rows.append([handle, vendor_raw, style_frag, color_code, color_name,
                                     'No', f"raw SKU color text '{color_code}' has no exact catalog "
                                     f"Color Name match under style {real_style} -- cannot translate to "
                                     f"the real Color Code, needs a Claude Code session", ''])
                continue
            url_color_code = translated
        elif pattern.get('color_source') == 'catalog_descriptive_slug':
            descriptive_name = _resolve_descriptive_color_name(vendor_key, real_style, color_code,
                                                                style_color_records,
                                                                resolved_color_name=color_name)
            if not descriptive_name:
                report_rows.append([handle, vendor_raw, style_frag, color_code, color_name,
                                     'No', f"raw SKU color text '{color_code}' matches neither a catalog "
                                     f"Color Code nor Color Name under style {real_style} -- cannot build "
                                     f"the image slug, needs a Claude Code session", ''])
                continue
            url_color_code = _slugify_color_name(descriptive_name)

        # url_template may be a single string or a list of candidate
        # templates -- tried in order, first live 200 wins. Every vendor
        # currently in the registry has exactly one template except
        # Outdoor Research (two real, confirmed patterns -- see the
        # comment on that entry above).
        templates = pattern['url_template']
        if isinstance(templates, str):
            templates = [templates]

        resolved_url = None
        tried_urls = []
        last_ok = None
        # {name} -- the resolved color NAME with spaces/apostrophes
        # stripped (e.g. 'Legion Blue' -> 'LegionBlue') -- available
        # alongside {color} (the raw SKU-parsed code) for any template that
        # needs it (confirmed real case, Just Head Outdoors: some images
        # are named by raw code, others by color name -- see that entry's
        # comment above).
        name_clean = (color_name or '').replace(' ', '').replace("'", '')
        for template in templates:
            if pattern['needs_color']:
                url = template.format(style=real_style, color=url_color_code, name=name_clean)
            else:
                url = template.format(style=real_style)
            tried_urls.append(url)
            ok = pipeline.check_image_url(url, min_bytes=pattern.get('min_bytes'))
            last_ok = ok
            if ok:
                resolved_url = url
                break

        if resolved_url:
            alt_text = f"{vendor_raw or ''} {color_name or ''}".strip()
            image_cache[cache_key] = {'url': resolved_url, 'alt_text': alt_text}
            resolved_count += 1
            report_rows.append([handle, vendor_raw, style_frag, color_code, color_name,
                                 'Yes', f"resolved via {vendor_key} pattern", resolved_url])
        else:
            status = 'confirmed miss (404/403)' if last_ok is False else 'unverifiable (network error)'
            report_rows.append([handle, vendor_raw, style_frag, color_code, color_name,
                                 'No', f"{vendor_key} pattern(s) tried, {status} -- needs a Claude Code session",
                                 '; '.join(tried_urls)])

    pipeline.save_json(IMAGE_CACHE_PATH, image_cache)

    if output_report_path is None:
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        fallback_stem = os.path.splitext(os.path.basename(enriched_csv_path))[0]
        out_name = pipeline.build_output_filename(rows, 'image_autoresolve', 'xlsx', fallback_stem)
        output_report_path = os.path.join(OUTPUT_DIR, out_name)

    # Sorted Resolved=Yes first with real cell fill colors, per this
    # project's own established convention ("export to .xlsx instead and
    # apply real cell fill colors to flagged rows" -- see Output format in
    # CLAUDE.md) -- added 2026-08-05 after the user found an all-'No' run
    # (every remaining combo in that run genuinely needed a Claude session)
    # looked, at a glance, like the report ONLY ever shows failures. The
    # Resolved column has always had real Yes rows when any exist (see the
    # Outdoor Research report, 1 Yes among 132 No) -- this just makes that
    # obvious without reading the column value row by row.
    report_rows.sort(key=lambda row: row[5] != 'Yes')
    GREEN_FILL = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    RED_FILL = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Image Auto-Resolve'
    ws.append(['Handle', 'Vendor', 'Style (raw)', 'Color Code (raw)', 'Color Name',
               'Resolved', 'Method / Notes', 'Image URL'])
    for row in report_rows:
        ws.append(row)
        fill = GREEN_FILL if row[5] == 'Yes' else RED_FILL
        for cell in ws[ws.max_row]:
            cell.fill = fill
    wb.save(output_report_path)

    stem, ext = os.path.splitext(enriched_csv_path)
    if stem.endswith(IMAGE_CHECKED_MARKER):
        final_enriched_path = enriched_csv_path
    else:
        final_enriched_path = f"{stem}{IMAGE_CHECKED_MARKER}{ext}"
        os.replace(enriched_csv_path, final_enriched_path)

    summary = {
        'total_combos': len(combos),
        'resolved': resolved_count,
        'needs_claude_session': len(combos) - resolved_count,
        'report_path': output_report_path,
        'enriched_path': final_enriched_path,
    }
    return summary


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("Usage: python image_resolver.py <path-to-enriched-output.csv>")
        sys.exit(1)
    summary = resolve_images(sys.argv[1])
    print(f"[image_resolver] {summary['enriched_path']} (renamed to mark it as image-checked)")
    print(f"[image_resolver] {summary['report_path']}")
    print(f"[image_resolver] {summary['resolved']} of {summary['total_combos']} combo(s) resolved automatically "
          f"-- {summary['needs_claude_session']} still need a Claude Code session")

"""
price_update_report.py -- Buyer-facing report of items where the vendor
catalog's retail price differs from what's currently in Shopify.

Unlike the main pipeline's per-row Price Discrepancy column (which only
compares against whichever single catalog matched that SKU), this checks
EVERY catalog ever loaded for that exact style/color/size, across all
seasons, and picks the highest price among catalogs that are actually in
effect right now.

Preseason catalogs (flagged "preseason": true in vendor_field_mappings.json,
e.g. next year's early buy sheet) are deliberately excluded from that
comparison: a higher preseason price hasn't gone into effect yet and isn't
something the buyer needs to update today. Only catalogs marked in-effect
are considered when determining "the correct current price."

Run:  python price_update_report.py <shopify_export.csv> [output.xlsx]
"""
import csv, sys, os, glob
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pipeline import (BASE, VENDOR_CATALOG_DIR, load_field_mappings,
                       parse_variant_sku, normalize_size, normalize_style_name, proper_case, _is_blank_row,
                       _vendor_key, _resolve_vendor, combine_size_altsize,
                       load_all_vendor_catalogs, get_product_name, ensure_gender_prefix,
                       build_output_filename, _clean_upc, normalize_existing_title, _normalize_barcode,
                       _resolve_darn_tough_brand, _get_row_barcode, _clean_price)

OUTPUT_DIR = os.path.join(BASE, 'output')


def load_price_history():
    """Every (vendor, style, color, size) -> list of (filename, retail_price, is_preseason)
    across ALL loaded spec catalogs -- unlike pipeline.py's catalog_lookup,
    which only keeps the last-loaded (winning) entry per key. Vendor-scoped
    for the same reason as pipeline.py: two different vendors can coincidentally
    share a style number, and without the vendor in the key one would silently
    shadow the other.

    Also returns a second index, style_history: (vendor, style) -> list of the
    same (filename, retail_price, is_preseason) tuples, ignoring color/size.
    Confirmed real case (2026-07-28, Danner): the live Shopify SKU's color
    segment is a literal copy of the style number, not a real color code
    (e.g. 'DANNER-61288|61288|M|10') -- the exact (vendor, style, color, size)
    key can never match the catalog's real color codes for this vendor, so
    every row would silently show "no price difference" when really it's "no
    match to compare at all". style_history lets the caller fall back to a
    style-only comparison for vendors with this quirk, without weakening the
    exact-match behavior other vendors rely on.

    Also returns style_name_history: (vendor, normalized style_name) -> the
    same tuples, for vendors whose Shopify SKU embeds the vendor's STYLE
    NAME rather than a numeric style number (confirmed 2026-07-28, Suncloud/
    Blenders Eyewear -- see pipeline.py's name-keyed-matching section in
    CLAUDE.md). For these vendors even style_history's number-keyed fallback
    can never hit, since nothing in the SKU is ever the catalog's real style
    number -- this is the price-report mirror of pipeline.py's
    style_name_lookup."""
    mappings = load_field_mappings()
    spec_map_config = mappings.get('spec_catalogs', {})
    history = {}
    style_history = {}
    style_name_history = {}
    barcode_history = {}

    for path in sorted(glob.glob(os.path.join(VENDOR_CATALOG_DIR, '*.xlsx'))):
        fname = os.path.basename(path)
        field_map = spec_map_config.get(fname)
        if not field_map or not field_map.get('retail_price'):
            continue  # unmapped or no price data -- skip for this report
        is_preseason = bool(field_map.get('preseason')) or bool(field_map.get('exclude_from_pricing'))
        wb = openpyxl.load_workbook(path, read_only=True)

        # Mirrors pipeline.py's load_all_vendor_catalogs(): some workbooks
        # bury the real header a few rows down ("header_row") and/or split
        # the same data shape across multiple named sheets ("sheet", a
        # single name or a list) -- confirmed real bug (2026-08-03): this
        # report predates both features and always read wb.active with row 1
        # as the header, so every Osprey StyleMaster/Non-Promo/Early-Bird
        # file (all of which need one or both) silently contributed ZERO
        # price history, making "0 items with a price difference" for Osprey
        # a false negative (nothing to compare against), not a real "prices
        # agree" result -- same false-negative shape already known for
        # Danner/Suncloud/Blenders, just from a different root cause.
        sheet_config = field_map.get('sheet')
        sheet_names_to_load = sheet_config if isinstance(sheet_config, list) else [sheet_config]
        header_row_offset = field_map.get('header_row', 0)

        for sheet_name in sheet_names_to_load:
            ws = wb[sheet_name] if sheet_name else wb.active
            rows = ws.iter_rows(values_only=True)
            for _ in range(header_row_offset):
                next(rows)
            header = next(rows)
            for row in rows:
                if _is_blank_row(row):
                    continue
                d = dict(zip(header, row))
                style_col = field_map.get('style')
                if not style_col or d.get(style_col) is None:
                    continue
                style_num = str(d.get(style_col))
                color_code = str(d.get(field_map['color_code'])) if field_map.get('color_code') else ''
                # Mirrors pipeline.py's _load_spec_file: some vendors' catalog color
                # codes carry a suffix that never appears in the live Shopify SKU
                # (e.g. Royal Robbins' catalog stores '015RR' where the SKU has
                # just '015'). Without this, every priced row for that vendor
                # builds a key that can never match a real Shopify SKU, and this
                # report silently finds nothing for that vendor at all.
                strip_suffix = field_map.get('strip_color_code_suffix')
                if strip_suffix and color_code.endswith(strip_suffix):
                    color_code = color_code[:-len(strip_suffix)]
                raw_size = d.get(field_map['size']) if field_map.get('size') else ''
                raw_alt_size = d.get(field_map['alt_size']) if field_map.get('alt_size') else None
                size_val = normalize_size(combine_size_altsize(raw_size, raw_alt_size))
                price = d.get(field_map['retail_price'])
                if price is None:
                    continue
                # Confirmed real case (2026-08-03, Osprey F26 Stylemaster):
                # 918 cells are an unevaluated Excel formula string (external
                # link VLOOKUP openpyxl can't resolve with read_only=True),
                # not a real number -- e.g. "=VLOOKUP(Table1[[#This
                # Row],[TRIM]],'[1]2026 - FALL - Seasonal Line Lis'!...)".
                # Must be filtered before it ever reaches history/
                # style_history: downstream max(candidates, key=lambda x:
                # float(x[1])) has no try/except around it and would crash
                # the whole report the first time a style's only in-effect
                # price candidate is one of these.
                #
                # Real, confirmed crash (2026-10-08, a 34,894-row multi-
                # vendor bulk export): this function never actually called
                # _clean_price() despite a price cell routinely being a
                # text-formatted value like '$95.00' (same shape as Matador/
                # Tiny Tents' own wholesale/MSRP columns) -- the old code
                # only ever filtered the unevaluated-formula case, so a
                # dollar-sign-prefixed text price flowed straight into
                # history/style_history/etc. as a raw string, and the
                # downstream max(..., key=lambda x: float(x[1])) call (which
                # has no try/except around it, unlike every other float()
                # call in this file) crashed the whole report the moment
                # that candidate was ever the one being compared. Using the
                # SAME _clean_price() helper pipeline.py's own spec-catalog
                # loading already relies on for this exact shape closes the
                # gap generally, not just for whichever vendor happened to
                # trigger it.
                price = _clean_price(price)
                if price is None:
                    continue
                vendor = _resolve_vendor(field_map, header, d)
                vendor_key = _vendor_key(vendor)
                key = (vendor_key, style_num, color_code, size_val)
                history.setdefault(key, []).append((fname, price, is_preseason))
                style_history.setdefault((vendor_key, style_num), []).append((fname, price, is_preseason))
                style_name_col = field_map.get('style_name')
                style_name_val = d.get(style_name_col) if style_name_col else None
                if style_name_val:
                    name_key = (vendor_key, normalize_style_name(style_name_val))
                    style_name_history.setdefault(name_key, []).append((fname, price, is_preseason))
                # Barcode fallback history -- mirrors pipeline.py's own
                # barcode_lookup fallback in the main matching loop, which
                # this report never had at all. Confirmed real false
                # negative (2026-08-04, Just Head Outdoors/Lightspeed SKY):
                # the live Shopify SKU's style/color segments are
                # Counterpoint's own internal codes ('JHO-MLDSS|200|...'),
                # completely unrelated to the SKY catalog's own style/color
                # fields ('5MRSBL-103'/'Castor Gray') -- neither the exact
                # key nor any of the style-only/style-name fallbacks above
                # can EVER hit for this vendor, so "0 items with a price
                # difference" was guaranteed regardless of any other fix,
                # the same false-negative shape as HOKA/Osprey/Danner above
                # just from a different root cause (no correlation at all
                # between SKU and catalog codes, not a formatting mismatch).
                upc_col = field_map.get('upc')
                upc_val = _clean_upc(d.get(upc_col)) if upc_col and d.get(upc_col) else None
                if upc_val:
                    barcode_history.setdefault((vendor_key, _normalize_barcode(upc_val)), []).append((fname, price, is_preseason))

    return history, style_history, style_name_history, barcode_history


# Vendors whose Shopify SKU embeds the style number in the color segment
# instead of a real color code (confirmed for Danner 2026-07-28 -- see
# load_price_history()) -- exact (vendor, style, color, size) matching can
# never work for these, so fall back to a style-only comparison instead.
# Osprey added 2026-08-03: confirmed real 0-exact-hit false negative (same
# failure SHAPE as Danner, different root cause) -- Osprey's live Shopify SKU
# routinely carries a truncated/differently-abbreviated color segment vs. the
# catalog's own color_code text (see pipeline.py CLAUDE.md "follow-up #7"),
# so the exact 4-tuple key almost never hits even though the style itself is
# correct. Safe to fall back to style-only for Osprey specifically because
# price/cost genuinely don't vary by color/size within an Osprey style (same
# assumption pipeline.py's sibling-fallback already relies on everywhere).
STYLE_ONLY_PRICE_MATCH_VENDORS = {'DANNER', 'OSPREY', 'BIRKENSTOCK', 'DARN TOUGH', 'WIDE OPEN'}
# Birkenstock added 2026-09-04: confirmed real 0-result false negative,
# same failure shape as HOKA above -- this vendor's raw Shopify SKU color
# segment is ALL CAPS ('EGGSHELL') while the catalog's own color text is
# Title Case ('Eggshell'), so the exact (and size-agnostic) key can never
# hit even though pipeline.py's own matching (after its 2026-09-04 fix)
# finds real style+color matches. Safe for the same reason as Danner/
# Osprey: price/cost don't vary by color/size within a Birkenstock style
# (each real colorway is already its own distinct style/article number).
# Darn Tough added proactively the same day (2026-09-04) -- the DTC-
# sourced catalog's Color option text case wasn't independently confirmed
# to match J&H's raw SKU casing, and given the vendor's own real catalog
# match rate was already very low for the first real export (dominated by
# a "Wide Open" line absent from the general consumer DTC site), a
# style-only fallback costs nothing and protects against the same shape
# of false negative if it exists.

# Vendors whose Shopify SKU embeds the vendor's STYLE NAME rather than a
# numeric style number (confirmed 2026-07-28, Suncloud/Blenders Eyewear) --
# fall back to the name-keyed history instead of the numeric one.
STYLE_NAME_PRICE_MATCH_VENDORS = {'SUNCLOUD', 'BLENDERS EYEWEAR'}


def build_report(shopify_csv_path, output_path=None):
    history, style_history, style_name_history, barcode_history = load_price_history()

    # The style number in the SKU is the source of truth for what a product
    # actually is -- confirmed real case: a Shopify/Counterpoint row's Title
    # can be stale or copy-pasted from an unrelated product (e.g. 'M Desert
    # Pucker Dry S/S' on a row whose style number is actually Y12600156, 'M
    # Salathe Sun Shirt S/S' in the vendor catalog). Buyers reading this
    # report need the real item name, not whatever text happened to be in
    # Shopify, so prefer the catalog's own style-level name over the raw
    # Title whenever the style is known.
    (catalog_lookup, _catalog_source, _style_index, _copy_lookup, _copy_source,
     _unmapped_files, style_level_lookup, _style_seasons,
     style_name_lookup, _style_name_index, _barcode_lookup) = load_all_vendor_catalogs()

    with open(shopify_csv_path, newline='', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        rows = list(reader)

    current_title = None
    current_vendor = None
    findings = []

    for r in rows:
        if r.get('Title'):
            current_title = r['Title']
        if r.get('Vendor'):
            current_vendor = r['Vendor']  # raw value -- normalized via _vendor_key at lookup time
        sku = r.get('Variant SKU', '')
        variant_price = r.get('Variant Price')
        if not sku or not variant_price:
            continue
        # Same Darn Tough -> Wide Open correction as pipeline.py's main
        # loop (2026-09-04) -- this report has its own separate matching
        # pass, so it needs the same fix independently or it would keep
        # looking up Wide Open rows under the wrong (Darn Tough) vendor
        # catalog and never find a real price.
        row_vendor = _resolve_darn_tough_brand(current_vendor, sku) or current_vendor
        parsed = parse_variant_sku(sku, row_vendor)
        if not parsed:
            continue
        style_num, color_code, size = parsed

        vendor_key = _vendor_key(row_vendor)
        catalog_name = current_title
        sibling = style_level_lookup.get((vendor_key, style_num))
        if not sibling and vendor_key in STYLE_NAME_PRICE_MATCH_VENDORS:
            sibling = style_name_lookup.get((vendor_key, normalize_style_name(style_num)))
        if sibling:
            sib_name, _confident = get_product_name(sibling)
            if sib_name:
                catalog_name = ensure_gender_prefix(sib_name, sibling.get('gender'))

        key = (vendor_key, style_num, color_code, normalize_size(size))
        candidates = history.get(key)
        if not candidates:
            # Size-agnostic fallback: mirrors pipeline.py's main matching
            # loop (added 2026-08-03) -- some vendors' catalog has no real
            # per-size breakdown at all (confirmed: HOKA, 'Size Run' is a
            # descriptive range not a per-row size, so every catalog price
            # entry's size key component is '' by construction). A real
            # Shopify SKU always carries an actual size, so the exact key
            # above can never hit for these vendors even though style+color
            # line up perfectly. Confirmed real case: this report showed "0
            # items with a price difference" for HOKA even though pipeline.py
            # itself was already finding 1,235 real style+color matches via
            # this exact fallback -- a false negative, not a real "prices
            # agree" result. Safe for every other vendor too, same reasoning
            # as pipeline.py's version: history can only have a real size=''
            # entry for a vendor whose catalog genuinely has no size data.
            candidates = history.get((vendor_key, style_num, color_code, ''))
        if not candidates and vendor_key in STYLE_ONLY_PRICE_MATCH_VENDORS:
            candidates = style_history.get((vendor_key, style_num))
        if not candidates and vendor_key in STYLE_NAME_PRICE_MATCH_VENDORS:
            candidates = style_name_history.get((vendor_key, normalize_style_name(style_num)))
        if not candidates:
            # Barcode fallback -- last resort, for vendors where the SKU's
            # style/color codes have NO relationship at all to the catalog's
            # own fields (confirmed: Just Head Outdoors/Lightspeed SKY, see
            # load_price_history() above). Unlike the style-based fallbacks,
            # this isn't gated to a fixed vendor set -- safe to try
            # unconditionally, since barcode_history only ever has a real
            # entry when that vendor's catalog mapping actually sets "upc".
            barcode = _get_row_barcode(r)
            if barcode:
                candidates = barcode_history.get((vendor_key, _normalize_barcode(barcode)))
        if not candidates:
            continue

        in_effect = [(fn, p) for fn, p, preseason in candidates if not preseason]
        if not in_effect:
            continue  # only preseason data exists -- nothing in effect to compare against

        best_file, best_price = max(in_effect, key=lambda x: float(x[1]))
        try:
            best_price_val = round(float(best_price), 2)
            existing_val = round(float(variant_price), 2)
        except (ValueError, TypeError):
            continue

        if abs(best_price_val - existing_val) > 0.01:
            style_code = sku.split('|')[0]  # e.g. "PAT-57035", dropping |COLOR|SIZE
            # Same gender-prefix/abbreviation cleanup pipeline.py's main
            # loop applies to every Title -- this report builds catalog_name
            # from either the sibling lookup (already normalized above) or
            # the raw Shopify Title (NOT normalized until now), so a vendor
            # whose sibling lookup can't resolve (e.g. Just Head Outdoors --
            # style_level_lookup is keyed by pipeline.py's own catalog style
            # field, not Counterpoint's SKU code) fell through to a raw,
            # un-gendered title like 'W Waffle Quarter Zip' in this
            # buyer-facing report.
            display_name = normalize_existing_title(catalog_name) if catalog_name else catalog_name
            findings.append({
                'item_name': display_name or '(unknown)',
                'sku': style_code,
                'existing_price': existing_val,
                'catalog_price': best_price_val,
                'catalog_source': best_file,
            })

    # Collapse to one row per style -- color/size variants of the same style
    # aren't relevant here, just the style-level price discrepancy.
    seen_styles = set()
    deduped = []
    for f in findings:
        if f['sku'] not in seen_styles:
            seen_styles.add(f['sku'])
            deduped.append(f)
    findings = deduped

    if output_path is None:
        fallback_stem = os.path.splitext(os.path.basename(shopify_csv_path))[0]
        out_name = build_output_filename(rows, 'price_report', 'xlsx', fallback_stem)
        output_path = os.path.join(OUTPUT_DIR, out_name)

    return write_xlsx(findings, output_path)


def write_xlsx(findings, output_path=None):
    if output_path is None:
        output_path = os.path.join(OUTPUT_DIR, 'price_update_report.xlsx')
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Price Updates'

    headers = ['Item Name', 'SKU', 'Existing Price', 'Catalog Price', 'Catalog Source (highest in-effect price)']
    header_font = Font(name='Arial', bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.freeze_panes = 'A2'

    for i, f in enumerate(findings, start=2):
        ws.cell(row=i, column=1, value=f['item_name']).font = Font(name='Arial')
        ws.cell(row=i, column=2, value=f['sku']).font = Font(name='Arial')
        c3 = ws.cell(row=i, column=3, value=f['existing_price'])
        c3.font = Font(name='Arial')
        c3.number_format = '$#,##0.00'
        c4 = ws.cell(row=i, column=4, value=f['catalog_price'])
        c4.font = Font(name='Arial')
        c4.number_format = '$#,##0.00'
        ws.cell(row=i, column=5, value=f['catalog_source']).font = Font(name='Arial')

    widths = [38, 24, 14, 14, 34]
    for col, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = w

    note_row = len(findings) + 3
    note = ws.cell(row=note_row, column=1,
                    value=f"{len(findings)} item(s) with a price difference. "
                          f"Preseason catalogs excluded -- Catalog Price reflects the highest price "
                          f"among catalogs currently in effect, not future/preseason pricing.")
    note.font = Font(name='Arial', italic=True, size=9, color='666666')

    wb.save(output_path)
    return output_path, len(findings)


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("Usage: python price_update_report.py <shopify_export.csv> [output.xlsx]")
        sys.exit(1)
    out_path = sys.argv[2] if len(sys.argv) > 2 else None
    path, count = build_report(sys.argv[1], out_path)
    print(f"[price_update_report] {path}")
    print(f"[price_update_report] {count} item(s) with a price difference")

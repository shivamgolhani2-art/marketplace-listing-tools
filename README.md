# marketplace-listing-tools

Small, offline Python tools for Indian marketplace sellers who manage catalogs in bulk spreadsheets.
They work only on files you download from your own seller account; nothing is sent anywhere.

## Flipkart (kurta, kurta set, kids kurta set)

### `flipkart/fk_seo_enrich.py`: enrich a bulk-edit catalog file for search

```bash
python -I flipkart/fk_seo_enrich.py path/to/catalog.xls out/
```

- Fills or extends only content fields: **Description** (a one-sentence summary on top plus a
  "Where can I wear it?" line), **Search Keywords** (up to 20, English and Hinglish, from colour,
  fabric, style and occasion), **Key Features** (5–8 factual points), and blank
  **Pattern/Print Type, Fabric Purity, Model Name, Fit, Style Type**, using only values the template allows.
- Never changes identity fields: FSN, SKU, brand, size, colour, style code, group ID, images or price.
- Keeps the original file name (Flipkart rejects renamed files) and writes `<name>_CHANGES.csv`
  with every before/after value so you can review before uploading.

### `flipkart/build_action_sheets.py`: one workbook of catalog fixes

Run from a folder that has `raw/E_*.xls` (catalog files) and `raw/flipkart_kurta_listing_status.csv`
(columns: sku, listing_id, fsn, vertical, brand, demand_tag, visibility, size_chart, mrp, selling_price, stock).
It writes `FLIPKART_KURTA_ACTIONS.xlsx` with:

1. **Missing sizes**: styles with S–XXL gaps, suggested chest measurements and new SKU IDs
2. **Size chart missing**: styles without a size chart, with the measurements found in the listing
3. **Hidden / derank / zero stock** listings and what to do about each
4. **MRP over 5× price**: listings likely to trip MRP-inflation checks

## Setup

```bash
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
```

## Notes for Flipkart bulk edits

- A catalog file holds at most 500 rows, and an account can bulk-edit roughly 500 listings a day
  across all verticals; extra rows fail QC.
- Data rows start at row 5 (rows 1–4 are header, type, example and help). Multi-values use `::`.

## License

MIT

<div align="center">

# Supplier Catalog Cleaner

### Turn messy supplier spreadsheets into one clean, review-ready catalog.

Built with Python for e-commerce stores, distributors, and agencies that receive product data in inconsistent CSV and Excel files.

</div>

---

## The Problem

Suppliers send catalogs with different column names, languages, currencies, units, duplicate products, missing prices, and inconsistent brands or categories. Cleaning them manually is slow and error-prone.

## What This Tool Does

- Reads multiple **CSV** catalogs with no dependencies
- Reads **XLSX** catalogs when `openpyxl` is installed
- Understands common column names in **English, French, and Arabic**
- Standardizes brands, categories, units, and currencies
- Parses localized prices such as `4 850,00 DA`, `€12.99`, and `1,234.56 USD`
- Merges duplicates by **EAN**, **SKU**, or brand + product name
- Keeps the highest reported stock for merged products
- Flags missing or invalid fields for human review
- Produces a clean catalog, issues list, summary, report, and Excel workbook

## Example

Input files:

```text
examples/supplier_a_messy.csv
examples/supplier_b_messy.csv
```

Run:

```bash
python3 catalog_cleaner.py \
  examples/supplier_a_messy.csv \
  examples/supplier_b_messy.csv \
  --output-dir examples/output
```

Outputs:

```text
examples/output/catalog_clean.csv
examples/output/catalog_clean.xlsx
examples/output/issues.csv
examples/output/summary.json
examples/output/report.md
```

## Before and After

| Before | After |
|---|---|
| `TEFAL`, `téfal`, `Tefal` | `Tefal` |
| `Cuisine`, `مطبخ`, `Kitchen` | `Kitchen` |
| `pièce`, `pcs`, `قطعة` | `piece` |
| `4 850,00 DA` | `4850 DZD` |
| Duplicate SKU rows from two suppliers | One merged product with source tracking |
| Missing price or brand | Flagged in `issues.csv` and marked for review |

## Output Fields

```text
sku, ean, product_name, brand, category, unit, pack_quantity,
price, currency, stock, image_url, supplier, source_rows,
confidence, needs_review
```

## Installation

CSV support uses only the Python standard library.

For Excel input/output:

```bash
pip install -r requirements.txt
```

## Tests

```bash
python3 -m unittest discover -s tests -v
```

## Roadmap

- Supplier-specific mapping profiles
- Product image validation
- Category and brand dictionaries per industry
- Shopify and WooCommerce export formats
- Web upload interface
- API for batch catalog processing

## Use Case

This project is designed as a practical portfolio and service prototype: start with a paid cleanup for one catalog, learn the supplier formats, then turn repeated mappings into reusable profiles.

## License

MIT

# Supplier Catalog Cleanup Report

- Input files: **2**
- Input rows: **11**
- Clean products: **8**
- Duplicate rows merged: **3**
- Issues found: **6**
- Products needing review: **2**

## Products by category

- Kitchen: 4
- Small Appliances: 2
- Cleaning: 1
- Storage: 1

## What was standardized

- Column names in English, French, and Arabic
- Brand, category, unit, and currency values
- Localized prices such as `1 250,50 DA` and `€12.99`
- Duplicate products by EAN, SKU, or brand + product name
- Missing or invalid fields flagged for human review

## Next step

Review rows marked `needs_review = yes`, fix the source data, and rerun the cleaner.

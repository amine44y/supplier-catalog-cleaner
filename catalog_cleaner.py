#!/usr/bin/env python3
"""Clean and merge messy supplier catalogs into one review-ready catalog.

The tool accepts CSV files out of the box and XLSX files when openpyxl is
installed. It normalizes common English, French, and Arabic column names,
standardizes brands/categories/units, parses localized prices, merges
duplicates, and writes a clean catalog plus an issues report.
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Iterable


OUTPUT_FIELDS = [
    "sku",
    "ean",
    "product_name",
    "brand",
    "category",
    "unit",
    "pack_quantity",
    "price",
    "currency",
    "stock",
    "image_url",
    "supplier",
    "source_rows",
    "confidence",
    "needs_review",
]

HEADER_ALIASES = {
    "sku": {"sku", "reference", "ref", "code", "code article", "référence", "المرجع", "رمز المنتج"},
    "ean": {"ean", "barcode", "code barre", "code-barres", "الباركود"},
    "product_name": {
        "product", "product name", "name", "title", "designation", "désignation",
        "nom du produit", "produit", "اسم المنتج", "المنتج",
    },
    "brand": {"brand", "marque", "العلامة", "العلامة التجارية"},
    "category": {"category", "categorie", "catégorie", "famille", "الفئة", "التصنيف"},
    "unit": {"unit", "unite", "unité", "الوحدة"},
    "pack_quantity": {"pack", "pack quantity", "quantity per pack", "qte pack", "quantité pack", "عدد القطع"},
    "price": {"price", "prix", "prix ht", "prix ttc", "السعر"},
    "currency": {"currency", "devise", "العملة"},
    "stock": {"stock", "quantity", "qty", "quantite", "quantité", "المخزون", "الكمية"},
    "image_url": {"image", "image url", "photo", "url image", "رابط الصورة", "الصورة"},
    "supplier": {"supplier", "fournisseur", "المورد"},
}

BRAND_ALIASES = {
    "tefal": "Tefal",
    "téfal": "Tefal",
    "moulinex": "Moulinex",
    "bosch": "Bosch",
    "philips": "Philips",
    "samsung": "Samsung",
    "lg": "LG",
    "generic": "Generic",
    "generique": "Generic",
    "générique": "Generic",
}

CATEGORY_ALIASES = {
    "kitchen": "Kitchen",
    "cuisine": "Kitchen",
    "مطبخ": "Kitchen",
    "storage": "Storage",
    "rangement": "Storage",
    "تخزين": "Storage",
    "cleaning": "Cleaning",
    "nettoyage": "Cleaning",
    "تنظيف": "Cleaning",
    "small appliances": "Small Appliances",
    "petit electromenager": "Small Appliances",
    "petit électroménager": "Small Appliances",
    "أجهزة صغيرة": "Small Appliances",
}

UNIT_ALIASES = {
    "pc": "piece",
    "pcs": "piece",
    "piece": "piece",
    "pieces": "piece",
    "pièce": "piece",
    "pièces": "piece",
    "unite": "piece",
    "unité": "piece",
    "قطعة": "piece",
    "pack": "pack",
    "paquet": "pack",
    "lot": "pack",
    "علبة": "pack",
    "kg": "kg",
    "g": "g",
    "l": "l",
    "ml": "ml",
}

CURRENCY_ALIASES = {
    "dzd": "DZD",
    "da": "DZD",
    "dinar": "DZD",
    "dinars": "DZD",
    "دج": "DZD",
    "eur": "EUR",
    "€": "EUR",
    "usd": "USD",
    "$": "USD",
}


@dataclass
class Issue:
    source_file: str
    source_row: int
    sku: str
    field: str
    issue: str
    value: str


@dataclass
class Product:
    sku: str = ""
    ean: str = ""
    product_name: str = ""
    brand: str = ""
    category: str = ""
    unit: str = ""
    pack_quantity: str = ""
    price: str = ""
    currency: str = ""
    stock: str = ""
    image_url: str = ""
    supplier: str = ""
    source_rows: list[str] = field(default_factory=list)
    confidence: int = 100
    needs_review: str = "no"

    def key(self) -> str:
        if self.ean:
            return f"ean:{self.ean}"
        if self.sku:
            return f"sku:{normalize_key(self.sku)}"
        return f"name:{normalize_key(self.brand)}:{normalize_key(self.product_name)}"


def strip_accents(value: str) -> str:
    return "".join(
        char for char in unicodedata.normalize("NFKD", value)
        if not unicodedata.combining(char)
    )


def normalize_key(value: object) -> str:
    text = strip_accents(str(value or "")).lower().strip()
    return re.sub(r"[^a-z0-9\u0600-\u06ff]+", " ", text).strip()


def clean_text(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def title_case(value: str) -> str:
    if not value:
        return ""
    if value.isupper() and len(value) > 3:
        return value.title()
    return value[:1].upper() + value[1:]


def canonical_header(header: str) -> str | None:
    normalized = normalize_key(header)
    for field_name, aliases in HEADER_ALIASES.items():
        if normalized in {normalize_key(alias) for alias in aliases}:
            return field_name
    return None


def parse_price(value: object) -> tuple[str, str]:
    """Return (decimal price as string, detected currency)."""
    raw = clean_text(value)
    if not raw:
        return "", ""

    detected_currency = ""
    lowered = raw.lower()
    for alias, currency in CURRENCY_ALIASES.items():
        if alias in lowered:
            detected_currency = currency
            break

    numeric = re.sub(r"[^0-9,.\-]", "", raw).replace(" ", "")
    if not numeric or numeric in {"-", ".", ","}:
        return "", detected_currency

    # Support 1.234,56 and 1,234.56 as well as 1234,56.
    if "," in numeric and "." in numeric:
        if numeric.rfind(",") > numeric.rfind("."):
            numeric = numeric.replace(".", "").replace(",", ".")
        else:
            numeric = numeric.replace(",", "")
    elif "," in numeric:
        parts = numeric.split(",")
        if len(parts[-1]) == 3 and len(parts) > 1:
            numeric = numeric.replace(",", "")
        else:
            numeric = numeric.replace(",", ".")

    try:
        amount = Decimal(numeric)
    except InvalidOperation:
        return "", detected_currency
    if amount < 0:
        return "", detected_currency
    return format(amount.normalize(), "f"), detected_currency


def parse_integer(value: object) -> str:
    raw = clean_text(value).lower()
    if not raw:
        return ""
    if raw in {"in stock", "en stock", "disponible", "متوفر"}:
        return "1"
    if raw in {"out of stock", "rupture", "indisponible", "غير متوفر"}:
        return "0"
    match = re.search(r"-?\d+", raw.replace(" ", ""))
    if not match:
        return ""
    number = int(match.group())
    return str(max(number, 0))


def normalize_row(raw: dict[str, object], source_file: str, source_row: int) -> tuple[Product, list[Issue]]:
    mapped: dict[str, str] = {}
    for header, value in raw.items():
        field_name = canonical_header(str(header))
        if field_name and clean_text(value):
            mapped[field_name] = clean_text(value)

    issues: list[Issue] = []
    sku = clean_text(mapped.get("sku", "")).upper().replace(" ", "-")
    ean = re.sub(r"\D", "", mapped.get("ean", ""))
    product_name = title_case(clean_text(mapped.get("product_name", "")))
    brand_raw = clean_text(mapped.get("brand", ""))
    brand = BRAND_ALIASES.get(normalize_key(brand_raw), title_case(brand_raw))
    category_raw = clean_text(mapped.get("category", ""))
    category = CATEGORY_ALIASES.get(normalize_key(category_raw), title_case(category_raw))
    unit_raw = clean_text(mapped.get("unit", ""))
    unit = UNIT_ALIASES.get(normalize_key(unit_raw), normalize_key(unit_raw))
    price, detected_currency = parse_price(mapped.get("price", ""))
    currency_raw = clean_text(mapped.get("currency", ""))
    currency = CURRENCY_ALIASES.get(normalize_key(currency_raw), currency_raw.upper()) or detected_currency
    stock = parse_integer(mapped.get("stock", ""))
    pack_quantity = parse_integer(mapped.get("pack_quantity", "")) or "1"
    image_url = clean_text(mapped.get("image_url", ""))
    supplier = title_case(clean_text(mapped.get("supplier", ""))) or Path(source_file).stem

    product = Product(
        sku=sku,
        ean=ean,
        product_name=product_name,
        brand=brand,
        category=category,
        unit=unit,
        pack_quantity=pack_quantity,
        price=price,
        currency=currency,
        stock=stock,
        image_url=image_url,
        supplier=supplier,
        source_rows=[f"{Path(source_file).name}:{source_row}"],
    )

    required = {
        "sku": sku,
        "product_name": product_name,
        "brand": brand,
        "category": category,
        "price": price,
        "currency": currency,
        "stock": stock,
    }
    for field_name, value in required.items():
        if not value:
            issues.append(Issue(source_file, source_row, sku, field_name, "missing_or_invalid", mapped.get(field_name, "")))

    if ean and len(ean) not in {8, 12, 13, 14}:
        issues.append(Issue(source_file, source_row, sku, "ean", "unexpected_length", ean))
    if image_url and not image_url.startswith(("http://", "https://")):
        issues.append(Issue(source_file, source_row, sku, "image_url", "invalid_url", image_url))
    if mapped.get("price") and not price:
        issues.append(Issue(source_file, source_row, sku, "price", "unparseable_price", mapped["price"]))

    return product, issues


def read_csv(path: Path) -> list[dict[str, object]]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        sample = handle.read(4096)
        handle.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel
        return [dict(row) for row in csv.DictReader(handle, dialect=dialect)]


def read_xlsx(path: Path) -> list[dict[str, object]]:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("XLSX support requires openpyxl: pip install openpyxl") from exc

    workbook = load_workbook(path, read_only=True, data_only=True)
    sheet = workbook.active
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [clean_text(value) for value in rows[0]]
    return [
        {headers[index]: value for index, value in enumerate(row) if index < len(headers)}
        for row in rows[1:]
        if any(clean_text(value) for value in row)
    ]


def read_catalog(path: Path) -> list[dict[str, object]]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return read_csv(path)
    if suffix in {".xlsx", ".xlsm"}:
        return read_xlsx(path)
    raise ValueError(f"Unsupported file type: {path.name}. Use CSV or XLSX.")


def merge_products(products: Iterable[Product]) -> tuple[list[Product], int]:
    merged: dict[str, Product] = {}
    duplicates = 0

    for product in products:
        key = product.key()
        if key not in merged:
            merged[key] = product
            continue

        duplicates += 1
        existing = merged[key]
        existing.source_rows.extend(product.source_rows)
        for field_name in OUTPUT_FIELDS:
            if field_name in {"source_rows", "confidence", "needs_review"}:
                continue
            current = getattr(existing, field_name)
            incoming = getattr(product, field_name)
            if not current and incoming:
                setattr(existing, field_name, incoming)
            elif field_name == "stock" and incoming:
                existing.stock = str(max(int(existing.stock or 0), int(incoming or 0)))
            elif field_name == "supplier" and incoming and incoming not in existing.supplier:
                existing.supplier = f"{existing.supplier}; {incoming}"

    result = sorted(merged.values(), key=lambda item: (item.category, item.brand, item.product_name, item.sku))
    return result, duplicates


def score_products(products: list[Product], issues: list[Issue]) -> None:
    issue_counts = Counter(issue.sku for issue in issues if issue.sku)
    for product in products:
        missing = sum(
            not getattr(product, field_name)
            for field_name in ["sku", "product_name", "brand", "category", "price", "currency", "stock"]
        )
        product.confidence = max(0, 100 - missing * 12 - issue_counts[product.sku] * 4)
        product.needs_review = "yes" if missing or product.confidence < 85 else "no"


def product_row(product: Product) -> dict[str, object]:
    row = asdict(product)
    row["source_rows"] = "; ".join(product.source_rows)
    return {field_name: row[field_name] for field_name in OUTPUT_FIELDS}


def write_csv(path: Path, rows: list[dict[str, object]], fields: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)


def write_xlsx(path: Path, products: list[Product], issues: list[Issue], summary: dict[str, object]) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        return

    workbook = Workbook()
    sheets = {
        "Clean Catalog": [product_row(product) for product in products],
        "Issues": [asdict(issue) for issue in issues],
        "Summary": [{"metric": key, "value": value} for key, value in summary.items()],
    }
    first = True
    for title, rows in sheets.items():
        sheet = workbook.active if first else workbook.create_sheet()
        first = False
        sheet.title = title
        fields = list(rows[0].keys()) if rows else ["message"]
        sheet.append(fields)
        for row in rows:
            sheet.append([row.get(field_name, "") for field_name in fields])
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E79")
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for index, field_name in enumerate(fields, start=1):
            width = min(max(len(field_name) + 2, 14), 38)
            sheet.column_dimensions[get_column_letter(index)].width = width
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def build_report(summary: dict[str, object], products: list[Product], issues: list[Issue]) -> str:
    categories = Counter(product.category or "Unknown" for product in products)
    review_count = sum(product.needs_review == "yes" for product in products)
    lines = [
        "# Supplier Catalog Cleanup Report",
        "",
        f"- Input files: **{summary['input_files']}**",
        f"- Input rows: **{summary['input_rows']}**",
        f"- Clean products: **{summary['clean_products']}**",
        f"- Duplicate rows merged: **{summary['duplicates_merged']}**",
        f"- Issues found: **{summary['issues']}**",
        f"- Products needing review: **{review_count}**",
        "",
        "## Products by category",
        "",
    ]
    lines.extend(f"- {category}: {count}" for category, count in categories.most_common())
    lines.extend([
        "",
        "## What was standardized",
        "",
        "- Column names in English, French, and Arabic",
        "- Brand, category, unit, and currency values",
        "- Localized prices such as `1 250,50 DA` and `€12.99`",
        "- Duplicate products by EAN, SKU, or brand + product name",
        "- Missing or invalid fields flagged for human review",
        "",
        "## Next step",
        "",
        "Review rows marked `needs_review = yes`, fix the source data, and rerun the cleaner.",
        "",
    ])
    return "\n".join(lines)


def clean_catalogs(input_paths: list[Path], output_dir: Path) -> dict[str, object]:
    all_products: list[Product] = []
    all_issues: list[Issue] = []
    input_rows = 0

    for path in input_paths:
        rows = read_catalog(path)
        input_rows += len(rows)
        for index, row in enumerate(rows, start=2):
            product, issues = normalize_row(row, str(path), index)
            if product.sku or product.ean or product.product_name:
                all_products.append(product)
                all_issues.extend(issues)

    products, duplicates = merge_products(all_products)
    score_products(products, all_issues)

    summary: dict[str, object] = {
        "input_files": len(input_paths),
        "input_rows": input_rows,
        "clean_products": len(products),
        "duplicates_merged": duplicates,
        "issues": len(all_issues),
        "needs_review": sum(product.needs_review == "yes" for product in products),
    }

    output_dir.mkdir(parents=True, exist_ok=True)
    write_csv(output_dir / "catalog_clean.csv", [product_row(product) for product in products], OUTPUT_FIELDS)
    write_csv(
        output_dir / "issues.csv",
        [asdict(issue) for issue in all_issues],
        ["source_file", "source_row", "sku", "field", "issue", "value"],
    )
    (output_dir / "summary.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")
    (output_dir / "report.md").write_text(build_report(summary, products, all_issues), encoding="utf-8")
    write_xlsx(output_dir / "catalog_clean.xlsx", products, all_issues, summary)
    return summary


def main() -> int:
    parser = argparse.ArgumentParser(description="Clean and merge supplier catalogs.")
    parser.add_argument("inputs", nargs="+", type=Path, help="CSV or XLSX supplier catalogs")
    parser.add_argument("--output-dir", type=Path, default=Path("output"), help="Output directory")
    args = parser.parse_args()

    summary = clean_catalogs(args.inputs, args.output_dir)
    print(json.dumps(summary, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

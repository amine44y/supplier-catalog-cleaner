import tempfile
import unittest
from pathlib import Path

from catalog_cleaner import clean_catalogs, normalize_row, parse_price


class CatalogCleanerTests(unittest.TestCase):
    def test_parse_localized_prices(self):
        self.assertEqual(parse_price("1 250,50 DA"), ("1250.5", "DZD"))
        self.assertEqual(parse_price("€12.99"), ("12.99", "EUR"))
        self.assertEqual(parse_price("1,234.56 USD"), ("1234.56", "USD"))
        self.assertEqual(parse_price("à confirmer"), ("", ""))

    def test_normalizes_french_and_arabic_headers(self):
        product, issues = normalize_row(
            {
                "Référence": " tf-001 ",
                "Nom du produit": "poêle 28cm",
                "Marque": "TEFAL",
                "Catégorie": "Cuisine",
                "Unité": "pièce",
                "Prix": "4 850,00 DA",
                "Stock": "en stock",
            },
            "supplier.csv",
            2,
        )
        self.assertEqual(product.sku, "TF-001")
        self.assertEqual(product.brand, "Tefal")
        self.assertEqual(product.category, "Kitchen")
        self.assertEqual(product.unit, "piece")
        self.assertEqual(product.price, "4850")
        self.assertEqual(product.currency, "DZD")
        self.assertEqual(product.stock, "1")
        self.assertEqual(issues, [])

    def test_merges_duplicates_and_writes_outputs(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            first = root / "a.csv"
            second = root / "b.csv"
            first.write_text(
                "SKU,Product,Brand,Category,Price,Currency,Stock\n"
                "A-1,Storage Box,Generic,Storage,950,DZD,10\n",
                encoding="utf-8",
            )
            second.write_text(
                "Reference,Product Name,Brand,Category,Price,Currency,Stock\n"
                "A-1,Storage Box,Generic,Rangement,975,DZD,25\n",
                encoding="utf-8",
            )
            summary = clean_catalogs([first, second], root / "output")
            self.assertEqual(summary["input_rows"], 2)
            self.assertEqual(summary["clean_products"], 1)
            self.assertEqual(summary["duplicates_merged"], 1)
            self.assertTrue((root / "output" / "catalog_clean.csv").exists())
            self.assertTrue((root / "output" / "issues.csv").exists())
            self.assertTrue((root / "output" / "report.md").exists())


if __name__ == "__main__":
    unittest.main()

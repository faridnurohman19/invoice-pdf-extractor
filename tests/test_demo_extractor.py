import importlib.util
from pathlib import Path

import pytest


ROOT = Path(__file__).resolve().parents[1]
MODULE_PATH = ROOT / "extractor-pdf-demo" / "extract_demo_invoice.py"
DEMO_DIR = ROOT / "extractor-pdf-demo" / "demo_invoices"

spec = importlib.util.spec_from_file_location("extract_demo_invoice", MODULE_PATH)
demo_extractor = importlib.util.module_from_spec(spec)
spec.loader.exec_module(demo_extractor)


@pytest.mark.parametrize("filename", ["invoice_1.pdf", "invoice_2.pdf", "invoice_3.pdf"])
def test_demo_invoice_extraction(filename):
    rows = demo_extractor.extract_rows_from_pdf(DEMO_DIR / filename)
    assert len(rows) == 10
    for row in rows:
        assert list(row.keys()) == [
            "order_ref",
            "qty",
            "isbn",
            "title",
            "price",
            "discount",
            "amount",
        ]
        assert isinstance(row["isbn"], str)
        assert len(row["isbn"]) == 13
        assert row["isbn"].isdigit()
        assert row["qty"] > 0
        assert row["amount"] > 0

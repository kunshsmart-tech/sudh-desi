"""End-to-end tests:  python -m unittest -v test_update_products.py"""
import contextlib
import io
import shutil
import subprocess
import tempfile
import unittest
import warnings
from pathlib import Path

import openpyxl

import update_products as up

warnings.filterwarnings("ignore")

CAT_HEADERS = ["product_id", "parent_product_name", "child_product_name", "item_code", "price", "mrp_price",
               "stock", "quantity", "unit", "type", "Category", "Sub-category", "Brand", "Status"]
FARMER_HEADERS = ["Product name", "Product Category", "Ordered Quantity", "Delivered Qnty", "Unit",
                  "Cost Price", "Pack Size", "Count of Pack", "Sale Price", "MRP"]


def cat(parent, child, code, price, mrp, stock, qty, unit, category="Veggies & Fruits", sub="Vegetables"):
    return ["id" + code, parent, child, code, price, mrp, stock, qty, unit, "child_product", category, sub, "B", "Enabled"]


CATALOGUE = [
    cat("Yellow Capsicum - Natural", "ढाई सौ ग्राम", "A1", 69, 70, 0, 250, "gm", sub="Salads"),
    cat("Yellow Capsicum - Natural", "450-550 gm", "A2", 125, 130, 2, 500, "gm", sub="Salads"),
    cat("Red Capsicum - Natural", "ढाई सौ", "A3", 65, 65, 0, 250, "gm", sub="Salads"),
    cat("Mint (Pudina) - Natural", "-", "A4", 20, 20, 5, 1, "Bundle", sub="Leafy Vegetables"),
    cat("Baby Spinach (Tue-Fri)", "", "A5", 48, 50, 100, 1, "Bundle", sub="Leafy Vegetables"),
    cat("Palak / Spinach - Natural", "-", "A6", 29, 30, 990, 1, "Bundle", sub="Leafy Vegetables"),
    cat("Kanji Traditional Drink (Beetroot) - Natural", "ढाई सौ", "A7", 99, 130, 5, 250, "ml",
        category="Ready to Eat", sub="Drinks"),
    cat("Moringa Powder - Natural", "सौ ग्राम", "A8", 50, 50, 10, 100, "gm", category="Groceries", sub="Flours"),
    cat("Moringa Powder - Natural.", "सौ ग्राम", "A9", 55, 55, 10, 100, "gm", category="Groceries", sub="Flours"),
    cat("Rose Apple/Panneer - Natural", "आधा किलो", "A10", 145, 150, 0, 500, "gm", sub="Fruits"),
    cat("Rose Apple/Panneer - Natural", "एक किलो", "A11", 279, 300, 10, 1, "kg", sub="Fruits"),
    cat("Water Apple - Natural", "Red", "A12", 45, 50, 1, 500, "gm", sub="Fruits"),
    cat("Papaya", "950 - 1050 gm", "A13", 55, 55, 3, 1, "Piece", sub="Fruits"),
    cat("Bottle Gourd/Lauki/ (Long)", "Approx 500 - 600 gm", "A14", 39, 40, 0, 1, "Piece"),
]


def frow(name, cat_="Vegetables", ordered=1, delivered=1, unit="Piece", cost=10, pack=1, count="auto", sale=50, mrp=55):
    if count == "auto":
        count = (delivered / pack) if (delivered not in (None, "") and pack not in (None, "", 0)
                                       and not isinstance(delivered, str) and not isinstance(pack, str)) else None
    return [name, cat_, ordered, delivered, unit, cost, pack, count, sale, mrp]


def execute(farmer_rows, catalogue=CATALOGUE, mappings="", extra=(), ext=".xlsx", farmer_ext=".xlsx"):
    tmp = Path(tempfile.mkdtemp())
    p, f = tmp / f"cat{ext}", tmp / f"farmer{farmer_ext}"
    wb = openpyxl.Workbook()
    wb.active.append(CAT_HEADERS)
    for r in catalogue:
        wb.active.append(r)
    wb.save(p)
    wb = openpyxl.Workbook()
    wb.active.append(FARMER_HEADERS)
    for r in farmer_rows:
        wb.active.append(r)
    wb.save(f)
    mp = tmp / "maps.csv"
    mp.write_text(mappings)
    args = up.build_parser().parse_args([str(p), str(f), "--out-dir", str(tmp / "out"), "--mappings", str(mp), *extra])
    with contextlib.redirect_stdout(io.StringIO()):
        up.run(args)
    out_path = tmp / "out" / "cat_Updated.xlsx"
    result = {}
    if out_path.exists():            # (absent on --dry-run)
        out = openpyxl.load_workbook(out_path).active
        result = {r[3].value: (r[4].value, r[5].value, r[6].value) for r in out.iter_rows(min_row=2)}
    rep = openpyxl.load_workbook(tmp / "out" / "Update_Report.xlsx")
    sheets = {ws.title: [[c for c in r] for r in ws.iter_rows(min_row=2, values_only=True)] for ws in rep}
    return result, sheets, (p, tmp / "out" / "cat_Updated.xlsx")


def status_of(sheets, name):
    for sheet in ("Updated", "Review Needed", "Unmatched"):
        if any(r[1] == name for r in sheets[sheet]):
            return sheet
    return None


class MatchingTests(unittest.TestCase):
    def test_word_order_and_typos(self):
        res, sh, _ = execute([frow("Capsicum Yellow", unit="kg", pack=0.25, delivered=2, sale=60, mrp=60),
                              frow("Yelow Capsicam", unit="kg", pack=0.25, delivered=1, sale=60, mrp=60)])
        self.assertEqual(status_of(sh, "Capsicum Yellow"), "Updated")      # word order
        self.assertEqual(status_of(sh, "Yelow Capsicam"), "Updated")       # spelling
        self.assertEqual(res["A1"], (60, 60, 0 + 8 + 4))      # two deliveries to the same row are added

    def test_pack_size_picks_variant(self):
        res, sh, _ = execute([frow("Yellow Capsicum", unit="kg", pack=0.5, delivered=1, sale=120, mrp=125)])
        self.assertEqual(res["A2"], (120, 125, 4))
        self.assertEqual(res["A1"], (69, 70, 0))

    def test_hindi_and_local_names(self):
        res, sh, _ = execute([frow("पुदीना", unit="Bundle", delivered=4, sale=25, mrp=25),
                              frow("Shimla Mirch Yellow", unit="kg", pack=0.25, delivered=0.5, sale=50, mrp=50),
                              frow("Lauki", unit="Piece", delivered=2, sale=41, mrp=42)])
        self.assertEqual(res["A4"], (25, 25, 9))
        self.assertEqual(res["A1"], (50, 50, 2))
        self.assertEqual(res["A14"][2], 2)

    def test_exact_name_beats_near_names(self):
        res, sh, _ = execute([frow("Palak", unit="Bundle", delivered=10, sale=31, mrp=32)])
        self.assertEqual(res["A6"], (31, 32, 1000))
        self.assertEqual(res["A5"], (48, 50, 100))

    def test_unrelated_product_is_not_forced_into_a_match(self):
        _, sh, _ = execute([frow("Beetroot Ooty", unit="kg", pack=0.5, delivered=1.5),
                            frow("Cauliflower, 1 pc"), frow("Lettuce Green", cat_="Salads")])
        for n in ("Beetroot Ooty", "Cauliflower, 1 pc", "Lettuce Green"):
            self.assertEqual(status_of(sh, n), "Unmatched", n)

    def test_unavailable_pack_size_goes_to_review(self):
        res, sh, _ = execute([frow("Rose Apple", cat_="Fruits", unit="kg", pack=0.25, delivered=2, sale=45, mrp=50)])
        self.assertEqual(status_of(sh, "Rose Apple"), "Review Needed")
        self.assertEqual(res["A10"], (145, 150, 0))
        self.assertEqual(res["A11"], (279, 300, 10))

    def test_ambiguous_name_goes_to_review(self):
        res, sh, _ = execute([frow("Apple", cat_="Fruits", unit="kg", pack=0.5)])
        self.assertEqual(status_of(sh, "Apple"), "Review Needed")
        self.assertEqual(res["A12"], (45, 50, 1))

    def test_duplicate_listings_go_to_review(self):
        _, sh, _ = execute([frow("Moringa Powder", unit="gm", pack=100, delivered=100, cat_="Groceries")])
        self.assertEqual(status_of(sh, "Moringa Powder"), "Review Needed")

    def test_manual_mapping_overrides_and_is_reusable(self):
        res, sh, _ = execute([frow("Rose Apple", cat_="Fruits", unit="kg", pack=1, delivered=2, sale=250, mrp=300)],
                             mappings="farmer_product_name,item_code\nrose apple,A11\n")
        self.assertEqual(status_of(sh, "Rose Apple"), "Updated")
        self.assertEqual(res["A11"], (250, 300, 12))

    def test_papaya_unit_mismatch_resolved_via_weight_range(self):
        res, _, _ = execute([frow("Papaya", cat_="Fruits", unit="kg", pack=1, delivered=5, sale=60, mrp=60)])
        self.assertEqual(res["A13"], (60, 60, 8))


class ValueTests(unittest.TestCase):
    def test_missing_values_never_overwrite_with_blank(self):
        res, sh, _ = execute([frow("Papaya", cat_="Fruits", unit="kg", delivered=2, sale=None, mrp=None)])
        self.assertEqual(res["A13"], (55, 55, 5))
        res, sh, _ = execute([frow("Papaya", cat_="Fruits", unit="kg", delivered=None, count=None, sale=60, mrp=62)])
        self.assertEqual(res["A13"], (60, 62, 3))
        self.assertEqual(status_of(sh, "Papaya"), "Updated")

    def test_row_with_nothing_usable_is_flagged(self):
        _, sh, _ = execute([frow("Papaya", cat_="Fruits", unit="kg", delivered=None, count=None, sale=None, mrp=None)])
        self.assertEqual(status_of(sh, "Papaya"), "Review Needed")

    def test_messy_numbers_are_parsed(self):
        res, _, _ = execute([frow("Papaya", cat_="Fruits", unit="kg", delivered="2", count="2", sale="₹58", mrp="1,000")])
        self.assertEqual(res["A13"], (58, 1000, 5))
        self.assertEqual(up.parse_number("55/-")[0], 55.0)
        self.assertEqual(up.parse_number("N/A"), (None, None))
        self.assertIsNotNone(up.parse_number("abc")[1])

    def test_sale_price_above_mrp_is_flagged_not_applied(self):
        res, sh, _ = execute([frow("Papaya", cat_="Fruits", unit="kg", sale=80, mrp=60)])
        self.assertEqual(res["A13"], (55, 55, 3))
        self.assertEqual(status_of(sh, "Papaya"), "Review Needed")

    def test_new_price_above_existing_mrp_when_mrp_missing(self):
        res, sh, _ = execute([frow("Papaya", cat_="Fruits", unit="kg", sale=80, mrp=None)])
        self.assertEqual(res["A13"], (55, 55, 3))

    def test_inconsistent_count_of_pack_is_flagged(self):
        res, sh, _ = execute([frow("Yellow Capsicum", unit="kg", pack=0.25, delivered=2, count=5)])
        self.assertEqual(status_of(sh, "Yellow Capsicum"), "Review Needed")
        self.assertEqual(res["A1"][2], 0)

    def test_fractional_pack_is_flagged(self):
        _, sh, _ = execute([frow("Yellow Capsicum", unit="kg", pack=0.25, delivered=0.6, count=2.4)])
        self.assertEqual(status_of(sh, "Yellow Capsicum"), "Review Needed")

    def test_negative_delivery_is_flagged(self):
        _, sh, _ = execute([frow("Papaya", cat_="Fruits", unit="kg", delivered=-2, count=-2)])
        self.assertEqual(status_of(sh, "Papaya"), "Review Needed")

    def test_conflicting_duplicate_rows_are_flagged(self):
        res, sh, _ = execute([frow("Papaya", cat_="Fruits", unit="kg", sale=60, mrp=60),
                              frow("Papaya", cat_="Fruits", unit="kg", sale=65, mrp=65)])
        self.assertEqual(res["A13"], (55, 55, 3))
        self.assertEqual(len(sh["Review Needed"]), 2)

    def test_stock_basis_switch(self):
        row = frow("Yellow Capsicum", unit="kg", pack=0.25, delivered=2, sale=55, mrp=55)
        self.assertEqual(execute([row])[0]["A1"][2], 8)
        self.assertEqual(execute([row], extra=["--stock-basis", "delivered"])[0]["A1"][2], 2)


class FileTests(unittest.TestCase):
    def test_nothing_else_is_modified(self):
        _, _, (src, out) = execute([frow("Papaya", cat_="Fruits", unit="kg", delivered=5, sale=60, mrp=61)])
        a, b = openpyxl.load_workbook(src).active, openpyxl.load_workbook(out).active
        diff = [c.coordinate for row in a.iter_rows() for c in row if b[c.coordinate].value != c.value]
        self.assertEqual(sorted(diff), ["E14", "F14", "G14"])

    def test_dry_run_writes_no_product_file(self):
        _, _, (src, out) = execute([frow("Papaya", cat_="Fruits", unit="kg")], extra=["--dry-run"])
        self.assertFalse(out.exists())

    def test_xlsx_content_with_xls_extension(self):
        """The supplied '.xls' files are really .xlsx inside - must open by content, not extension."""
        _, _, (src, _) = execute([frow("Papaya", cat_="Fruits", unit="kg")])
        renamed = Path(tempfile.mkdtemp()) / "Product_Details_XL.xls"
        shutil.copy(src, renamed)
        self.assertEqual(up.load_workbook_any(renamed).worksheets[0]["B2"].value, "Yellow Capsicum - Natural")

    @unittest.skipUnless(shutil.which("soffice"), "LibreOffice not installed")
    def test_true_legacy_xls_is_converted(self):
        _, _, (src, _) = execute([frow("Papaya", cat_="Fruits", unit="kg")])
        tmp = Path(tempfile.mkdtemp())
        subprocess.run(["soffice", "--headless", "--convert-to", "xls", "--outdir", str(tmp), str(src)],
                       check=True, capture_output=True, timeout=180)
        legacy = next(tmp.glob("*.xls"))
        self.assertEqual(legacy.read_bytes()[:4], b"\xd0\xcf\x11\xe0")
        self.assertEqual(up.load_workbook_any(legacy).worksheets[0]["D6"].value, "A5")


if __name__ == "__main__":
    unittest.main(verbosity=2)

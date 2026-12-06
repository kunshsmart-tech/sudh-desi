#!/usr/bin/env python3
"""
update_products.py - update a product catalogue workbook from a farmer-delivery extract.

For every product in the Farmer Extract that can be matched confidently to a catalogue
item it
    * overwrites   price      (Sale Price)
    * overwrites   mrp_price  (MRP)
    * adds         delivered quantity to stock
and leaves every other cell of the catalogue untouched.

Anything that cannot be matched with confidence is NOT written to the catalogue; it is
listed in a separate report (Review Needed / Unmatched) instead.

Usage
    python update_products.py PRODUCT_FILE FARMER_FILE [--out-dir output] [options]
    python update_products.py --help

Only third-party dependency: openpyxl.  (LibreOffice is used only if a genuine legacy
binary .xls file is supplied, to convert it.)
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import math
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from functools import lru_cache
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

HERE = Path(__file__).resolve().parent

# --------------------------------------------------------------------------------------
# Settings
# --------------------------------------------------------------------------------------


@dataclass
class Settings:
    high_confidence: float = 0.80   # name score at/above which a match can be auto-applied
    low_confidence: float = 0.55    # below this a product is "unmatched"; in between = review
    min_margin: float = 0.08        # near-exact match (score >= 0.95): lead needed over the runner-up
    partial_margin: float = 0.15    # partial match (0.80-0.95): bigger lead needed (guards near-twin listings)
    fuzzy_token: float = 0.80       # min character similarity for two words to count as a typo
    stock_basis: str = "packs"      # "packs": add Count of Pack | "delivered": add Delivered Qnty
    allow_fractional_stock: bool = False
    pack_tolerance: float = 0.02    # 2 % tolerance when comparing pack sizes
    category_bonus: float = 0.04
    category_penalty: float = 0.08
    rules_path: Path = HERE / "matching_rules.json"
    mappings_path: Path = HERE / "manual_mappings.csv"


# Column header aliases (compared after lower-casing and stripping punctuation)
CATALOGUE_COLS = {
    "parent": ["parent product name", "product name", "name"],
    "child": ["child product name", "variant name", "variant"],
    "item_code": ["item code", "sku", "item id"],
    "price": ["price", "sale price", "selling price"],
    "mrp": ["mrp price", "mrp"],
    "stock": ["stock", "stock quantity", "stock qty"],
    "quantity": ["quantity", "pack quantity"],
    "unit": ["unit", "uom"],
    "category": ["category"],
    "subcategory": ["sub category", "subcategory"],
}
FARMER_COLS = {
    "name": ["product name", "product", "item name", "item"],
    "category": ["product category", "category"],
    "ordered": ["ordered quantity", "ordered qnty", "ordered qty"],
    "delivered": ["delivered qnty", "delivered quantity", "delivered qty", "delivered"],
    "unit": ["unit", "uom"],
    "cost": ["cost price", "cost"],
    "pack_size": ["pack size", "pack"],
    "pack_count": ["count of pack", "pack count", "no of packs", "number of packs"],
    "sale": ["sale price", "selling price", "price"],
    "mrp": ["mrp", "mrp price"],
}
CATALOGUE_REQUIRED = ["parent", "price", "mrp", "stock"]
FARMER_REQUIRED = ["name"]

# --------------------------------------------------------------------------------------
# Small helpers: numbers, files, headers
# --------------------------------------------------------------------------------------

_MISSING = {"", "-", "--", "na", "n/a", "nan", "null", "none", "nil", "#n/a"}


def parse_number(value) -> tuple[Optional[float], Optional[str]]:
    """Return (number, problem).  Blank/placeholder -> (None, None); junk -> (None, msg)."""
    if value is None or isinstance(value, bool):
        return None, None
    if isinstance(value, (int, float)):
        return (None, None) if (isinstance(value, float) and math.isnan(value)) else (float(value), None)
    text = str(value).strip().replace("\u00a0", " ")
    if text.lower() in _MISSING:
        return None, None
    cleaned = re.sub(r"(?i)(rs\.?|inr|₹|/-)", "", text).replace(",", "").strip()
    try:
        return float(cleaned), None
    except ValueError:
        return None, f"unreadable number '{text}'"


def clean_number(x: Optional[float]):
    """int when integral (matches the catalogue's own style), else float."""
    if x is None:
        return None
    return int(round(x)) if abs(x - round(x)) < 1e-9 else round(x, 4)


def fmt_num(x) -> str:
    if x is None:
        return ""
    return f"{x:g}" if isinstance(x, float) else str(x)


def norm_header(h) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(h or "").lower()).strip()


def map_columns(headers: list, spec: dict, required: list, label: str) -> dict:
    normed = {norm_header(h): i for i, h in enumerate(headers) if h not in (None, "")}
    out = {}
    for key, aliases in spec.items():
        for a in aliases:
            if a in normed:
                out[key] = normed[a]
                break
    missing = [k for k in required if k not in out]
    if missing:
        raise SystemExit(
            f"[{label}] could not find column(s) for {missing}. Headers found: "
            f"{[h for h in headers if h]}. Add the alias to *_COLS in update_products.py."
        )
    return out


def convert_legacy_xls(path: Path) -> bytes:
    """Genuine BIFF .xls -> xlsx bytes via LibreOffice (only needed for real legacy files)."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise SystemExit(f"{path.name} is a legacy binary .xls file. Install LibreOffice "
                         "(or re-save the file as .xlsx) and run again.")
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([exe, "--headless", "--convert-to", "xlsx", "--outdir", tmp, str(path)],
                       check=True, capture_output=True, timeout=180)
        return (Path(tmp) / (path.stem + ".xlsx")).read_bytes()


def load_workbook_any(path: Path, data_only: bool = False) -> openpyxl.Workbook:
    """Open by *content*, not by extension (the supplied '.xls' files are really .xlsx).
    data_only=True returns the cached results of formulas (used for the read-only farmer
    extract, whose 'Count of Pack' column is a formula); the catalogue is opened normally
    so that anything we do not touch is saved back exactly as it was."""
    raw = path.read_bytes()
    if raw[:2] == b"PK":
        return openpyxl.load_workbook(io.BytesIO(raw), data_only=data_only)
    if raw[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return openpyxl.load_workbook(io.BytesIO(convert_legacy_xls(path)), data_only=data_only)
    raise SystemExit(f"{path.name}: not a recognised Excel file.")


def read_table(path: Path) -> tuple[list, list[tuple[int, list]]]:
    """Return (headers, [(sheet_row_number, values), ...]) from an Excel or CSV file."""
    if path.suffix.lower() == ".csv":
        with path.open(newline="", encoding="utf-8-sig") as fh:
            rows = list(csv.reader(fh))
        return rows[0], [(i + 2, r) for i, r in enumerate(rows[1:])]
    ws = load_workbook_any(path, data_only=True).worksheets[0]
    rows = [[c.value for c in r] for r in ws.iter_rows()]
    return rows[0], [(i + 2, r) for i, r in enumerate(rows[1:])]


# --------------------------------------------------------------------------------------
# Pack sizes (250 gm, 1 kg, 1 Bundle ...)
# --------------------------------------------------------------------------------------

_UNITS = {
    **dict.fromkeys(["g", "gm", "gms", "gr", "gram", "grams"], ("w", 1.0)),
    **dict.fromkeys(["kg", "kgs", "kilo", "kilos", "kilogram", "kilograms"], ("w", 1000.0)),
    **dict.fromkeys(["ml", "millilitre", "milliliter"], ("v", 1.0)),
    **dict.fromkeys(["l", "lt", "ltr", "ltrs", "litre", "liter", "litres", "liters"], ("v", 1000.0)),
    **dict.fromkeys(["piece", "pieces", "pc", "pcs", "nos", "no", "each", "unit", "units"], ("c:piece", 1.0)),
    **dict.fromkeys(["bundle", "bundles", "bunch", "bunches"], ("c:bundle", 1.0)),
    "punnet": ("c:punnet", 1.0),
}
_UNIT_RE = "|".join(sorted(map(re.escape, _UNITS), key=len, reverse=True))
_PACK_IN_TEXT = re.compile(
    rf"(\d+(?:\.\d+)?)(?:\s*(?:-|–|to)\s*(\d+(?:\.\d+)?))?\s*({_UNIT_RE})\b", re.I)


@dataclass(frozen=True)
class Pack:
    dim: str      # 'w' weight (g) | 'v' volume (ml) | 'c:<label>' countable
    amount: float
    lo: float
    hi: float

    def matches(self, other: "Pack", tol: float) -> bool:
        if self.dim != other.dim:
            return False
        for a, b in ((self, other), (other, self)):
            if a.lo != a.hi and a.lo * (1 - tol) <= b.amount <= a.hi * (1 + tol):
                return True
        return abs(self.amount - other.amount) <= tol * max(self.amount, other.amount, 1e-9)

    def label(self) -> str:
        if self.dim == "w":
            return f"{self.amount / 1000:g} kg" if self.amount >= 1000 else f"{self.amount:g} g"
        if self.dim == "v":
            return f"{self.amount / 1000:g} L" if self.amount >= 1000 else f"{self.amount:g} ml"
        return f"{self.amount:g} {self.dim[2:]}"


def make_pack(quantity: Optional[float], unit) -> Optional[Pack]:
    """Build a Pack from a quantity + unit string. Handles odd units like '250gm'."""
    if unit is None:
        return None
    u = str(unit).strip().lower()
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*([a-z]+)", u)
    if m:                                   # unit string already carries the number
        quantity, u = float(m.group(1)), m.group(2)
    u = re.sub(r"[^a-z]", "", u)
    if u not in _UNITS or quantity is None or quantity <= 0:
        return None
    dim, mult = _UNITS[u]
    amt = quantity * mult
    return Pack(dim, amt, amt, amt)


def packs_from_text(text: str) -> list[Pack]:
    """Pack sizes written inside a name, e.g. '950 - 1050 gm', 'Approx 500 - 600 gm', '1 pc'."""
    out = []
    for lo, hi, unit in _PACK_IN_TEXT.findall(text or ""):
        dim, mult = _UNITS[unit.lower()]
        a, b = float(lo) * mult, float(hi or lo) * mult
        out.append(Pack(dim, (a + b) / 2, min(a, b), max(a, b)))
    return out


# --------------------------------------------------------------------------------------
# Name normalisation + similarity
# --------------------------------------------------------------------------------------


class Rules:
    def __init__(self, path: Path):
        cfg = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
        self.noise = {self._base(w) for w in cfg.get("noise_words", [])}
        self.hints = {k.lower(): {v.lower() for v in vs} for k, vs in cfg.get("category_hints", {}).items()}
        self.neutral = {x.lower() for x in cfg.get("neutral_categories", [])}
        self.alias: dict[str, list[str]] = {}
        for canon, aliases in cfg.get("synonyms", {}).items():
            canon_tokens = [self.singular(t) for t in self._words(canon)]
            for a in aliases + [canon]:
                key = " ".join(self.singular(t) for t in self._words(a))
                if key:
                    self.alias[key] = canon_tokens
        self.max_n = max((len(k.split()) for k in self.alias), default=1)

    @staticmethod
    def _words(text: str) -> list[str]:
        text = unicodedata.normalize("NFKC", str(text)).casefold().replace("&", " and ").replace("_", " ")
        return re.findall(r"[\w\u0900-\u097F]+", text)

    @staticmethod
    def singular(tok: str) -> str:
        return tok[:-1] if len(tok) > 3 and tok.endswith("s") and not tok.endswith(("ss", "us", "is")) else tok

    def _base(self, w: str) -> str:
        return self.singular(self._words(w)[0]) if self._words(w) else ""

    def tokens(self, text) -> frozenset[str]:
        text = _PACK_IN_TEXT.sub(" ", unicodedata.normalize("NFKC", str(text or "")))
        toks = [self.singular(t) for t in self._words(text)]
        out, i = [], 0
        while i < len(toks):                       # longest-phrase synonym replacement
            for n in range(min(self.max_n, len(toks) - i), 0, -1):
                hit = self.alias.get(" ".join(toks[i:i + n]))
                if hit:
                    out.extend(hit)
                    i += n
                    break
            else:
                out.append(toks[i])
                i += 1
        return frozenset(t for t in out if t not in self.noise and len(t) > 1 and not t.isdigit())


@lru_cache(maxsize=200_000)
def _char_ratio(a: str, b: str) -> float:
    return SequenceMatcher(None, a, b).ratio()


@dataclass
class CatRow:
    row: int
    parent: str
    child: str
    item_code: str
    price: Optional[float]
    mrp: Optional[float]
    stock: Optional[float]
    quantity: Optional[float]
    unit: str
    category: str
    subcategory: str
    packs: list[Pack] = field(default_factory=list)

    def describe(self) -> str:
        pack = self.packs[0].label() if self.packs else (self.child or "").strip() or "-"
        return (f"[row {self.row}] {self.item_code} | {self.parent} | {pack} | "
                f"price {fmt_num(self.price)}/MRP {fmt_num(self.mrp)} | stock {fmt_num(self.stock)}")


@dataclass
class Group:
    """Catalogue rows that share the same (normalised) parent product name = the variants."""
    tokens: frozenset
    rows: list[CatRow]

    @property
    def title(self) -> str:
        return self.rows[0].parent.strip()


class Matcher:
    def __init__(self, groups: list[Group], rules: Rules, cfg: Settings):
        self.groups, self.rules, self.cfg = groups, rules, cfg
        n = len(groups)
        df: dict[str, int] = defaultdict(int)
        for g in groups:
            for t in g.tokens:
                df[t] += 1
        self._idf = {t: math.log((n + 1) / (c + 1)) + 1 for t, c in df.items()}
        self._idf_unknown = math.log(n + 1) + 1

    def idf(self, t: str) -> float:
        return self._idf.get(t, self._idf_unknown)

    def tok_sim(self, a: str, b: str) -> float:
        if a == b:
            return 1.0
        if min(len(a), len(b)) < 5:
            return 0.0
        r = _char_ratio(a, b)
        return r if r >= self.cfg.fuzzy_token else 0.0

    def name_score(self, ftok: frozenset, ptok: frozenset) -> float:
        """Word-order independent, typo tolerant, rare-word-weighted similarity (0..1)."""
        if not ftok or not ptok:
            return 0.0

        def coverage(src, dst):
            tot = sum(self.idf(t) for t in src)
            return sum(self.idf(t) * max((self.tok_sim(t, u) for u in dst), default=0.0) for t in src) / tot

        return 0.7 * coverage(ftok, ptok) + 0.3 * coverage(ptok, ftok)

    def affinity(self, fcat: str, g: Group) -> float:
        hints = self.rules.hints.get((fcat or "").strip().lower())
        if not hints:
            return 0.0
        subs = {r.subcategory.strip().lower() for r in g.rows} | {r.category.strip().lower() for r in g.rows}
        if subs & hints:
            return self.cfg.category_bonus
        if subs <= self.rules.neutral:
            return 0.0
        return -self.cfg.category_penalty

    def rank(self, ftok: frozenset, fcat: str) -> list[tuple[Group, float]]:
        scored = [(g, max(0.0, min(1.0, self.name_score(ftok, g.tokens) + self.affinity(fcat, g))))
                  for g in self.groups]
        return sorted(scored, key=lambda x: -x[1])


# --------------------------------------------------------------------------------------
# Data containers for one run
# --------------------------------------------------------------------------------------


@dataclass
class FarmerRow:
    row: int
    name: str
    category: str
    ordered: Optional[float]
    delivered: Optional[float]
    unit: str
    cost: Optional[float]
    pack_size: Optional[float]
    pack_count: Optional[float]
    sale: Optional[float]
    mrp: Optional[float]
    issues: list[str] = field(default_factory=list)


@dataclass
class Outcome:
    farmer: FarmerRow
    status: str = "UNMATCHED"            # UPDATED | REVIEW | UNMATCHED | SKIPPED
    target: Optional[CatRow] = None
    score: float = 0.0
    basis: str = ""
    reasons: list[str] = field(default_factory=list)       # why REVIEW / UNMATCHED
    warnings: list[str] = field(default_factory=list)
    candidates: list[tuple[Group, float]] = field(default_factory=list)
    new_price: Optional[float] = None
    new_mrp: Optional[float] = None
    stock_add: Optional[float] = None
    stock_before: Optional[float] = None
    stock_after: Optional[float] = None
    delivered_note: str = ""


# --------------------------------------------------------------------------------------
# Loading
# --------------------------------------------------------------------------------------


def load_catalogue(path: Path, rules: Rules):
    wb = load_workbook_any(path)
    ws = wb.worksheets[0]
    headers = [c.value for c in ws[1]]
    cols = map_columns(headers, CATALOGUE_COLS, CATALOGUE_REQUIRED, "Product file")
    dq: list[tuple[str, int, str, str]] = []
    rows: list[CatRow] = []

    def cell(r, key):
        return ws.cell(r, cols[key] + 1).value if key in cols else None

    for r in range(2, ws.max_row + 1):
        parent = cell(r, "parent")
        if parent is None or not str(parent).strip():
            continue                                    # blank / trailing rows
        nums = {}
        for k in ("price", "mrp", "stock", "quantity"):
            v, prob = parse_number(cell(r, k))
            nums[k] = v
            if prob or (v is None and k in ("price", "mrp", "stock")):
                dq.append(("Product file", r, k, prob or "value missing"))
        unit = str(cell(r, "unit") or "").strip()
        child = str(cell(r, "child") or "").strip()
        code = cell(r, "item_code")
        row = CatRow(r, str(parent), child, "" if code is None else str(code).strip(),
                     nums["price"], nums["mrp"], nums["stock"], nums["quantity"], unit,
                     str(cell(r, "category") or ""), str(cell(r, "subcategory") or ""))
        p = make_pack(nums["quantity"], unit)
        row.packs = ([p] if p else []) + packs_from_text(child)
        rows.append(row)

    # Informational data-quality checks on the catalogue (never modified)
    if "item_code" in cols:
        seen: dict[str, list[int]] = defaultdict(list)
        for x in rows:
            if x.item_code:
                seen[x.item_code].append(x.row)
        for code, rs in seen.items():
            if len(rs) > 1:
                dq.append(("Product file", rs[0], "item_code", f"duplicate item_code {code} on rows {rs}"))
    pid_col = next((i for i, h in enumerate(headers) if norm_header(h) == "product id"), None)
    if pid_col is not None:
        seen_p: dict[str, list[int]] = defaultdict(list)
        for x in rows:
            seen_p[str(ws.cell(x.row, pid_col + 1).value)].append(x.row)
        dup = {k: v for k, v in seen_p.items() if len(v) > 1}
        if dup:
            dq.append(("Product file", 0, "product_id",
                       f"{len(dup)} product_id values are shared by unrelated products (e.g. "
                       f"{next(iter(dup))!r} on rows {next(iter(dup.values()))}); product_id is NOT used "
                       "as a key by this tool - rows are identified by position."))
    n_inv = sum(1 for x in rows if x.price is not None and x.mrp is not None and x.price > x.mrp)
    if n_inv:
        dq.append(("Product file", 0, "price/mrp", f"{n_inv} catalogue rows already have price > MRP (left as is)"))

    groups: dict[frozenset, Group] = {}
    for x in rows:
        toks = rules.tokens(x.parent)
        groups.setdefault(toks, Group(toks, [])).rows.append(x)
    return wb, ws, cols, rows, list(groups.values()), dq


def load_farmer(path: Path):
    headers, data = read_table(path)
    cols = map_columns(headers, FARMER_COLS, FARMER_REQUIRED, "Farmer extract")
    out, dq = [], []
    for rownum, vals in data:
        def g(key):
            return vals[cols[key]] if key in cols and cols[key] < len(vals) else None
        name = str(g("name") or "").strip()
        if not name:
            if any(v not in (None, "") for v in vals):
                dq.append(("Farmer extract", rownum, "Product name", "row has data but no product name - skipped"))
            continue
        issues, nums = [], {}
        for k in ("ordered", "delivered", "cost", "pack_size", "pack_count", "sale", "mrp"):
            v, prob = parse_number(g(k))
            nums[k] = v
            if prob:
                issues.append(f"{k}: {prob}")
                dq.append(("Farmer extract", rownum, k, prob))
        out.append(FarmerRow(rownum, name, str(g("category") or "").strip(), nums["ordered"],
                             nums["delivered"], str(g("unit") or "").strip(), nums["cost"],
                             nums["pack_size"], nums["pack_count"], nums["sale"], nums["mrp"], issues))
    return out, dq


def load_manual_mappings(path: Path) -> dict[str, str]:
    """farmer_product_name,item_code  (lines starting with # are comments)."""
    out: dict[str, str] = {}
    if path and path.exists():
        with path.open(newline="", encoding="utf-8-sig") as fh:
            for rec in csv.reader(l for l in fh if l.strip() and not l.lstrip().startswith("#")):
                if len(rec) >= 2 and rec[0].strip().lower() != "farmer_product_name":
                    out[re.sub(r"\s+", " ", rec[0]).strip().casefold()] = rec[1].strip()
    return out


# --------------------------------------------------------------------------------------
# Matching one farmer row
# --------------------------------------------------------------------------------------


def farmer_pack(fr: FarmerRow) -> Optional[Pack]:
    p = make_pack(fr.pack_size, fr.unit) if fr.pack_size else None
    if p:
        return p
    inside = packs_from_text(fr.name)           # e.g. "Rose Apple 250 gm"
    return inside[0] if inside else None


def category_ok(matcher: Matcher, fr: FarmerRow, row: CatRow) -> bool:
    hints = matcher.rules.hints.get(fr.category.lower())
    return bool(hints and ({row.subcategory.strip().lower(), row.category.strip().lower()} & hints))


def resolve_variant(matcher: Matcher, group: Group, fr: FarmerRow, ftok: frozenset):
    """Pick the catalogue row (pack size / variant) inside a matched product.
    Returns (row, basis, warnings, review_reason)."""
    rows, tol = group.rows, matcher.cfg.pack_tolerance
    fpack = farmer_pack(fr)
    pool, how = rows, ""
    if fpack:
        pool = [r for r in rows if any(p.matches(fpack, tol) for p in r.packs)]
        how = f"pack size {fpack.label()}"
        if not pool:
            avail = ", ".join(sorted({(r.packs[0].label() if r.packs else r.child or "?") for r in rows}))
            return None, "", [], (f"product found ('{group.title}') but no variant has pack size "
                                  f"{fpack.label()} (catalogue has: {avail})")
    elif len(rows) > 1:
        how = "no pack size given"
    if len(pool) > 1:                                       # tie-breakers
        by_cat = [r for r in pool if category_ok(matcher, fr, r)]
        if 0 < len(by_cat) < len(pool):
            pool, how = by_cat, how + " + category"
    if len(pool) > 1:
        extra = ftok - group.tokens
        scored = [(max((matcher.tok_sim(t, u) for t in extra for u in matcher.rules.tokens(r.child)), default=0), r)
                  for r in pool]
        best = max(s for s, _ in scored)
        top = [r for s, r in scored if s == best]
        if best > 0 and len(top) == 1:
            pool, how = top, how + " + variant name"
    if len(pool) == 1:
        warn = []
        if not fpack and len(rows) == 1:
            warn.append("pack size not in extract; product has a single variant")
        return pool[0], (f"variant by {how}" if how else "single variant"), warn, ""
    return None, "", [], (f"{len(pool)} equally plausible variants for '{group.title}' ({how}): "
                          + "; ".join(f"row {r.row}" for r in pool))


def match_row(fr: FarmerRow, matcher: Matcher, rows_by_code, manual: dict[str, str]) -> Outcome:
    cfg, rules = matcher.cfg, matcher.rules
    oc = Outcome(fr)
    key = re.sub(r"\s+", " ", fr.name).strip().casefold()

    # 1. human decision from manual_mappings.csv wins
    if key in manual:
        hits = rows_by_code.get(manual[key], [])
        if len(hits) == 1:
            oc.status, oc.target, oc.score, oc.basis = "UPDATED", hits[0], 1.0, "manual mapping (manual_mappings.csv)"
        else:
            oc.status = "REVIEW"
            oc.reasons.append(f"manual mapping item_code '{manual[key]}' "
                              + ("not found in catalogue" if not hits else f"is on {len(hits)} rows"))
        return oc

    # 2. fuzzy name match against catalogue products
    ftok = rules.tokens(fr.name)
    if not ftok:
        oc.reasons.append("product name is empty after cleaning")
        return oc
    ranked = matcher.rank(ftok, fr.category)
    oc.candidates = [x for x in ranked[:3] if x[1] > 0]
    best, s1 = ranked[0]
    s2 = ranked[1][1] if len(ranked) > 1 else 0.0
    oc.score = s1
    if s1 < cfg.low_confidence:
        oc.reasons.append(f"no catalogue product is similar enough (closest: '{best.title}', score {s1:.2f})")
        return oc
    if s1 < cfg.high_confidence:
        oc.status = "REVIEW"
        oc.reasons.append(f"only a partial name match to '{best.title}' (score {s1:.2f})")
        return oc
    needed = cfg.min_margin if s1 >= 0.95 else cfg.partial_margin
    if s1 - s2 < needed:
        oc.status = "REVIEW"
        oc.reasons.append(f"ambiguous: '{best.title}' ({s1:.2f}) vs '{ranked[1][0].title}' ({s2:.2f})")
        return oc

    # 3. choose the variant (pack size) of the matched product
    row, basis, warns, reason = resolve_variant(matcher, best, fr, ftok)
    if row is None:
        oc.status = "REVIEW"
        oc.reasons.append(reason)
        return oc
    oc.status, oc.target, oc.warnings = "UPDATED", row, warns
    oc.basis = f"name score {s1:.2f}; {basis}"
    return oc


# --------------------------------------------------------------------------------------
# Turning a match into concrete new values (with validation)
# --------------------------------------------------------------------------------------


def plan_values(oc: Outcome, cfg: Settings) -> None:
    fr, tgt = oc.farmer, oc.target
    new_price, new_mrp = tgt.price, tgt.mrp

    for label, val in (("Sale Price", fr.sale), ("MRP", fr.mrp)):
        if val is not None and val <= 0:
            oc.warnings.append(f"{label} in extract is {val:g} (invalid) - existing value kept")
    if fr.sale is not None and fr.sale > 0:
        new_price = fr.sale
    elif fr.sale is None:
        oc.warnings.append("Sale Price missing in extract - existing price kept")
    if fr.mrp is not None and fr.mrp > 0:
        new_mrp = fr.mrp
    elif fr.mrp is None:
        oc.warnings.append("MRP missing in extract - existing MRP kept")
    if new_price is not None and new_mrp is not None and new_price > new_mrp:
        return _to_review(oc, f"Sale Price ({new_price:g}) would be greater than MRP ({new_mrp:g})")
    if fr.cost and fr.pack_size and new_price is not None and new_price < fr.cost * fr.pack_size:
        oc.warnings.append(f"Sale Price {new_price:g} is below cost for one pack ({fr.cost * fr.pack_size:g})")

    # stock
    add, note = None, ""
    dividing = (fr.delivered / fr.pack_size) if (fr.delivered is not None and fr.pack_size) else None
    if fr.delivered is not None and fr.delivered < 0:
        return _to_review(oc, f"negative Delivered Qnty ({fr.delivered:g})")
    if cfg.stock_basis == "delivered":
        add = fr.delivered
        if add is None:
            oc.warnings.append("Delivered Qnty missing - stock unchanged")
    else:
        if fr.pack_count is not None and dividing is not None and abs(fr.pack_count - dividing) > 1e-6 * max(1, dividing):
            return _to_review(oc, f"Count of Pack ({fr.pack_count:g}) does not equal Delivered Qnty / Pack Size "
                                  f"({dividing:g})")
        if fr.pack_count is not None:
            add = fr.pack_count
            if fr.delivered is None:
                oc.warnings.append("Delivered Qnty missing - used Count of Pack")
        elif dividing is not None:
            add = dividing
        elif fr.delivered is not None:
            add = fr.delivered
            oc.warnings.append("Pack Size / Count of Pack missing - Delivered Qnty added as-is")
        else:
            oc.warnings.append("Delivered Qnty and Count of Pack missing - stock unchanged")
        if add is not None and fr.delivered is not None and abs(add - fr.delivered) > 1e-9:
            note = (f"Delivered {fmt_num(fr.delivered)} {fr.unit} = {fmt_num(add)} pack(s) of "
                    f"{fmt_num(fr.pack_size)} {fr.unit}; stock counts packs")
    if add is not None and not cfg.allow_fractional_stock and abs(add - round(add)) > 1e-9:
        return _to_review(oc, f"quantity to add ({add:g}) is not a whole number of packs")
    if add is not None and tgt.stock is None:
        oc.warnings.append("existing stock was blank - treated as 0")

    if fr.sale is None and fr.mrp is None and add is None:
        return _to_review(oc, "extract row has no usable Sale Price, MRP or quantity")
    oc.new_price, oc.new_mrp, oc.stock_add, oc.delivered_note = new_price, new_mrp, add, note


def _to_review(oc: Outcome, reason: str) -> None:
    oc.status, oc.target = "REVIEW", oc.target
    oc.reasons.append(reason)


def resolve_duplicates(outcomes: list[Outcome]) -> None:
    """Same catalogue row hit by several extract rows: add the quantities, require equal prices."""
    by_row: dict[int, list[Outcome]] = defaultdict(list)
    for o in outcomes:
        if o.status == "UPDATED":
            by_row[o.target.row].append(o)
    for rownum, group in by_row.items():
        if len(group) == 1:
            continue
        prices = {(o.new_price, o.new_mrp) for o in group}
        if len(prices) > 1:
            for o in group:
                _to_review(o, f"conflicting prices for the same catalogue item across extract rows "
                              f"{[x.farmer.row for x in group]}")
        else:
            for o in group:
                o.warnings.append(f"catalogue row also updated by extract rows "
                                  f"{[x.farmer.row for x in group if x is not o]}; quantities are added")


# --------------------------------------------------------------------------------------
# Writing the catalogue + verifying nothing else changed
# --------------------------------------------------------------------------------------


def apply_updates(ws, cols, outcomes: list[Outcome]) -> dict[tuple[int, int], object]:
    changed: dict[tuple[int, int], object] = {}
    running: dict[int, float] = {}
    for o in outcomes:
        if o.status != "UPDATED":
            continue
        t = o.target
        base = running.get(t.row, t.stock or 0.0)
        o.stock_before = base
        o.stock_after = base + (o.stock_add or 0.0)
        running[t.row] = o.stock_after
        for key, value in (("price", o.new_price), ("mrp", o.new_mrp),
                           ("stock", o.stock_after if o.stock_add is not None else None)):
            if value is not None and clean_number(value) != ws.cell(t.row, cols[key] + 1).value:
                changed[(t.row, cols[key] + 1)] = clean_number(value)
    for (r, c), v in changed.items():
        ws.cell(r, c).value = v
    return changed


def verify_output(src_path: Path, out_path: Path, changed: dict) -> None:
    a = load_workbook_any(src_path).worksheets[0]
    b = openpyxl.load_workbook(out_path).worksheets[0]
    if a.dimensions != b.dimensions:
        raise SystemExit(f"VERIFY FAILED: sheet size changed {a.dimensions} -> {b.dimensions}")
    for row in a.iter_rows():
        for c in row:
            new = b.cell(c.row, c.column).value
            if (c.row, c.column) in changed:
                if new != changed[(c.row, c.column)]:
                    raise SystemExit(f"VERIFY FAILED: {c.coordinate} not written correctly")
            elif new != c.value:
                raise SystemExit(f"VERIFY FAILED: untouched cell {c.coordinate} changed")


# --------------------------------------------------------------------------------------
# Report workbook
# --------------------------------------------------------------------------------------

_HDR = PatternFill("solid", fgColor="1F3864")
_FONT = Font(name="Arial", size=10)
_BOLD = Font(name="Arial", size=10, bold=True)
_HFONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")


def _print_setup(ws) -> None:
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def _sheet(wb, title, headers, rows, widths):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for r in rows:
        ws.append(r)
    for c in ws[1]:
        c.font, c.fill = _HFONT, _HDR
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font, c.alignment = _FONT, Alignment(wrap_text=True, vertical="top")
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    _print_setup(ws)
    if rows:
        ws.auto_filter.ref = ws.dimensions
    return ws


def write_report(path: Path, outcomes, dq, args, cfg, out_name, cat_count) -> None:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ups = [o for o in outcomes if o.status == "UPDATED"]
    rev = [o for o in outcomes if o.status == "REVIEW"]
    unm = [o for o in outcomes if o.status == "UNMATCHED"]

    ws = wb.create_sheet("Summary")
    lines = [
        ("Run time", dt.datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Product file", Path(args.product).name), ("Farmer extract", Path(args.farmer).name),
        ("Updated product file", out_name + ("  (dry run - not written)" if args.dry_run else "")),
        ("", ""),
        ("Farmer extract rows processed", len(outcomes)),
        ("Matched and updated", len(ups)),
        ("Flagged for manual review (NOT applied)", len(rev)),
        ("Unmatched / not in catalogue (NOT applied)", len(unm)),
        ("Catalogue rows in product file", cat_count),
        ("", ""),
        ("Stock rule", "Count of Pack (delivered quantity expressed in catalogue sale units) is added"
         if cfg.stock_basis == "packs" else "Delivered Qnty is added as-is"),
        ("Thresholds", f"auto-apply >= {cfg.high_confidence}, review {cfg.low_confidence}-{cfg.high_confidence}, "
                       f"unmatched < {cfg.low_confidence}; lead over runner-up >= {cfg.min_margin} (near-exact) / "
                       f"{cfg.partial_margin} (partial)"),
        ("", ""),
        ("Sheets", "Updated | Review Needed | Unmatched | Data Quality"),
        ("To resolve a flagged row", "add 'farmer product name,item_code' to manual_mappings.csv and re-run"),
    ]
    for k, v in lines:
        ws.append([k, v])
    for row in ws.iter_rows():
        row[0].font, row[1].font = _BOLD, _FONT
        row[1].alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 95
    _print_setup(ws)

    def delta(old, new):
        return "" if new is None or new == old else new

    _sheet(wb, "Updated",
           ["Extract row", "Farmer product", "Catalogue row", "item_code", "Catalogue product", "Variant",
            "How matched", "Sale price: old", "Sale price: new", "MRP: old", "MRP: new",
            "Stock: old", "Stock: added", "Stock: new", "Notes"],
           [[o.farmer.row, o.farmer.name, o.target.row, o.target.item_code, o.target.parent.strip(),
             o.target.child.strip() or (o.target.packs[0].label() if o.target.packs else ""), o.basis,
             o.target.price, clean_number(o.new_price), o.target.mrp, clean_number(o.new_mrp),
             o.stock_before, clean_number(o.stock_add), clean_number(o.stock_after),
             "; ".join(filter(None, [o.delivered_note] + o.warnings))] for o in ups],
           [8, 22, 9, 20, 36, 22, 36, 9, 9, 9, 9, 9, 9, 9, 60])

    def cand(g_s):
        g, s = g_s
        return f"{g.title}  (score {s:.2f})\n" + "\n".join(r.describe() for r in g.rows[:6])

    _sheet(wb, "Review Needed",
           ["Extract row", "Farmer product", "Category", "Why it was flagged", "Would apply: Sale price",
            "Would apply: MRP", "Would add to stock", "Candidate 1", "Candidate 2", "Candidate 3"],
           [[o.farmer.row, o.farmer.name, o.farmer.category, "; ".join(o.reasons), o.farmer.sale, o.farmer.mrp,
             o.farmer.pack_count if cfg.stock_basis == "packs" and o.farmer.pack_count is not None else o.farmer.delivered]
            + [cand(c) for c in o.candidates] + [""] * (3 - len(o.candidates)) for o in rev],
           [8, 22, 14, 55, 11, 9, 11, 55, 55, 55])

    _sheet(wb, "Unmatched",
           ["Extract row", "Farmer product", "Category", "Delivered", "Unit", "Pack size", "Count of pack",
            "Sale price", "MRP", "Closest catalogue product (informational)", "Suggested action"],
           [[o.farmer.row, o.farmer.name, o.farmer.category, o.farmer.delivered, o.farmer.unit, o.farmer.pack_size,
             o.farmer.pack_count, o.farmer.sale, o.farmer.mrp,
             (f"{o.candidates[0][0].title} (score {o.candidates[0][1]:.2f})" if o.candidates else ""),
             "Not in catalogue - add as a new product, or map it in manual_mappings.csv if it exists under another name"]
            for o in unm],
           [8, 22, 16, 10, 8, 9, 9, 9, 9, 50, 60])

    dq_rows = [[x[0], x[1] or "", x[2], x[3]] for x in dq]
    for o in outcomes:
        for w in o.warnings:
            dq_rows.append(["Farmer extract", o.farmer.row, o.farmer.name, w])
    _sheet(wb, "Data Quality", ["Source", "Row", "Field / product", "Issue"], dq_rows, [16, 8, 28, 110])
    wb.save(path)


# --------------------------------------------------------------------------------------
# Orchestration / CLI
# --------------------------------------------------------------------------------------


def run(args) -> int:
    cfg = Settings(high_confidence=args.high, low_confidence=args.low, min_margin=args.margin,
                   partial_margin=args.partial_margin,
                   stock_basis=args.stock_basis, allow_fractional_stock=args.allow_fractional_stock,
                   rules_path=Path(args.rules), mappings_path=Path(args.mappings))
    rules = Rules(cfg.rules_path)
    product_path, farmer_path, out_dir = Path(args.product), Path(args.farmer), Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    wb, ws, cols, cat_rows, groups, dq = load_catalogue(product_path, rules)
    farmer_rows, dq_f = load_farmer(farmer_path)
    dq += dq_f
    matcher = Matcher(groups, rules, cfg)
    by_code: dict[str, list[CatRow]] = defaultdict(list)
    for r in cat_rows:
        by_code[r.item_code].append(r)
    manual = load_manual_mappings(cfg.mappings_path)

    outcomes = [match_row(fr, matcher, by_code, manual) for fr in farmer_rows]
    for o in outcomes:
        if o.status == "UPDATED":
            plan_values(o, cfg)
    resolve_duplicates(outcomes)

    out_name = f"{product_path.stem}_Updated.xlsx"
    out_path = out_dir / out_name
    changed = apply_updates(ws, cols, outcomes)
    if not args.dry_run:
        wb.save(out_path)
        verify_output(product_path, out_path, changed)
    report_path = out_dir / "Update_Report.xlsx"
    write_report(report_path, outcomes, dq, args, cfg, out_name, len(cat_rows))

    n = {s: sum(o.status == s for o in outcomes) for s in ("UPDATED", "REVIEW", "UNMATCHED")}
    print(f"Extract rows: {len(outcomes)} | updated: {n['UPDATED']} | review: {n['REVIEW']} | "
          f"unmatched: {n['UNMATCHED']} | cells changed: {len(changed)}")
    for o in outcomes:
        tag = {"UPDATED": "OK    ", "REVIEW": "REVIEW", "UNMATCHED": "NONE  "}[o.status]
        where = f"-> row {o.target.row} ({o.target.item_code})" if o.status == "UPDATED" else "; ".join(o.reasons)
        print(f"  [{tag}] {o.farmer.name:<24} {where}")
    if not args.dry_run:
        print(f"Wrote {out_path}")
    print(f"Wrote {report_path}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Update a product catalogue from a farmer-delivery extract.")
    p.add_argument("product", help="Product catalogue workbook (.xlsx / .xls)")
    p.add_argument("farmer", help="Farmer extract (.xlsx / .xls / .csv)")
    p.add_argument("--out-dir", default="output", help="Where to write results (default: ./output)")
    p.add_argument("--stock-basis", choices=["packs", "delivered"], default="packs",
                   help="packs (default): add Count of Pack, i.e. delivered quantity in catalogue sale units; "
                        "delivered: add the raw Delivered Qnty")
    p.add_argument("--high", type=float, default=0.80, help="score needed to auto-apply a match")
    p.add_argument("--low", type=float, default=0.55, help="score below which a product is 'unmatched'")
    p.add_argument("--margin", type=float, default=0.08, help="required lead over the runner-up (near-exact match)")
    p.add_argument("--partial-margin", type=float, default=0.15, help="required lead over the runner-up (partial match)")
    p.add_argument("--allow-fractional-stock", action="store_true", help="permit non-integer stock additions")
    p.add_argument("--rules", default=str(HERE / "matching_rules.json"), help="synonyms / noise words JSON")
    p.add_argument("--mappings", default=str(HERE / "manual_mappings.csv"), help="manual overrides CSV")
    p.add_argument("--dry-run", action="store_true", help="produce the report only; do not write the product file")
    return p


if __name__ == "__main__":
    sys.exit(run(build_parser().parse_args()))

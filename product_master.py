"""
Upload the product master-data workbook to Odoo (16 - 19).

The workbook has these tabs (found by their column headers, not their names,
and the header row may sit below a row of explanations):

  Categories     Category Name, Parent Category, كود البند / كود الأب (codes), Costing Method, Inventory
                 Valuation Method, Income / Expense / Stock Valuation Account,
                 Stock Journal ...
  Products List  Product Name, Description, Internal Reference, Barcode, Product
                 Type, Product Attributes, Attribute Values, Track Inventory,
                 Is this item tracked?, Category, Sale Price, Cost, Sale / Purchase
                 Unit of Measure, Can be Purchased / Sold, Purchase Control
                 Policy, Sales Invoice Policy
  Attributes     Odoo Attribute, Odoo Value, Sequence, Attribute / Value (Arabic)
  Variants       Template Ref, Product Template, Variant Internal Reference,
                 Attribute 1 / Value 1 ... , Variant Values, Unit of Measure,
                 Import Status, Notes
  Findings       #, Severity, Area, Ref / Code, Item, Finding, Action (shown only)

Flow: read_workbook() -> build_plan() (read-only preview) -> apply_plan() (writes).
Rules: empty cells never erase anything; nothing is deleted; existing records
are matched (categories by full path, products by Internal Reference, Barcode,
then exact name, attributes and values by name) and only differences written.
"""

from __future__ import annotations

import io
import itertools
import re
from dataclasses import dataclass, field

import pandas as pd
from openpyxl import load_workbook

from odoo_client import fault_text

CREATE, UPDATE, SAME, ERROR, SKIP = "Create", "Update", "No change", "Error", "Skip"
WRITE = (CREATE, UPDATE)

# --------------------------------------------------------------------------- #
# Sheet layouts: column key -> accepted headers (compared lower-case, without
# '?', ':' and extra spaces; a header's '(...)' part may be left out).
# --------------------------------------------------------------------------- #
SPECS: dict[str, dict[str, list[str]]] = {
    "categories": {
        "name": ["category name", "category", "name of the category"],
        "parent": ["parent category", "parent"],
        "code": ["كود البند", "category code", "item code", "code"],
        "parent_code": ["كود الأب", "parent code", "parent category code"],
        "control_code": ["control code"],
        "csi_division": ["csi division"],
        "csi_title": ["csi division title"],
        "description": ["description", "category description"],
        "work_description": ["consolidated work description - final", "consolidated work description",
                             "work description"],
        "arabic": ["arabic description / الوصف بالعربي", "arabic description", "الوصف بالعربي", "arabic name"],
        "discipline": ["discipline / trade group", "discipline", "trade group"],
        "m": ["m"],
        "sc": ["s.c.", "sc"],
        "l": ["l.", "l"],
        "previous_arabic": ["previous arabic (before review)", "previous arabic"],
        "cost_method": ["costing method", "cost method"],
        "valuation": ["inventory valuation method", "inventory valuation", "valuation method", "valuation"],
        "income": ["income account"],
        "expense": ["expense account"],
        "stock_valuation": ["stock valuation account"],
        "stock_journal": ["stock journal"],
        "stock_input": ["stock input account"],
        "stock_output": ["stock output account"],
        "price_diff": ["price difference account"],
    },
    "products": {
        "name": ["product name", "name"],
        "name_ar": ["product name (arabic)", "arabic product name", "اسم الصنف بالعربية"],
        "description": ["product description", "description", "sales description"],
        "ref": ["internal reference", "default code", "reference", "sku"],
        "barcode": ["product barcode", "barcode"],
        "type": ["product type", "type"],
        "attributes": ["product attributes", "attributes"],
        "values": ["attributes values", "attribute values", "values"],
        "track": ["track inventory"],
        "tracking": ["is this item tracked", "tracking", "tracked by", "tracked"],
        "category": ["product category", "category"],
        "categ_code": ["category code", "product category code"],
        "price": ["sale price", "sales price", "price"],
        "cost": ["cost", "cost price"],
        "uom": ["sale unit of measure", "sales unit of measure", "unit of measure", "uom"],
        "po_uom": ["purchase unit of measure", "purchase uom"],
        "purchase_ok": ["can this item be purchased", "can be purchased", "purchasable"],
        "sale_ok": ["can this item be sold", "can be sold", "saleable"],
        "purchase_method": ["purchase control policy", "control policy", "bill control"],
        "invoice_policy": ["sales invoice policy", "invoicing policy", "invoice policy"],
    },
    "attributes": {
        "attribute": ["odoo attribute", "attribute"],
        "value": ["odoo value", "value"],
        "sequence": ["sequence"],
        "attribute_ar": ["attribute (arabic)", "arabic attribute"],
        "value_ar": ["value (arabic)", "arabic value"],
    },
    "variants": {
        "template_ref": ["template ref", "template reference"],
        "template": ["product template", "template"],
        "ref": ["variant internal reference", "variant reference", "internal reference", "default code"],
        "source_name": ["source item name"],
        "variant_values": ["variant values"],
        "uom": ["unit of measure", "uom"],
        "status": ["import status"],
        "notes": ["notes"],
    },
    "findings": {
        "no": ["#", "no", "no."],
        "severity": ["severity"],
        "area": ["area"],
        "ref": ["ref / code", "ref", "code"],
        "item": ["item"],
        "finding": ["finding"],
        "action": ["action taken / required", "action"],
    },
}
MIN_MATCH = {"categories": 3, "products": 4, "attributes": 2, "variants": 3, "findings": 3}
REQUIRED = {"categories": ["name"], "products": ["name"], "attributes": ["attribute", "value"], "variants": ["template"]}
SHEET_TITLES = {"categories": "Categories", "products": "Products List", "attributes": "Attributes",
                "variants": "Variants", "findings": "Findings"}
DYNAMIC = re.compile(r"^(attribute|value) (\d+)$")

CATEG_FIELDS = {
    "cost_method": "property_cost_method",
    "valuation": "property_valuation",
    "income": "property_account_income_categ_id",
    "expense": "property_account_expense_categ_id",
    "stock_valuation": "property_stock_valuation_account_id",
    "stock_journal": "property_stock_journal",
    "stock_input": "property_stock_account_input_categ_id",
    "stock_output": "property_stock_account_output_categ_id",
    "price_diff": "property_account_creditor_price_difference_categ",
}
# Extra category columns, each saved in its own custom field on product.category (created in Odoo on the
# first write if missing). key -> (technical name, label in Odoo, type, other labels it may already have)
CUSTOM_FIELDS = {
    "code": ("x_code", "Category Code", "char", ["كود البند"]),
    "parent_code": ("x_parent_code", "Parent Code", "char", ["كود الأب"]),
    "control_code": ("x_control_code", "Control Code", "char", []),
    "csi_division": ("x_csi_division", "CSI Division", "char", []),
    "csi_title": ("x_csi_division_title", "CSI Division Title", "char", []),
    "description": ("x_description", "Description", "char", []),
    "work_description": ("x_work_description", "Consolidated Work Description", "char", []),
    "arabic": ("x_arabic_description", "Arabic Description", "char", ["الوصف بالعربي"]),
    "discipline": ("x_discipline", "Discipline / Trade Group", "char", []),
    "m": ("x_m", "M", "boolean", []),
    "sc": ("x_sc", "S.C.", "boolean", []),
    "l": ("x_l", "L.", "boolean", []),
    "previous_arabic": ("x_previous_arabic", "Previous Arabic (before review)", "char", []),
}
TICKS = {"√", "✓", "✔", "x", "yes", "y", "true", "1"}

CATEG_LABELS = {"cost_method": "Costing Method", "valuation": "Inventory Valuation", "income": "Income Account",
                "expense": "Expense Account", "stock_valuation": "Stock Valuation Account",
                "stock_journal": "Stock Journal", "stock_input": "Stock Input Account",
                "stock_output": "Stock Output Account", "price_diff": "Price Difference Account"}

SYNONYMS = {
    "property_cost_method": {"standard": "standard", "standard price": "standard", "standard cost": "standard",
                             "fifo": "fifo", "first in first out": "fifo", "avco": "average",
                             "average": "average", "average cost": "average", "average price": "average"},
    "property_valuation": {"manual": "~periodic", "periodic": "~periodic", "manual periodic": "~periodic",
                           "automated": "real_time", "automatic": "real_time", "auto": "real_time",
                           "real time": "real_time", "perpetual": "real_time"},
    "purchase_method": {"ordered": "purchase", "ordered quantities": "purchase", "on ordered quantities": "purchase",
                        "order": "purchase", "received": "receive", "received quantities": "receive",
                        "on received quantities": "receive", "receipt": "receive"},
    "invoice_policy": {"ordered": "order", "ordered quantities": "order", "order": "order",
                       "delivered": "delivery", "delivered quantities": "delivery", "delivery": "delivery"},
    "tracking": {"no": "none", "none": "none", "not tracked": "none", "n/a": "none", "by quantity": "none",
                 "lot": "lot", "lots": "lot", "by lot": "lot", "by lots": "lot", "lot number": "lot",
                 "serial": "serial", "serial number": "serial", "by serial number": "serial",
                 "by unique serial number": "serial", "serial numbers": "serial", "unique serial number": "serial"},
}
# Standard Odoo units by their fixed XML IDs (module 'uom').
UOM_XMLIDS = {
    "units": "product_uom_unit", "unit": "product_uom_unit", "unit(s)": "product_uom_unit", "pcs": "product_uom_unit",
    "no.": "product_uom_unit", "dozens": "product_uom_dozen", "kg": "product_uom_kgm", "g": "product_uom_gram",
    "t": "product_uom_ton", "ton": "product_uom_ton", "m": "product_uom_meter", "cm": "product_uom_cm",
    "mm": "product_uom_millimeter", "km": "product_uom_km", "m²": "product_uom_square_meter",
    "m2": "product_uom_square_meter", "m³": "product_uom_cubic_meter", "m3": "product_uom_cubic_meter",
    "l": "product_uom_litre", "hours": "product_uom_hour", "days": "product_uom_day",
}
SKIP_STATUS = ("skip", "hold", "do not", "don't", "dont", "exclude", "not ready", "pending", "duplicate", "cancel")


# --------------------------------------------------------------------------- #
# Small helpers
# --------------------------------------------------------------------------- #
def text(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return re.sub(r"\s+", " ", str(v)).strip()


def number(v, label: str) -> float | None:
    s = text(v).replace(",", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        raise ValueError(f"{label} '{text(v)}' is not a number")


def yes_no(v, label: str) -> bool | None:
    s = text(v).lower()
    if not s:
        return None
    if s in ("yes", "y", "true", "1", "x", "✓", "✔", "نعم"):
        return True
    if s in ("no", "n", "false", "0", "لا"):
        return False
    raise ValueError(f"{label} '{text(v)}' should be Yes or No")


def norm(s) -> str:
    s = str(s or "").replace("\n", " ").lower()
    s = re.sub(r"[?:*]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def vkey(s) -> str:
    """Attribute value key: case, spaces and inch-mark style don't count ('10 mm' = '10mm', 3'' = 3")."""
    s = str(s or "").lower().replace("''", '"').replace("”", '"').replace("“", '"').replace("″", '"')
    return re.sub(r"\s+", "", s)


def no_paren(s: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"\(.*?\)", " ", s)).strip()


def path_text(s) -> str:
    """'All/Saleable  /Steel' -> 'All / Saleable / Steel'."""
    return " / ".join(p.strip() for p in text(s).split("/") if p.strip())


def path_key(s) -> str:
    return path_text(s).lower()


def m2o_id(v):
    return v[0] if isinstance(v, (list, tuple)) and v else False


def m2o_name(v):
    return v[1] if isinstance(v, (list, tuple)) and v else ""


def fmt(v) -> str:
    if isinstance(v, bool):
        return "Yes" if v else "No"
    if isinstance(v, float):
        return f"{v:,.4f}".rstrip("0").rstrip(".")
    return str(v) if v not in (None, False, "") else "—"


def chunks(seq, n=200):
    seq = list(seq)
    for i in range(0, len(seq), n):
        yield seq[i:i + n]


def split_list(s: str) -> list[str]:
    return [p.strip() for p in re.split(r"[,،\n]", s) if p.strip()]


@dataclass(frozen=True)
class Ref:
    """A record created earlier in the same run (resolved to an id when writing)."""
    kind: str      # categ | tmpl | attr | val
    key: tuple


# --------------------------------------------------------------------------- #
# Reading the workbook
# --------------------------------------------------------------------------- #
def match_columns(cells: list, kind: str) -> dict[int, str]:
    """Column index -> column key for one header row."""
    spec = SPECS[kind]
    out: dict[int, str] = {}
    used: set[str] = set()
    normed = [norm(c) for c in cells]
    for loose in (False, True):           # exact headers first, then without '(...)'
        for i, h in enumerate(normed):
            if not h or i in out:
                continue
            h2 = no_paren(h) if loose else h
            hit = next((k for k, names in spec.items() if k not in used and h2 in names), None)
            if hit is None and kind == "variants":
                m = DYNAMIC.match(h2)
                if m:
                    hit = f"{'attr' if m.group(1) == 'attribute' else 'val'}{m.group(2)}"
                    hit = None if hit in used else hit
            if hit:
                out[i] = hit
                used.add(hit)
    return out


FIELD_NAME = re.compile(r"^([a-z][a-z0-9]*(_[a-z0-9]+)*|column \d+)$", re.I)


def is_field_name_row(rec: dict) -> bool:
    """The row of Odoo technical names under the headers (name, parent_id, default_code ...)."""
    cells = [text(v) for v in rec.values() if text(v)]
    hits = [c for c in cells if FIELD_NAME.match(c) and (c.islower() or c.lower().startswith("column"))]
    return len(cells) >= 3 and len(hits) >= 0.8 * len(cells) and any("_" in c for c in hits)


def merge_continuation_rows(rows: list[tuple[int, dict]]) -> list[tuple[int, dict]]:
    """Products List: a row with only Product Attributes / Attribute Values belongs to the product above."""
    out: list[tuple[int, dict]] = []
    for line, d in rows:
        filled = {k for k, v in d.items() if text(v)}
        if out and filled and filled <= {"attributes", "values"}:
            prev = dict(out[-1][1])
            for k in ("attributes", "values"):
                a, b = text(prev.get(k)), text(d.get(k))
                prev[k] = f"{a}; {b}" if a and b else (a or b)
            out[-1] = (out[-1][0], prev)
            continue
        out.append((line, d))
    return out


@dataclass
class Sheet:
    kind: str
    name: str
    header_row: int                     # Excel row number of the header
    columns: dict[int, str]
    headers: list[str]
    rows: list[tuple[int, dict]]        # (Excel row, {key: raw value})

    @property
    def unknown(self) -> list[str]:
        return [h for i, h in enumerate(self.headers) if h and i not in self.columns]


@dataclass
class Book:
    sheets: dict[str, Sheet] = field(default_factory=dict)
    notes: list[str] = field(default_factory=list)


def read_workbook(data: bytes) -> Book:
    try:
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception:
        hint = (" It looks like an Apple Numbers file with its name changed to .xlsx; in Numbers use "
                "File > Export To > Excel… and upload the exported file.") if b"Index/" in data[:4096] or \
            b".iwa" in data[:4096] else ""
        raise ValueError("This file can't be read as an Excel workbook (.xlsx)." + hint)
    book = Book()
    found: dict[str, tuple[int, Sheet]] = {}
    for ws in wb.worksheets:
        grid = [list(r) for r in ws.iter_rows(values_only=True)]
        best = None
        for r, cells in enumerate(grid[:20]):
            for kind in SPECS:
                cols = match_columns(cells, kind)
                if kind == "categories" and not {"name", "code", "parent"} & set(cols.values()):
                    continue          # e.g. a list of codes and descriptions without categories
                if len(cols) >= MIN_MATCH[kind] and (best is None or len(cols) > best[0]):
                    best = (len(cols), kind, r, cols)
        if not best:
            book.notes.append(f"Sheet '{ws.title}' was not recognised and is ignored.")
            continue
        score, kind, r, cols = best
        rows = []
        for i, cells in enumerate(grid[r + 1:], start=r + 2):
            rec = {key: (cells[c] if c < len(cells) else None) for c, key in cols.items()}
            if any(text(v) for v in rec.values()) and not is_field_name_row(rec):
                rows.append((i, rec))
        sheet = Sheet(kind, ws.title, r + 1, cols, [text(c) for c in grid[r]], rows)
        if kind in found and found[kind][0] >= score:
            book.notes.append(f"Sheet '{ws.title}' looks like another {SHEET_TITLES[kind]} sheet and is ignored "
                              f"(using '{found[kind][1].name}').")
            continue
        if kind in found:
            book.notes.append(f"Sheet '{found[kind][1].name}' is ignored (using '{ws.title}' as {SHEET_TITLES[kind]}).")
        found[kind] = (score, sheet)
    wb.close()
    book.sheets = {k: v[1] for k, v in found.items()}
    for kind, sheet in book.sheets.items():
        missing = [SPECS[kind][k][0].title() for k in REQUIRED.get(kind, []) if k not in sheet.columns.values()]
        if missing:
            book.notes.append(f"Sheet '{sheet.name}' has no column {', '.join(missing)}; it is ignored.")
    book.sheets = {k: s for k, s in book.sheets.items()
                   if all(c in s.columns.values() for c in REQUIRED.get(k, []))}
    if not any(k in book.sheets for k in ("categories", "products", "attributes", "variants")):
        raise ValueError("No Categories, Products List, Attributes or Variants sheet was found. "
                         "Check that each sheet has its header row (e.g. 'Product Name', 'Category Name').")
    return book


# --------------------------------------------------------------------------- #
# Preview items
# --------------------------------------------------------------------------- #
@dataclass
class Item:
    section: str
    line: int
    label: str
    status: str = ""
    message: str = ""
    changes: list[str] = field(default_factory=list)
    vals: dict = field(default_factory=dict)
    rec_id: int | None = None
    data: dict = field(default_factory=dict)
    result: str = ""

    def note(self, msg: str):
        self.message = f"{self.message}; {msg}" if self.message else msg

    def fail(self, msg: str):
        self.status = ERROR
        self.note(msg)

    def settle(self):
        """Final status from what was found."""
        if self.status in (ERROR, SKIP):
            return
        if self.rec_id is None:
            self.status = CREATE
        else:
            self.status = UPDATE if (self.vals or self.data.get("extra_write")) else SAME


@dataclass
class Group:
    """Everything about one product template's attributes and variants."""
    key: str                          # lower-case template name
    name: str
    tmpl: int | Ref | None = None
    line: Item | None = None          # attribute lines item
    variants: list[Item] = field(default_factory=list)
    listed: set = field(default_factory=set)   # combos (frozenset of (attr, val) lower) in the sheet
    wanted: dict = field(default_factory=dict)  # attr lower -> (attr name, {val lower: val name})
    freed: list = field(default_factory=list)   # variant ids archived by this upload (their codes are free)


@dataclass
class Plan:
    book: Book
    env: "Env"
    categories: list[Item] = field(default_factory=list)
    attributes: list[Item] = field(default_factory=list)
    products: list[Item] = field(default_factory=list)
    groups: dict[str, Group] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    archive_unlisted: bool = True
    arabic: bool = False
    replace_attributes: bool = False    # existing products get exactly the file's attribute lines
    done: bool = False

    @property
    def lines(self) -> list[Item]:
        return [g.line for g in self.groups.values() if g.line]

    @property
    def variants(self) -> list[Item]:
        return [v for g in self.groups.values() for v in g.variants]

    def sections(self) -> dict[str, list[Item]]:
        return {"Categories": self.categories, "Attributes": self.attributes, "Products": self.products,
                "Attribute lines": self.lines, "Variants": self.variants}

    def all_items(self) -> list[Item]:
        return [i for items in self.sections().values() for i in items]

    def count(self, status: str, items=None) -> int:
        return sum(1 for i in (items if items is not None else self.all_items()) if i.status == status)

    @property
    def to_write(self) -> int:
        return sum(1 for i in self.all_items() if i.status in WRITE)


# --------------------------------------------------------------------------- #
# What we know about this Odoo database
# --------------------------------------------------------------------------- #
class Env:
    def __init__(self, odoo):
        self.odoo = odoo
        self.version = getattr(odoo, "version", 0)
        self.tf = odoo.fields("product.template")
        self.cf = odoo.fields("product.category")
        self._accounts = self._journals = self._uoms = self._uom_xmlids = None
        self.ar_lang = self._arabic_lang()
        self.custom_fields = self._custom_fields()
        # filled while planning
        self.cat_by_path: dict[str, dict] = {}
        self.sheet_cats: dict[str, Item] = {}
        self.cat_by_code: dict[str, list[dict]] = {}
        self.attr_by_name: dict[str, dict] = {}
        self.val_by_key: dict[tuple, dict] = {}      # (attr lower, val lower) -> value record
        self.sheet_attrs: set[str] = set()
        self.sheet_vals: set[tuple] = set()

    def _custom_fields(self) -> dict[str, str | None]:
        """Odoo field for each extra category column: x_code ..., or a field with the same label and type
        (e.g. made with Studio). None when it doesn't exist yet (it is created on the first write)."""
        out = {}
        for key, (fname, label, ttype, other) in CUSTOM_FIELDS.items():
            if fname in self.cf:
                out[key] = fname
            else:
                labels = {norm(label)} | {norm(o) for o in other}
                out[key] = next((f for f, d in self.cf.items() if f.startswith("x_") and d.get("type") == ttype
                                 and norm(d.get("string")) in labels), None)
        return out

    def _arabic_lang(self) -> str:
        try:
            langs = self.odoo.search_read_all("res.lang", [("code", "like", "ar")], ["code"])
            return langs[0]["code"] if langs else ""
        except Exception:
            return ""

    # selection fields ------------------------------------------------------ #
    def selection(self, fdef: dict, fname: str, raw: str, label: str) -> str:
        sel = [(k, str(l)) for k, l in (fdef.get("selection") or [])]
        keys = [k for k, _ in sel]
        v = norm(raw)
        for k, l in sel:
            if v in (k.lower(), norm(l), no_paren(norm(l))):
                return k
        target = SYNONYMS.get(fname, {}).get(v) or SYNONYMS.get(fname, {}).get(no_paren(v))
        if target == "~periodic":
            target = next((k for k in keys if "periodic" in k or "manual" in k), None)
        if target in keys:
            return target
        hits = [k for k, l in sel if v and (v in norm(l) or v in k.lower())]
        if len(hits) == 1:
            return hits[0]
        raise ValueError(f"{label} '{raw}' is not one of: {', '.join(l for _, l in sel)}")

    def sel_label(self, fdef: dict, key) -> str:
        return next((str(l) for k, l in (fdef.get("selection") or []) if k == key), fmt(key))

    # lookups --------------------------------------------------------------- #
    def account(self, raw: str) -> tuple[int, str]:
        if self._accounts is None:
            self._accounts = (self.odoo.search_read_all("account.account", [], ["id", "code", "name"])
                              if self.odoo.fields("account.account") else [])
        s = raw.strip()
        code = re.split(r"[\s\-–]+", s)[0]
        for test in (lambda a: (a.get("code") or "") == s, lambda a: (a.get("code") or "") == code,
                     lambda a: (a.get("name") or "").lower() == s.lower(),
                     lambda a: f"{a.get('code')} {a.get('name')}".lower() == s.lower()):
            hits = [a for a in self._accounts if test(a)]
            if len(hits) == 1:
                return hits[0]["id"], f"{hits[0]['code']} {hits[0]['name']}"
            if len(hits) > 1:
                raise ValueError(f"Account '{raw}' matches {len(hits)} accounts; use the account code")
        raise ValueError(f"Account '{raw}' is not in the chart of accounts (use the account code)")

    def journal(self, raw: str) -> tuple[int, str]:
        if self._journals is None:
            self._journals = (self.odoo.search_read_all("account.journal", [], ["id", "name", "code"])
                              if self.odoo.fields("account.journal") else [])
        s = raw.strip().lower()
        hits = [j for j in self._journals if (j.get("name") or "").lower() == s or (j.get("code") or "").lower() == s]
        if len(hits) == 1:
            return hits[0]["id"], hits[0]["name"]
        raise ValueError(f"Journal '{raw}' " + ("matches several journals" if hits else "is not in Odoo"))

    def uom(self, raw: str) -> tuple[int, str]:
        if self._uoms is None:
            self._uoms = self.odoo.search_read_all("uom.uom", [], ["id", "name"])
        s = raw.strip().lower()
        hits = [u for u in self._uoms if u["name"].lower() == s]
        if not hits:
            alt = {"unit": "units", "units": "unit(s)", "unit(s)": "units", "pcs": "units", "pc": "units",
                   "piece": "units", "pieces": "units", "kg": "kg", "kgs": "kg", "meter": "m", "meters": "m"}.get(s)
            hits = [u for u in self._uoms if alt and u["name"].lower() == alt]
        if len(hits) == 1:
            return hits[0]["id"], hits[0]["name"]
        # Fall back on Odoo's fixed IDs for standard units (independent of language and spelling).
        xid = UOM_XMLIDS.get(s)
        if xid:
            if self._uom_xmlids is None:
                try:
                    rows = self.odoo.search_read_all("ir.model.data", [("module", "=", "uom"), ("model", "=", "uom.uom")],
                                                     ["name", "res_id"])
                    self._uom_xmlids = {r["name"]: r["res_id"] for r in rows}
                except Exception:
                    self._uom_xmlids = {}
            rid = self._uom_xmlids.get(xid)
            if rid:
                name = next((u["name"] for u in self._uoms if u["id"] == rid), raw)
                return rid, name
        names = ", ".join(sorted(u["name"] for u in self._uoms)[:25]) or "none (check access rights)"
        raise ValueError(f"Unit of measure '{raw}' is not in Odoo (Odoo has: {names})")

    def category(self, raw: str) -> tuple[int | Ref, str]:
        key = path_key(raw)
        if key in self.cat_by_path:
            c = self.cat_by_path[key]
            return c["id"], c["complete_name"]
        if key in self.sheet_cats and self.sheet_cats[key].status != ERROR:
            it = self.sheet_cats[key]
            return (it.rec_id or Ref("categ", (path_key(it.label),))), it.label
        leaf = key.split(" / ")[-1]
        odoo_hits = [c for k, c in self.cat_by_path.items() if k.split(" / ")[-1] == leaf]
        sheet_hits = [k for k, it in self.sheet_cats.items() if k.split(" / ")[-1] == leaf
                      and it.status != ERROR and k not in self.cat_by_path]
        if len(odoo_hits) + len(sheet_hits) == 1:
            if odoo_hits:
                return odoo_hits[0]["id"], odoo_hits[0]["complete_name"]
            it = self.sheet_cats[sheet_hits[0]]
            return (it.rec_id or Ref("categ", (path_key(it.label),))), it.label
        if odoo_hits or sheet_hits:
            raise ValueError(f"Category '{raw}' matches several categories; write the full path (All / ...)")
        raise ValueError(f"Category '{raw}' is not in Odoo or the Categories sheet")

    def attr_known(self, a: str) -> bool:
        return a in self.attr_by_name or a in self.sheet_attrs

    def val_known(self, a: str, v: str) -> bool:
        return (a, v) in self.val_by_key or (a, v) in self.sheet_vals


def diff(item: Item, current: dict | None, fname: str, new, shown: str, label: str, fdef: dict | None = None):
    """Queue fname=new on the item when it differs from Odoo's current value."""
    if current is None:
        item.vals[fname] = new
        item.changes.append(f"{label}: {shown}")
        return
    old = current.get(fname)
    if isinstance(new, Ref):
        changed = True
    elif isinstance(old, (list, tuple)) or (fdef or {}).get("type") == "many2one":
        changed = m2o_id(old) != new
    elif isinstance(new, bool):
        changed = bool(old) != new
    elif isinstance(new, float):
        changed = abs(float(old or 0) - new) > 1e-6
    else:
        changed = (old or "") != (new or "")
    if not changed:
        return
    if isinstance(old, (list, tuple)):
        old_txt = m2o_name(old)
    elif fdef and fdef.get("type") == "selection":
        old_txt = Env.sel_label(None, fdef, old)
    elif fdef and fdef.get("type") == "html":
        old_txt = re.sub(r"<[^>]+>", "", old or "")[:40]
    else:
        old_txt = fmt(old)
    item.vals[fname] = new
    item.changes.append(f"{label}: {old_txt or '—'} → {shown}")


# --------------------------------------------------------------------------- #
# Planning (read-only)
# --------------------------------------------------------------------------- #
def build_plan(odoo, book: Book, archive_unlisted: bool = True, arabic: bool = True,
               replace_attributes: bool = False) -> Plan:
    env = Env(odoo)
    plan = Plan(book, env, archive_unlisted=archive_unlisted, arabic=bool(arabic and env.ar_lang),
                replace_attributes=replace_attributes)
    plan_categories(plan)
    plan_attributes(plan)
    plan_products(plan)
    plan_variants(plan)
    for it in plan.all_items():
        it.settle()
    return plan


def plan_categories(plan: Plan):
    env, sheet = plan.env, plan.book.sheets.get("categories")
    fields = ["id", "name", "complete_name", "parent_id"] + [f for f in CATEG_FIELDS.values() if f in env.cf] \
        + [f for f in env.custom_fields.values() if f]
    cats = env.odoo.search_read_all("product.category", [], fields)
    env.cat_by_path = {path_key(c["complete_name"] or c["name"]): c for c in cats}
    code_f = env.custom_fields.get("code")
    if code_f:
        for c in cats:
            if c.get(code_f):
                env.cat_by_code.setdefault(norm(str(c[code_f])), []).append(c)
    if not sheet:
        return
    if {"code", "parent_code"} & set(sheet.columns.values()):
        plan_categories_coded(plan, sheet, cats)
        return
    items = []
    for line, d in sheet.rows:
        name, parent = path_text(d.get("name")), path_text(d.get("parent"))
        if not name:
            it = Item("Categories", line, "(no name)")
            it.fail("Category Name is empty")
            items.append(it)
            continue
        if " / " in name:                # full path written in the name column
            parts = name.split(" / ")
            if parent and path_key(parent) != " / ".join(parts[:-1]).lower():
                parent = path_text(f"{parent} / {' / '.join(parts[:-1])}")
            elif not parent:
                parent = " / ".join(parts[:-1])
            name = parts[-1]
        full = f"{parent} / {name}" if parent else name
        it = Item("Categories", line, full, data={"name": name, "parent": parent, "raw": d})
        key = path_key(full)
        if key in env.sheet_cats:
            it.fail(f"Same category as row {env.sheet_cats[key].line}")
        else:
            env.sheet_cats[key] = it
        items.append(it)

    items.sort(key=lambda i: (i.label.count(" / "), i.line))
    for it in items:
        if it.status == ERROR:
            continue
        current = env.cat_by_path.get(path_key(it.label))
        parent = it.data["parent"]
        if current:
            it.rec_id = current["id"]
        else:
            it.vals["name"] = it.data["name"]
            it.changes.append("New category")
            if parent:
                pk = path_key(parent)
                if pk in env.cat_by_path:
                    it.vals["parent_id"] = env.cat_by_path[pk]["id"]
                elif pk in env.sheet_cats and env.sheet_cats[pk].status != ERROR:
                    it.vals["parent_id"] = Ref("categ", (pk,))
                else:
                    it.fail(f"Parent category '{parent}' is not in Odoo or earlier in the sheet "
                            "(write it as 'All / ...' with spaces around '/')")
                    continue
        raw = it.data.pop("raw")
        for key, fname in CATEG_FIELDS.items():
            val = text(raw.get(key))
            if not val:
                continue
            label = CATEG_LABELS[key]
            fdef = env.cf.get(fname)
            if not fdef:
                it.note(f"{label} ignored (not in Odoo {env.version or ''})".replace(" )", ")"))
                continue
            try:
                if fdef["type"] == "selection":
                    new = env.selection(fdef, fname, val, label)
                    shown = env.sel_label(fdef, new)
                elif fdef.get("relation") == "account.journal":
                    new, shown = env.journal(val)
                else:
                    new, shown = env.account(val)
            except ValueError as exc:
                # A bad account / journal / method skips that field only; the category is still made,
                # so its sub-categories and products aren't blocked.
                it.note(f"⚠ {label} not set: {exc}")
                continue
            diff(it, current, fname, new, shown, label, fdef)
        custom_vals(env, it, current, raw)
        new_fields_note(it)
    plan.categories = items


def new_fields_note(it: Item):
    keys = it.data.get("needs_fields")
    if keys:
        it.note("new field(s) will be created in Odoo first: "
                + ", ".join(CUSTOM_FIELDS[k][1] for k in CUSTOM_FIELDS if k in keys))


def custom_vals(env: "Env", it: Item, current: dict | None, values: dict):
    """Queue the extra category columns (codes, descriptions, M / S.C. / L. ...) into their custom fields.
    Empty cells are left alone."""
    for key, raw in values.items():
        if key not in CUSTOM_FIELDS or not text(raw):
            continue
        fname, label, ttype, _ = CUSTOM_FIELDS[key]
        fname = env.custom_fields.get(key) or fname
        exists = bool(env.custom_fields.get(key))
        if not exists:
            it.data.setdefault("needs_fields", set()).add(key)
        if ttype == "boolean":
            value = text(raw).lower() in TICKS
            old = bool((current or {}).get(fname)) if exists else None
            shown, old_txt = ("Yes" if value else "No"), ("Yes" if old else "No")
        else:
            value = text(raw)
            old = text((current or {}).get(fname)) if exists else None
            shown, old_txt = value, old
        if current is not None and exists and old == value:
            continue
        it.vals[fname] = value
        it.changes.append(f"{label}: {old_txt} → {shown}" if old_txt and current is not None and exists
                          else f"{label}: {shown}")


def plan_categories_coded(plan: Plan, sheet: "Sheet", cats: list[dict]):
    """Categories sheet with كود البند / كود الأب columns (e.g. the F6 category sheet).

    The tree comes from the codes: a row's parent is the row whose كود البند is its كود الأب. A row with no
    name and no code but a Parent Category and كود الأب is a top-level category (Fixed Assets = 1, Goods = 2).
    Existing categories are matched by code, then by full path, then by name under the same parent
    ('Hand Tools' finds 'F.A. - Hand Tools'), so nothing is created twice.
    """
    env = plan.env
    cf = env.custom_fields
    by_code: dict[str, list[dict]] = {}
    if cf.get("code"):
        for c in cats:
            if text(c.get(cf["code"])):
                by_code.setdefault(text(c[cf["code"]]), []).append(c)
    by_path: dict[str, list[dict]] = {}
    for c in cats:
        by_path.setdefault(path_key(c["complete_name"] or c["name"]), []).append(c)
    children: dict[int, list[dict]] = {}
    for c in cats:
        children.setdefault(m2o_id(c.get("parent_id")) or 0, []).append(c)

    # 1. read the rows
    rows = []
    for line, d in sheet.rows:
        name, parent = text(d.get("name")), path_text(d.get("parent"))
        code, pcode = text(d.get("code")), text(d.get("parent_code"))
        if not name and not code and pcode and parent:      # top level: 'Fixed Assets' with كود الأب 1
            name, code, pcode, parent = parent, pcode, "", ""
        rows.append({"line": line, "name": name, "parent": parent, "code": code, "pcode": pcode, "raw": d})
    row_by_code: dict[str, dict] = {}
    items = []
    for r in rows:
        it = Item("Categories", r["line"], r["name"] or "(no name)")
        r["item"] = it
        if not r["name"]:
            it.fail("Category Name is empty")
        elif r["code"] and r["code"] in row_by_code:
            it.fail(f"كود البند {r['code']} is also on row {row_by_code[r['code']]['line']}")
        elif r["code"]:
            row_by_code[r["code"]] = r
        items.append(it)

    # 2. depth from the codes (parents before children)
    def depth(r, seen=()):
        p = row_by_code.get(r["pcode"])
        if not p or p is r or r["code"] in seen:
            return 0
        return 1 + depth(p, seen + (r["code"],))
    for r in rows:
        r["depth"] = depth(r)
    rows.sort(key=lambda r: (r["depth"], r["line"]))

    # 3. match / plan each row, parents first
    for r in rows:
        it: Item = r["item"]
        if it.status == ERROR:
            continue
        name = r["name"]
        prow = row_by_code.get(r["pcode"]) if r["pcode"] else None
        parent_target = None              # id, Ref, or None (top level)
        if prow is not None:
            pit: Item = prow["item"]
            if pit.status == ERROR:
                it.fail(f"Parent row {prow['line']} has an error")
                continue
            parent_path = pit.label
            parent_target = pit.rec_id or Ref("categ", (path_key(pit.label),))
        elif r["pcode"] and not r["parent"]:
            it.fail(f"No row has كود البند {r['pcode']} (this row's كود الأب)")
            continue
        elif r["parent"]:
            hits = by_path.get(path_key(r["parent"]), [])
            if len(hits) == 1:
                parent_path, parent_target = hits[0]["complete_name"], hits[0]["id"]
            elif path_key(r["parent"]) in env.sheet_cats:
                pit = env.sheet_cats[path_key(r["parent"])]
                parent_path, parent_target = pit.label, pit.rec_id or Ref("categ", (path_key(pit.label),))
            else:
                it.fail(f"Parent category '{r['parent']}' is not in Odoo or the sheet"
                        + (f" ({len(hits)} categories have that name)" if hits else ""))
                continue
        else:
            parent_path = ""
        # a full path written in the name column: keep the last part
        if parent_path and " / " in name and path_key(name).startswith(path_key(parent_path) + " / "):
            name = name.split(" / ")[-1].strip()
        full = f"{parent_path} / {name}" if parent_path else name
        it.label = full
        it.data.update(name=name, parent=parent_path)

        current, how = None, ""
        if r["code"] and len(by_code.get(r["code"], [])) == 1:
            current, how = by_code[r["code"]][0], "code"
        elif r["code"] and len(by_code.get(r["code"], [])) > 1:
            ids = ", ".join(str(c["id"]) for c in by_code[r["code"]])
            it.fail(f"كود البند {r['code']} is on several categories in Odoo (ids {ids})")
            continue
        else:
            hits = by_path.get(path_key(full), [])
            if len(hits) > 1:
                ids = ", ".join(str(c["id"]) for c in hits)
                it.fail(f"{len(hits)} categories in Odoo are called '{full}' (ids {ids}). "
                        "Delete or rename the extra ones, then upload again")
                continue
            if hits:
                current, how = hits[0], "path"
            elif isinstance(parent_target, int) or parent_target is None:
                pid = parent_target or 0
                n = norm(name)
                close = [c for c in children.get(pid, [])      # 'F.A. - Hand Tools' ~ 'Hand Tools'
                         if norm(c["name"]) == n or norm(c["name"]).endswith(" - " + n)
                         or n.endswith(" - " + norm(c["name"]))]
                if len(close) == 1:
                    current, how = close[0], "name"
                elif close:
                    ids = ", ".join(str(c["id"]) for c in close)
                    it.fail(f"Several categories in Odoo could be '{full}' "
                            f"({', '.join(sorted({c['complete_name'] for c in close}))}; ids {ids}). "
                            "Delete or rename the extra ones, then upload again")
                    continue
        key = path_key(full)
        if key in env.sheet_cats:
            it.fail(f"Same category as row {env.sheet_cats[key].line}")
            continue
        env.sheet_cats[key] = it
        if current:
            it.rec_id = current["id"]
            if how == "name":
                it.note(f"Matched the existing category '{current['complete_name']}' (name kept)")
            # keep Odoo's path so sub-categories and products find it
            if path_key(current["complete_name"]) != key:
                env.sheet_cats.setdefault(path_key(current["complete_name"]), it)
            if how == "code" and norm(current["name"]) != norm(name):
                it.note(f"Matched by code; Odoo name '{current['name']}' kept")
            want = parent_target if parent_target is not None else False
            if isinstance(want, Ref) or m2o_id(current.get("parent_id")) != want:
                old = m2o_name(current.get("parent_id")) or "—"
                it.vals["parent_id"] = want
                it.changes.append(f"Parent: {old} → {parent_path or '— (top level)'}")
            it.label = current["complete_name"] if how != "path" else full
        else:
            it.vals["name"] = name
            if parent_target is not None:
                it.vals["parent_id"] = parent_target
            it.changes.append("New category")
        custom_vals(env, it, current, {**r["raw"], "code": r["code"], "parent_code": r["pcode"]})
        new_fields_note(it)
    plan.categories = [r["item"] for r in rows]


def plan_attributes(plan: Plan):
    env, sheet = plan.env, plan.book.sheets.get("attributes")
    odoo = env.odoo
    for a in odoo.search_read_all("product.attribute", [], ["id", "name", "create_variant"]):
        env.attr_by_name.setdefault(a["name"].strip().lower(), a)
    attr_key = {a["id"]: k for k, a in env.attr_by_name.items()}
    for v in odoo.search_read_all("product.attribute.value", [], ["id", "name", "attribute_id", "sequence"]):
        attr = attr_key.get(m2o_id(v["attribute_id"]))
        if attr:
            env.val_by_key.setdefault((attr, vkey(v["name"])), v)
    if not sheet:
        return
    ar_attr, ar_val = {}, {}
    if plan.arabic:
        ctx = {"lang": env.ar_lang}
        ar_attr = {a["id"]: a["name"] for a in odoo.search_read_all("product.attribute", [], ["name"], context=ctx)}
        ar_val = {v["id"]: v["name"] for v in odoo.search_read_all("product.attribute.value", [], ["name"], context=ctx)}

    seen: dict[tuple, int] = {}
    new_attr_rows: set[str] = set()
    for line, d in sheet.rows:
        aname, vname = text(d.get("attribute")), text(d.get("value"))
        it = Item("Attributes", line, f"{aname}: {vname}")
        plan.attributes.append(it)
        if not aname or not vname:
            it.fail("Attribute and Value are both needed")
            continue
        a, v = aname.lower(), vkey(vname)
        if (a, v) in seen:
            it.fail(f"Same value as row {seen[(a, v)]}")
            continue
        seen[(a, v)] = line
        try:
            seq = number(d.get("sequence"), "Sequence")
        except ValueError as exc:
            it.fail(str(exc))
            continue
        it.data.update(attr=a, attr_name=aname, value=v, value_name=vname,
                       attr_ar=text(d.get("attribute_ar")), value_ar=text(d.get("value_ar")))
        env.sheet_attrs.add(a)
        env.sheet_vals.add((a, v))
        attr = env.attr_by_name.get(a)
        if not attr and a not in new_attr_rows:
            new_attr_rows.add(a)
            it.data["create_attr"] = True
            it.changes.append(f"New attribute '{aname}'")
        if attr and attr.get("create_variant") == "no_variant":
            it.note(f"Attribute '{aname}' is set to never create variants in Odoo")
        cur = env.val_by_key.get((a, v))
        if cur:
            it.rec_id = cur["id"]
            if seq is not None and int(seq) != (cur.get("sequence") or 0):
                it.vals["sequence"] = int(seq)
                it.changes.append(f"Sequence: {cur.get('sequence') or 0} → {int(seq)}")
        else:
            it.vals["name"] = vname
            if seq is not None:
                it.vals["sequence"] = int(seq)
            it.changes.append("New value")
        if plan.arabic:
            if it.data["value_ar"] and (not cur or ar_val.get(cur["id"]) != it.data["value_ar"]):
                it.data["extra_write"] = True
                it.changes.append(f"Arabic: {it.data['value_ar']}")
            else:
                it.data["value_ar"] = ""
            if it.data["attr_ar"] and (not attr or ar_attr.get(attr["id"]) != it.data["attr_ar"]):
                it.data["extra_write"] = True
            else:
                it.data["attr_ar"] = ""


def parse_attr_text(attrs: str, values: str) -> dict[str, list[str]]:
    """Products List 'Product Attributes' + 'Attribute Values' -> {attribute: [values]}.

    Accepted:  Color | Red, Blue          Color; Size | Red, Blue; S, M
               (empty) | Color: Red, Blue; Size: S, M
    """
    out: dict[str, list[str]] = {}
    attr_names = [a.strip() for a in re.split(r"[;|\n]", attrs) if a.strip()] if attrs else []
    if len(attr_names) == 1 and "," in attr_names[0] and ";" not in values and ":" not in values:
        attr_names = split_list(attr_names[0])
    groups = [g.strip() for g in re.split(r"[;|\n]", values) if g.strip()] if values else []
    if groups and all(":" in g for g in groups):
        for g in groups:
            a, v = g.split(":", 1)
            out[a.strip()] = split_list(v)
        return out
    if len(attr_names) == 1:
        out[attr_names[0]] = split_list(values) if values else []
    elif attr_names and len(groups) == len(attr_names):
        for a, g in zip(attr_names, groups):
            out[a] = split_list(g)
    elif attr_names:
        raise ValueError("Product Attributes and Attribute Values don't line up; write values as "
                         "'Color: Red, Blue; Size: S, M'")
    elif values:
        raise ValueError("Attribute Values is filled but Product Attributes is empty")
    return out


TEMPLATE_READ = ["id", "name", "default_code", "barcode", "description_sale", "categ_id", "list_price",
                 "standard_price", "uom_id", "uom_po_id", "purchase_ok", "sale_ok", "purchase_method",
                 "invoice_policy", "tracking", "type", "detailed_type", "is_storable", "product_variant_count"]


def plan_products(plan: Plan):
    env, sheet = plan.env, plan.book.sheets.get("products")
    odoo, tf = env.odoo, env.tf
    vsheet = plan.book.sheets.get("variants")
    rows = merge_continuation_rows(sheet.rows) if sheet else []

    # Every reference / barcode / name mentioned anywhere, looked up in one go.
    refs = {text(d.get("ref")) for _, d in rows} | {text(d.get("ref")) for _, d in (vsheet.rows if vsheet else [])}
    refs.discard("")
    barcodes = {text(d.get("barcode")) for _, d in rows} - {""}
    names = {text(d.get("name")) for _, d in rows} | {text(d.get("template")) for _, d in (vsheet.rows if vsheet else [])}
    names.discard("")
    env.pp_by_ref, env.pp_by_barcode = {}, {}
    if refs or barcodes:
        dom = ["|", ("default_code", "in", sorted(refs)), ("barcode", "in", sorted(barcodes))]
        for p in odoo.search_read_all("product.product", dom, ["id", "default_code", "barcode", "product_tmpl_id"]):
            if p.get("default_code"):
                env.pp_by_ref.setdefault(p["default_code"], []).append(p)
            if p.get("barcode"):
                env.pp_by_barcode.setdefault(p["barcode"], []).append(p)
    env.pt_by_name = {}
    for chunk in chunks(sorted(names)):
        for t in odoo.search_read_all("product.template", [("name", "in", chunk)], ["id", "name"]):
            env.pt_by_name.setdefault(t["name"].strip().lower(), []).append(t["id"])

    # Which templates will have several variants (their refs live on the variants).
    multi: set[str] = set()
    if vsheet:
        for _, d in vsheet.rows:
            if any(text(v) for k, v in d.items() if k.startswith("val")) or text(d.get("variant_values")):
                multi.add(text(d.get("template")).lower())

    storable = "is_storable" in tf
    type_field = "detailed_type" if "detailed_type" in tf else "type"
    seen_ref, seen_name = {}, {}
    pending: list[tuple[Item, dict]] = []
    for line, d in rows:
        name, ref, barcode = text(d.get("name")), text(d.get("ref")), text(d.get("barcode"))
        it = Item("Products", line, f"[{ref}] {name}" if ref else name, data={"name": name, "ref": ref})
        plan.products.append(it)
        if not name:
            it.fail("Product Name is empty")
            continue
        if ref and ref in seen_ref:
            it.fail(f"Internal Reference also used on row {seen_ref[ref]}")
            continue
        if name.lower() in seen_name and not ref:
            it.fail(f"Same name as row {seen_name[name.lower()]}; give each an Internal Reference")
            continue
        seen_ref[ref] = line
        seen_name.setdefault(name.lower(), line)

        # find the product in Odoo
        tmpl_ids: set = set()
        if ref and ref in env.pp_by_ref:
            tmpl_ids = {m2o_id(p["product_tmpl_id"]) for p in env.pp_by_ref[ref]}
            how = "Internal Reference"
            by_name = set(env.pt_by_name.get(name.lower(), []))
            if by_name and not (tmpl_ids & by_name):
                # the code is on another product today (codes being renumbered): the product with
                # exactly this name is the one meant, never rename the other one
                tmpl_ids, how = by_name, "name"
            elif len(tmpl_ids) > 1 and len(tmpl_ids & by_name) == 1:
                # the code is on this product and also on another one (whose code is being
                # renumbered): the product with exactly this name is the one meant
                tmpl_ids, how = tmpl_ids & by_name, "name"
        elif barcode and barcode in env.pp_by_barcode:
            tmpl_ids = {m2o_id(p["product_tmpl_id"]) for p in env.pp_by_barcode[barcode]}
            how = "Barcode"
        elif name.lower() in env.pt_by_name:
            tmpl_ids = set(env.pt_by_name[name.lower()])
            how = "name"
        if len(tmpl_ids) > 1:
            it.fail(f"{len(tmpl_ids)} products in Odoo have this {how}; fix them in Odoo or use a unique reference")
            continue
        if tmpl_ids:
            it.rec_id = next(iter(tmpl_ids))
        it.data["multi"] = name.lower() in multi
        try:
            combos = 1
            for vals in parse_attr_text(text(d.get("attributes")), text(d.get("values"))).values():
                combos *= max(len(vals), 1)
            it.data["multi"] = it.data["multi"] or combos > 1
        except ValueError:
            pass                       # reported by product_values()
        pending.append((it, d))

    # Current values of the matched products.
    current: dict[int, dict] = {}
    read_fields = [f for f in TEMPLATE_READ if f in tf]
    ids = sorted({it.rec_id for it, _ in pending if it.rec_id})
    for chunk in chunks(ids):
        for rec in odoo.call("product.template", "read", chunk, fields=read_fields):
            current[rec["id"]] = rec

    # Variant costs of existing multi-variant products (cost is per variant).
    multi_ids = [it.rec_id for it, _ in pending if it.rec_id and
                 (it.data["multi"] or current.get(it.rec_id, {}).get("product_variant_count", 1) > 1)]
    variant_costs: dict[int, set] = {}
    if multi_ids:
        for p in odoo.search_read_all("product.product", [("product_tmpl_id", "in", multi_ids)],
                                      ["product_tmpl_id", "standard_price"]):
            variant_costs.setdefault(m2o_id(p["product_tmpl_id"]), set()).add(round(p["standard_price"] or 0, 6))
    for rec_id, costs in variant_costs.items():
        if rec_id in current:
            current[rec_id]["_variant_costs"] = costs
    if plan.arabic and ids and any(text(d.get("name_ar")) for _, d in pending):
        for chunk in chunks(ids):
            for rec in odoo.call("product.template", "read", chunk, fields=["name"],
                                 context={"lang": env.ar_lang}):
                if rec["id"] in current:
                    current[rec["id"]]["_name_ar"] = rec["name"]

    for it, d in pending:
        cur = current.get(it.rec_id) if it.rec_id else None
        try:
            product_values(plan, it, d, cur, storable, type_field)
        except ValueError as exc:
            it.fail(str(exc))
        if it.status != ERROR and cur is None:
            it.changes.insert(0, "New product")
        if it.status != ERROR and cur and cur.get("product_variant_count", 1) > 1 and not it.data["multi"]:
            it.data["multi"] = True


def product_values(plan: Plan, it: Item, d: dict, cur: dict | None, storable: bool, type_field: str):
    env, tf = plan.env, plan.env.tf
    errors: list[str] = []

    def put(fname, new, shown, label):
        if fname not in tf:
            it.note(f"{label} ignored (the module for it isn't installed)")
            return
        diff(it, cur, fname, new, shown, label, tf[fname])

    def get(key, conv=None, label=""):
        raw = d.get(key)
        try:
            return conv(raw, label) if conv else text(raw)
        except ValueError as exc:
            errors.append(str(exc))
            return None

    name = it.data["name"]
    put("name", name, name, "Name")
    name_ar = get("name_ar")
    if name_ar and plan.arabic and (cur is None or cur.get("_name_ar") != name_ar):
        it.data["name_ar"] = name_ar
        it.data["extra_write"] = True
        it.changes.append(f"Arabic name: {name_ar}")
    desc = get("description")
    if desc:
        put("description_sale", desc, desc[:60], "Sales Description")
    ref, barcode = it.data["ref"], get("barcode")
    if it.data["multi"]:
        if ref or barcode:
            it.note("Internal Reference / Barcode are set per variant (Variants sheet) for multi-variant products")
    else:
        if ref:
            put("default_code", ref, ref, "Internal Reference")
        if barcode:
            other = [p for p in env.pp_by_barcode.get(barcode, []) if m2o_id(p["product_tmpl_id"]) != it.rec_id]
            if other:
                errors.append(f"Barcode {barcode} is already used by another product in Odoo")
            else:
                put("barcode", barcode, barcode, "Barcode")
        if ref:
            other = [p for p in env.pp_by_ref.get(ref, []) if m2o_id(p["product_tmpl_id"]) != it.rec_id]
            if other:
                it.data["ref_others"] = other      # checked once the variants' new codes are known

    # Product type + Track Inventory
    ptype, track = norm(get("type")), get("track", yes_no, "Track Inventory")
    kind = None
    if ptype:
        if ptype in ("storable", "storable product", "stockable", "stockable product", "storable goods"):
            kind = "goods"
            if track is False:
                errors.append("Product Type is Storable but Track Inventory is No")
            track = True
        elif ptype in ("goods", "consumable", "consu", "product", "physical product", "goods (consumable)"):
            kind = "goods"
        elif ptype in ("service", "services"):
            kind = "service"
        elif ptype == "combo":
            kind = "combo"
        else:
            errors.append(f"Product Type '{get('type')}' should be Goods, Service or Combo")
    if kind == "service" and track:
        errors.append("A Service can't have Track Inventory = Yes")
    final_storable = None
    if storable:
        if kind:
            tsel = [k for k, _ in tf["type"].get("selection") or []]
            new = {"goods": "consu", "service": "service", "combo": "combo"}[kind]
            if new not in tsel:
                errors.append(f"Product Type '{get('type')}' is not available in this Odoo")
            else:
                put("type", new, env.sel_label(tf["type"], new), "Product Type")
        if track is not None and kind != "service":
            put("is_storable", track, fmt(track), "Track Inventory")
        final_storable = track if track is not None else bool(cur and cur.get("is_storable"))
    elif kind or track is not None:
        old = (cur or {}).get(type_field)
        base = kind or ("service" if old == "service" else "combo" if old == "combo" else "goods")
        if base == "goods":
            new = "product" if (track or (track is None and old == "product")) else "consu"
        else:
            new = base
        fdef = tf.get(type_field, {})
        if new not in [k for k, _ in fdef.get("selection") or []]:
            errors.append(f"Product Type '{get('type')}' is not available in Odoo {env.version}"
                          + (" (Storable needs the Inventory app)" if new == "product" else ""))
        else:
            put(type_field, new, env.sel_label(fdef, new), "Product Type")
        final_storable = new == "product"

    # Lot / serial tracking
    tracking = get("tracking")
    if tracking:
        if norm(tracking) in ("yes", "y", "true"):
            errors.append("Is this item tracked? should say 'By Lots', 'By Unique Serial Number' or 'No'")
        elif "tracking" not in tf:
            it.note("Tracking ignored (Inventory app not installed)")
        else:
            try:
                tr = env.selection(tf["tracking"], "tracking", tracking, "Is this item tracked?")
                if final_storable is None:
                    final_storable = bool(cur and (cur.get("is_storable") or cur.get("detailed_type") == "product"))
                if tr != "none" and not final_storable:
                    errors.append("Lot / serial tracking needs Track Inventory = Yes")
                else:
                    put("tracking", tr, env.sel_label(tf["tracking"], tr), "Tracking")
            except ValueError as exc:
                errors.append(str(exc))

    categ = get("category")
    ccode = get("categ_code")
    if ccode and env.custom_fields.get("code"):
        hits = env.cat_by_code.get(norm(text(ccode)), [])
        if len(hits) == 1:
            categ = None
            put("categ_id", hits[0]["id"], hits[0]["complete_name"], "Category")
        elif len(hits) > 1:
            categ = None
            errors.append(f"Category Code {text(ccode)} is on several categories "
                          f"(ids {', '.join(str(c['id']) for c in hits)})")
    if categ:
        try:
            cid, shown = env.category(categ)
            put("categ_id", cid, shown, "Category")
        except ValueError as exc:
            errors.append(str(exc))
    price = get("price", number, "Sale Price")
    if price is not None:
        put("list_price", price, fmt(price), "Sale Price")
    cost = get("cost", number, "Cost")
    if cost is not None:
        old = (cur or {}).get("standard_price") or 0.0
        vcosts = (cur or {}).get("_variant_costs")
        if vcosts:                      # multi-variant: every active variant must have this cost
            changed = vcosts != {round(cost, 6)}
            old = max(vcosts, key=lambda c: abs(c - cost))
        else:
            changed = cur is None or abs(old - cost) > 1e-6
        if changed:
            it.data["cost"] = cost
            it.data["extra_write"] = True
            it.changes.append(f"Cost: {fmt(cost)}" if cur is None else f"Cost: {fmt(float(old))} → {fmt(cost)}")

    uom = get("uom")
    uom_id = None
    if uom:
        try:
            uom_id, shown = env.uom(uom)
            put("uom_id", uom_id, shown, "Unit of Measure")
        except ValueError as exc:
            errors.append(str(exc))
    po_uom = get("po_uom")
    if po_uom:
        try:
            po_id, shown = env.uom(po_uom)
            if "uom_po_id" in tf:
                put("uom_po_id", po_id, shown, "Purchase Unit")
            elif po_id != (uom_id or m2o_id((cur or {}).get("uom_id"))):
                it.note(f"Purchase unit '{shown}' not set: Odoo {env.version} keeps it on vendor lines "
                        "(use the Purchase Units app)")
        except ValueError as exc:
            errors.append(str(exc))

    for key, fname, label in (("purchase_ok", "purchase_ok", "Can be Purchased"), ("sale_ok", "sale_ok", "Can be Sold")):
        v = get(key, yes_no, label)
        if v is not None:
            put(fname, v, fmt(v), label)
    for key, fname, label in (("purchase_method", "purchase_method", "Purchase Control Policy"),
                              ("invoice_policy", "invoice_policy", "Sales Invoice Policy")):
        raw = get(key)
        if not raw:
            continue
        if fname not in tf:
            it.note(f"{label} ignored (the module for it isn't installed)")
            continue
        try:
            new = env.selection(tf[fname], fname, raw, label)
            put(fname, new, env.sel_label(tf[fname], new), label)
        except ValueError as exc:
            errors.append(str(exc))

    try:
        attrs = parse_attr_text(text(d.get("attributes")), text(d.get("values")))
    except ValueError as exc:
        errors.append(str(exc))
        attrs = {}
    it.data["attrs"] = attrs
    if cur is None:
        # A brand-new product only needs the name to be created; show it once.
        it.changes = [c for c in it.changes if not c.startswith("Name:")]
    if errors:
        it.fail("; ".join(errors))


def combo_of(d: dict) -> list[tuple[str, str]]:
    pairs = []
    nums = sorted({int(k[4:]) for k in d if k.startswith("attr") and k[4:].isdigit()} |
                  {int(k[3:]) for k in d if k.startswith("val") and k[3:].isdigit()})
    for n in nums:
        a, v = text(d.get(f"attr{n}")), text(d.get(f"val{n}"))
        if a or v:
            if not (a and v):
                raise ValueError(f"Attribute {n} and Value {n} must both be filled")
            pairs.append((a, v))
    if not pairs and text(d.get("variant_values")):
        for part in re.split(r"[;,،\n]", text(d.get("variant_values"))):
            if not part.strip():
                continue
            if ":" not in part:
                raise ValueError(f"Variant Values '{text(d.get('variant_values'))}' should look like 'Color: Red, Size: M'")
            a, v = part.split(":", 1)
            pairs.append((a.strip(), v.strip()))
    return pairs


def plan_variants(plan: Plan):
    env, sheet, odoo = plan.env, plan.book.sheets.get("variants"), plan.env.odoo
    prod_by_name = {it.data["name"].lower(): it for it in plan.products if it.data.get("name")}
    prod_by_ref = {it.data["ref"]: it for it in plan.products if it.data.get("ref")}
    groups: dict[str, Group] = {}

    def group_for(name: str, tref: str = "") -> Group:
        key = name.lower()
        if key not in groups:
            g = Group(key, name)
            p = prod_by_name.get(key) or prod_by_ref.get(tref)
            if p is not None and p.status == ERROR:
                g.tmpl = "error"
            elif p is not None:
                g.tmpl = p.rec_id if p.rec_id else Ref("tmpl", (p.line,))
                g.name = p.data["name"]
            elif len(env.pt_by_name.get(key, [])) == 1:
                g.tmpl = env.pt_by_name[key][0]
            elif len(env.pt_by_name.get(key, [])) > 1:
                g.tmpl = "many"
            groups[key] = g
        return groups[key]

    # attributes typed on the Products List
    for p in plan.products:
        if p.status != ERROR and p.data.get("attrs"):
            g = group_for(p.data["name"])
            for a, vals in p.data["attrs"].items():
                slot = g.wanted.setdefault(a.lower(), (a, {}))
                for v in vals:
                    slot[1].setdefault(vkey(v), v)

    seen_ref: dict[str, str] = {}
    for line, d in (sheet.rows if sheet else []):
        tname, ref = text(d.get("template")), text(d.get("ref"))
        it = Item("Variants", line, "", data={"ref": ref})
        try:
            pairs = combo_of(d)
        except ValueError as exc:
            pairs = []
            it.fail(str(exc))
        it.label = f"{tname}" + (f" ({', '.join(f'{a}: {v}' for a, v in pairs)})" if pairs else "") + \
                   (f" [{ref}]" if ref else "")
        if not tname:
            it.fail("Product Template is empty")
            groups.setdefault("", Group("", "(none)")).variants.append(it)
            continue
        g = group_for(tname, text(d.get("template_ref")))
        g.variants.append(it)
        status = text(d.get("status"))
        if status and any(s in status.lower() for s in SKIP_STATUS):
            it.status, it.message = SKIP, f"Import Status: {status}"
            continue
        if it.status == ERROR:
            continue
        if ref:
            if ref in seen_ref:
                it.fail(f"Variant Internal Reference also used for {seen_ref[ref]}")
                continue
            seen_ref[ref] = it.label
        combo = frozenset((a.lower(), vkey(v)) for a, v in pairs)
        if len(combo) != len(pairs) or len({a for a, _ in combo}) != len(pairs):
            it.fail("The same attribute is listed twice")
            continue
        if combo and combo in g.listed:
            it.fail("Same combination as another row of this template")
            continue
        it.data["combo"] = combo
        if combo:
            g.listed.add(combo)
            for a, v in pairs:
                slot = g.wanted.setdefault(a.lower(), (a, {}))
                slot[1].setdefault(vkey(v), v)
        uom = text(d.get("uom"))
        p = prod_by_name.get(g.key)
        if uom and p is not None and p.status != ERROR:
            sale_uom = text(next((r for l, r in plan.book.sheets["products"].rows if l == p.line), {}).get("uom")) \
                if "products" in plan.book.sheets else ""
            if sale_uom and sale_uom.lower() != uom.lower():
                it.note(f"Unit '{uom}' differs from the Products List unit '{sale_uom}' (the product's unit is used)")

    # Odoo's current attribute lines and variants of existing templates
    tmpl_ids = sorted({g.tmpl for g in groups.values() if isinstance(g.tmpl, int)})
    lines_by_tmpl: dict[int, list[dict]] = {}
    variants_by_tmpl: dict[int, dict] = {}
    archived_by_tmpl: dict[int, dict] = {}
    if tmpl_ids:
        for ln in odoo.search_read_all("product.template.attribute.line", [("product_tmpl_id", "in", tmpl_ids)],
                                       ["id", "product_tmpl_id", "attribute_id", "value_ids"]):
            lines_by_tmpl.setdefault(m2o_id(ln["product_tmpl_id"]), []).append(ln)
        variants_by_tmpl = read_variants(odoo, tmpl_ids)
        try:
            archived_by_tmpl = read_variants(odoo, tmpl_ids, archived=True)
        except Exception:
            archived_by_tmpl = {}
    val_name = {v["id"]: k for k, v in env.val_by_key.items()}       # value id -> (attr, val) lower
    attr_name = {a["id"]: k for k, a in env.attr_by_name.items()}

    for g in groups.values():
        bad = {"error": "its row on the Products List has an error",
               "many": "several products in Odoo have this name",
               None: "it is not on the Products List or in Odoo"}
        if not isinstance(g.tmpl, (int, Ref)):
            for v in g.variants:
                if v.status not in (ERROR, SKIP):
                    v.fail(f"Product template '{g.name}' can't be used: {bad[g.tmpl]}")
            if g.wanted and g.key:
                g.line = Item("Attribute lines", 0, g.name)
                g.line.fail(f"Product template can't be used: {bad[g.tmpl]}")
            continue
        existing_lines = lines_by_tmpl.get(g.tmpl, []) if isinstance(g.tmpl, int) else []
        current_variants = variants_by_tmpl.get(g.tmpl, {}) if isinstance(g.tmpl, int) else {}

        # attribute lines
        if g.wanted:
            li = Item("Attribute lines", min((v.line for v in g.variants), default=0), g.name)
            li.rec_id = g.tmpl if isinstance(g.tmpl, int) else None
            ops, problems = [], []
            have = {attr_name.get(m2o_id(ln["attribute_id"])): ln for ln in existing_lines}
            for a, (aname, vals) in g.wanted.items():
                if not env.attr_known(a):
                    problems.append(f"attribute '{aname}' is not in Odoo or the Attributes sheet")
                    continue
                missing_vals = [vn for vk, vn in vals.items() if not env.val_known(a, vk)]
                if missing_vals:
                    problems.append(f"{aname} value(s) {', '.join(missing_vals)} not in Odoo or the Attributes sheet")
                    continue
                if a in have:
                    present = {val_name.get(i, (None, None))[1] for i in have[a]["value_ids"]}
                    add = [vk for vk in vals if vk not in present]
                    if plan.replace_attributes and present != set(vals):
                        ops.append(("set", have[a]["id"], a, list(vals)))
                        li.changes.append(f"{aname}: now exactly {', '.join(vals.values())}")
                    elif add:
                        ops.append(("add", have[a]["id"], a, add))
                        li.changes.append(f"{aname}: + {', '.join(vals[k] for k in add)}")
                else:
                    ops.append(("new", None, a, list(vals)))
                    li.changes.append(f"New line {aname}: {', '.join(vals.values())}")
            if plan.replace_attributes and not problems:
                for a_key, ln in have.items():
                    if a_key not in g.wanted:
                        ops.append(("del", ln["id"], a_key, []))
                        li.changes.append(f"Remove line {m2o_name(ln['attribute_id'])}")
            if problems:
                li.fail("; ".join(problems))
                for v in g.variants:
                    if v.status not in (ERROR, SKIP) and v.data.get("combo"):
                        v.fail("The template's attribute lines have errors")
            li.data["ops"] = ops
            if ops:
                li.data["extra_write"] = True
                if current_variants and isinstance(g.tmpl, int):
                    li.note("Odoo will regenerate this product's variants")
            # combos Odoo will have after the change
            all_vals: dict[str, set] = {}
            for ln in ([] if plan.replace_attributes else existing_lines):
                a = attr_name.get(m2o_id(ln["attribute_id"]))
                all_vals.setdefault(a, set()).update(val_name.get(i, (None, None))[1] for i in ln["value_ids"])
            for a, (_, vals) in g.wanted.items():
                all_vals.setdefault(a, set()).update(vals)
            multi_attrs = {a: vs for a, vs in all_vals.items() if a and vs}
            total = 1
            for vs in multi_attrs.values():
                total *= len(vs)
            li.data["total"] = total
            if ops or not isinstance(g.tmpl, int):
                unlisted = max(total - len(g.listed), 0)
            else:                       # nothing regenerated: only active variants that aren't listed
                unlisted = sum(1 for c in current_variants if c not in g.listed)
            if g.listed and plan.archive_unlisted:
                g.freed = [p["id"] for c, p in current_variants.items() if c not in g.listed]
            if g.listed and plan.archive_unlisted and unlisted:
                li.data["extra_write"] = True
                li.note(f"{unlisted} combination(s) not in the Variants sheet will be archived")
            elif g.listed and unlisted:
                li.note(f"{unlisted} variant(s) not in the Variants sheet will stay active")
            if total > 1000:
                li.fail(f"{total} variants would be created (Odoo's limit is 1000)")
            g.line = li

        # variant rows
        for v in g.variants:
            if v.status in (ERROR, SKIP):
                continue
            combo, ref = v.data.get("combo"), v.data["ref"]
            if ref:
                others = [p for p in env.pp_by_ref.get(ref, [])
                          if not (isinstance(g.tmpl, int) and m2o_id(p["product_tmpl_id"]) == g.tmpl)]
                if others:
                    v.data["ref_others"] = others      # fine only if those products get another code now
            if not combo:
                p = prod_by_name.get(g.key)
                pref = p.data.get("ref") if p is not None else ""
                if len(current_variants) > 1 or g.listed:
                    v.fail("This template has several variants; fill Attribute / Value for this row")
                    continue
                if pref and ref and pref != ref:
                    v.fail(f"Differs from the Products List Internal Reference '{pref}'")
                    continue
                cur = next(iter(current_variants.values()), None)
                v.rec_id = cur["id"] if cur else None
                if ref and (not cur or (cur.get("default_code") or "") != ref) and not pref:
                    v.data["write_ref"] = True
                    v.data["extra_write"] = True
                    v.changes.append(f"Internal Reference: {(cur or {}).get('default_code') or '—'} → {ref}")
                elif ref and pref:
                    v.note("Internal Reference is set from the Products List")
                if not cur:
                    v.changes.append("Single variant, created with the product")
                continue
            cur = current_variants.get(combo)
            if not cur and isinstance(g.tmpl, int) and combo in archived_by_tmpl.get(g.tmpl, {}):
                cur = archived_by_tmpl[g.tmpl][combo]
                v.data["restore"] = True
                v.data["extra_write"] = True
                v.changes.append("Archived in Odoo: restored")
            v.rec_id = cur["id"] if cur else None
            if not cur:
                v.changes.append("New variant (Odoo creates it from the attribute lines)")
            if ref and (not cur or (cur.get("default_code") or "") != ref):
                v.data["write_ref"] = True
                v.data["extra_write"] = True
                v.changes.append(f"Internal Reference: {(cur or {}).get('default_code') or '—'} → {ref}")

    # A code still on another product is fine when that product gets a different code in this upload
    # (codes moving along, e.g. 06 -> 07 -> 08); otherwise the upload would leave two products with it.
    renamed = {v.rec_id for g in groups.values() for v in g.variants
               if v.status not in (ERROR, SKIP) and v.rec_id and v.data.get("write_ref")}
    renamed |= {i for g in groups.values() if g.line and g.line.status != ERROR for i in g.freed}
    moved_tmpls = {it.rec_id for it in plan.products if it.status not in (ERROR, SKIP) and it.rec_id
                   and "default_code" in it.vals}
    renamed |= {p["id"] for ps in env.pp_by_ref.values() for p in ps if m2o_id(p["product_tmpl_id"]) in moved_tmpls}
    for it in plan.products:
        others = it.data.pop("ref_others", None)
        if not others or it.status in (ERROR, SKIP):
            continue
        if all(p["id"] in renamed for p in others):
            it.note(f"Code taken over from {', '.join(m2o_name(p['product_tmpl_id']) for p in others)}, "
                    "which gets its new code in this upload")
        else:
            it.fail(f"Internal Reference {it.data['ref']} is already used by another product in Odoo")
    for g in groups.values():
        for v in g.variants:
            others = v.data.pop("ref_others", None)
            if not others or v.status in (ERROR, SKIP):
                continue
            if all(p["id"] in renamed for p in others):
                v.note(f"Code taken over from {', '.join(m2o_name(p['product_tmpl_id']) for p in others)}, "
                       "which gets its new code in this upload")
            else:
                v.fail(f"Internal Reference {v.data['ref']} is already used by another product in Odoo")
                v.changes.clear()
    plan.groups = {k: g for k, g in groups.items()}


def read_variants(odoo, tmpl_ids, archived: bool = False) -> dict[int, dict]:
    """template id -> {combo (frozenset of (attr lower, val lower)): product.product record}.
    archived=True: the archived variants instead (Odoo keeps them and doesn't create the combination again)."""
    out: dict[int, dict] = {}
    dom = [("product_tmpl_id", "in", list(tmpl_ids))] + ([("active", "=", False)] if archived else [])
    prods = odoo.search_read_all("product.product", dom,
                                 ["id", "default_code", "product_tmpl_id", "product_template_attribute_value_ids",
                                  "standard_price"])
    ptav_ids = sorted({i for p in prods for i in p["product_template_attribute_value_ids"]})
    ptav = {}
    for chunk in chunks(ptav_ids):
        for r in odoo.call("product.template.attribute.value", "read", chunk, fields=["attribute_id", "name"]):
            ptav[r["id"]] = (m2o_name(r["attribute_id"]).strip().lower(), vkey(r["name"]))
    for p in prods:
        combo = frozenset(ptav[i] for i in p["product_template_attribute_value_ids"] if i in ptav)
        out.setdefault(m2o_id(p["product_tmpl_id"]), {})[combo] = p
    return out


# --------------------------------------------------------------------------- #
# Writing
# --------------------------------------------------------------------------- #
class Missing(Exception):
    pass


CATEGORY_FORM = "product.product_category_form_view"
CATEGORY_LIST = "product.product_category_list_view"


def _view_id(odoo, xmlid: str):
    module, name = xmlid.split(".")
    ref = odoo.search_read_all("ir.model.data", [("module", "=", module), ("name", "=", name),
                                                 ("model", "=", "ir.ui.view")], ["res_id"])
    return ref[0]["res_id"] if ref else None


def ensure_custom_fields(odoo, env: "Env", needed: set[str]) -> str:
    """Create the missing custom category fields in `needed` (x_code, x_description ...), show the new ones on
    the category form (and the code in the list), and give fields this app made earlier their English label.
    Returns an error text ('' when everything worked)."""
    error = ""
    made = []
    missing = [k for k in CUSTOM_FIELDS if k in needed and not env.custom_fields.get(k)]
    try:
        if not missing:
            raise StopIteration
        model = odoo.search_read_all("ir.model", [("model", "=", "product.category")], ["id"])
        if not model:
            raise ValueError("model product.category not found")
        for key in CUSTOM_FIELDS:
            if key not in needed or env.custom_fields.get(key):
                continue
            fname, label, ttype, _ = CUSTOM_FIELDS[key]
            odoo.call("ir.model.fields", "create", {
                "model_id": model[0]["id"], "name": fname, "field_description": label,
                "ttype": ttype, "state": "manual", "store": True, "copied": True})
            env.custom_fields[key] = fname
            made.append(fname)
    except StopIteration:
        pass
    except Exception as exc:
        error = (f"Some new fields could not be created in Odoo ({fault_text(exc)}). Sign in with a user that "
                 "has Administration rights, or create them in Settings > Technical > Models > product.category")
    # labels: fields this app made with an Arabic label get the English one
    for key, (fname, label, _, _) in CUSTOM_FIELDS.items():
        cur = env.cf.get(fname)
        if env.custom_fields.get(key) == fname and cur and norm(cur.get("string")) != norm(label):
            try:
                ids = odoo.search_read_all("ir.model.fields", [("model", "=", "product.category"),
                                                               ("name", "=", fname)], ["id"])
                if ids:
                    odoo.call("ir.model.fields", "write", [ids[0]["id"]], {"field_description": label})
            except Exception:
                pass
    if hasattr(odoo, "_fields"):
        odoo._fields.pop("product.category", None)
    if made:        # show the new fields (a view that fails is just skipped; the data is still saved)
        views = [(CATEGORY_FORM, "form", '<field name="parent_id" position="after">'
                  + "".join(f'<field name="{f}"/>' for f in made) + "</field>")]
        if CUSTOM_FIELDS["code"][0] in made:
            views.append((CATEGORY_LIST, "list", '<field name="display_name" position="before">'
                          f'<field name="{CUSTOM_FIELDS["code"][0]}" optional="show"/></field>'))
        for xmlid, kind, arch in views:
            try:
                vid = _view_id(odoo, xmlid)
                if vid:
                    odoo.call("ir.ui.view", "create", {
                        "name": f"product.category.{kind}.extra.{made[0]}", "model": "product.category",
                        "inherit_id": vid, "mode": "extension", "arch_db": arch})
            except Exception:
                pass
    return error


def apply_plan(odoo, plan: Plan, progress=None) -> None:
    env = plan.env
    ids: dict[Ref, int] = {}
    total = max(plan.to_write, 1)
    done = [0]

    def tick():
        done[0] += 1
        if progress:
            progress(min(done[0], total), total)

    def real(v):
        if isinstance(v, Ref):
            if v not in ids:
                raise Missing("depends on a row that was not written (see its error)")
            return ids[v]
        return v

    def real_vals(vals):
        return {k: real(v) for k, v in vals.items()}

    def run(it: Item, fn):
        try:
            fn()
        except Missing as exc:
            it.result = f"Failed: {exc}"
        except Exception as exc:
            it.result = f"Failed: {fault_text(exc)}"
        tick()

    # 1. categories (parents first); the code fields are created first when needed
    code_error = ""
    if any(it.status in WRITE for it in plan.categories):
        needed = set().union(*[it.data.get("needs_fields") or set() for it in plan.categories
                               if it.status in WRITE])
        code_error = ensure_custom_fields(odoo, env, needed)
    unwritable = {CUSTOM_FIELDS[k][0] for k in CUSTOM_FIELDS if not env.custom_fields.get(k)}
    for it in plan.categories:
        if it.status not in WRITE:
            continue

        def do(it=it):
            vals = {k: v for k, v in it.vals.items() if k not in unwritable}
            if unwritable & set(it.vals):
                it.note(code_error)
            if it.rec_id and not vals:
                raise ValueError(code_error)
            if it.rec_id:
                odoo.call("product.category", "write", [it.rec_id], real_vals(vals))
                it.result = "Updated"
            else:
                it.rec_id = odoo.call("product.category", "create", real_vals(vals))
                it.result = f"Created (id {it.rec_id})"
            if unwritable & set(it.vals):
                it.result += " — codes not saved (see message)"
            ids[Ref("categ", (path_key(it.label),))] = it.rec_id
        run(it, do)

    # 2. attributes and values
    attr_ids = {a: r["id"] for a, r in env.attr_by_name.items()}
    for it in plan.attributes:
        if it.status not in WRITE:
            continue

        def do(it=it):
            a = it.data["attr"]
            if a not in attr_ids:
                attr_ids[a] = odoo.call("product.attribute", "create",
                                        {"name": it.data["attr_name"], "create_variant": "always"})
            if plan.arabic and it.data.get("attr_ar"):
                odoo.call("product.attribute", "write", [attr_ids[a]], {"name": it.data["attr_ar"]},
                          context={"lang": env.ar_lang})
            if it.rec_id:
                if it.vals:
                    odoo.call("product.attribute.value", "write", [it.rec_id], it.vals)
                it.result = "Updated"
            else:
                it.rec_id = odoo.call("product.attribute.value", "create", dict(it.vals, attribute_id=attr_ids[a]))
                it.result = f"Created (id {it.rec_id})"
            env.val_by_key[(a, it.data["value"])] = {"id": it.rec_id}
            if plan.arabic and it.data.get("value_ar"):
                odoo.call("product.attribute.value", "write", [it.rec_id], {"name": it.data["value_ar"]},
                          context={"lang": env.ar_lang})
        run(it, do)

    # 3. products (cost comes later, after variants exist)
    for it in plan.products:
        if it.status not in WRITE:
            continue

        def do(it=it):
            if it.rec_id:
                if it.vals:
                    odoo.call("product.template", "write", [it.rec_id], real_vals(it.vals))
                it.result = "Updated"
            else:
                it.rec_id = odoo.call("product.template", "create", real_vals(it.vals))
                it.result = f"Created (id {it.rec_id})"
            ids[Ref("tmpl", (it.line,))] = it.rec_id
            if it.data.get("name_ar"):
                odoo.call("product.template", "write", [it.rec_id], {"name": it.data["name_ar"]},
                          context={"lang": env.ar_lang})
        run(it, do)

    # 4. attribute lines, variant references, archive unlisted combinations
    for g in plan.groups.values():
        work = [x for x in ([g.line] if g.line else []) + g.variants if x.status in WRITE]
        if not work:
            continue
        try:
            tmpl = real(g.tmpl)
        except Missing as exc:
            for x in work:
                x.result = f"Failed: product {exc}"
                tick()
            continue
        li = g.line
        if li and li.status in WRITE:
            def do_lines(li=li, tmpl=tmpl):
                cmds = []
                for kind, line_id, a, vals in li.data["ops"]:
                    vids = [env.val_by_key[(a, v)]["id"] for v in vals if (a, v) in env.val_by_key]
                    if len(vids) != len(vals):
                        raise Missing("an attribute value was not created")
                    if kind == "new":
                        cmds.append((0, 0, {"attribute_id": attr_ids[a], "value_ids": [(6, 0, vids)]}))
                    elif kind == "del":
                        cmds.append((2, line_id))
                    elif kind == "set":
                        cmds.append((1, line_id, {"value_ids": [(6, 0, vids)]}))
                    else:
                        cmds.append((1, line_id, {"value_ids": [(4, i) for i in vids]}))
                if cmds:
                    odoo.call("product.template", "write", [tmpl], {"attribute_line_ids": cmds})
                li.result = "Updated" if li.rec_id else "Created"
            run(li, do_lines)
            if li.result.startswith("Failed"):
                for v in g.variants:
                    if v.status in WRITE:
                        v.result = "Failed: attribute lines were not written"
                        tick()
                continue
        try:
            current = read_variants(odoo, [tmpl]).get(tmpl, {})
        except Exception as exc:
            for v in g.variants:
                if v.status in WRITE:
                    v.result = f"Failed: {fault_text(exc)}"
                    tick()
            continue
        missing = [v.data["combo"] for v in g.variants if v.status in WRITE and v.data.get("combo")
                   and v.data["combo"] not in current]
        rebuild_note = ""
        if missing:
            # neither active nor archived: ask Odoo to build the template's variants again (rewriting its
            # attribute lines with the same values makes Odoo create the combinations that are missing)
            try:
                archived = read_variants(odoo, [tmpl], archived=True).get(tmpl, {})
                if any(c not in archived for c in missing):
                    lns = odoo.search_read_all("product.template.attribute.line", [("product_tmpl_id", "=", tmpl)],
                                               ["id", "value_ids"])
                    if lns:
                        odoo.call("product.template", "write", [tmpl], {"attribute_line_ids": [
                            (1, ln["id"], {"value_ids": [(4, i) for i in ln["value_ids"]]}) for ln in lns]})
                        current = read_variants(odoo, [tmpl]).get(tmpl, {})
                        rebuild_note = "; asked Odoo to rebuild the variants, it still did not create it"
                    else:
                        rebuild_note = "; the product has no attribute lines in Odoo"
            except Exception as exc:
                rebuild_note = f"; asking Odoo to rebuild the variants failed: {fault_text(exc)}"
        for v in g.variants:
            if v.status not in WRITE:
                continue

            def do_variant(v=v, current=current, rebuild_note=rebuild_note):
                combo = v.data.get("combo")
                rec = current.get(combo) if combo else (next(iter(current.values())) if len(current) == 1 else None)
                if not rec and combo:
                    # Odoo doesn't create a combination again while an archived variant has it: restore that one
                    rec = read_variants(odoo, [tmpl], archived=True).get(tmpl, {}).get(combo)
                    if rec:
                        odoo.call("product.product", "write", [rec["id"]], {"active": True})
                        current[combo] = rec
                if not rec:
                    raise Missing("Odoo did not create this combination (is the attribute set to create variants, "
                                  "or is the combination excluded on the product?)" + rebuild_note)
                v.rec_id = rec["id"]
                if v.data.get("write_ref"):
                    odoo.call("product.product", "write", [rec["id"]], {"default_code": v.data["ref"]})
                v.result = "Updated" if v.status == UPDATE else f"Created (id {rec['id']})"
            run(v, do_variant)
        if g.listed and plan.archive_unlisted:
            extra = [p["id"] for c, p in current.items() if c not in g.listed]
            if extra:
                try:
                    odoo.call("product.product", "write", extra, {"active": False})
                    if li:
                        li.result += f"; archived {len(extra)} unlisted variant(s)"
                except Exception as exc:
                    if li:
                        li.result += f"; archiving failed: {fault_text(exc)}"

    # 5. cost on every variant of the product
    for it in plan.products:
        if it.status not in WRITE or "cost" not in it.data or it.result.startswith("Failed"):
            continue
        try:
            prods = odoo.search_read_all("product.product", [("product_tmpl_id", "=", it.rec_id)],
                                         ["id", "standard_price"])
            todo = [p["id"] for p in prods if abs((p.get("standard_price") or 0) - it.data["cost"]) > 1e-6]
            if todo:
                odoo.call("product.product", "write", todo, {"standard_price": it.data["cost"]})
        except Exception as exc:
            it.result += f"; cost not set: {fault_text(exc)}"
    plan.done = True
    if progress:
        progress(total, total)


# --------------------------------------------------------------------------- #
# Tables for the screen and the result file
# --------------------------------------------------------------------------- #
def frame(items: list[Item], with_result: bool = False) -> pd.DataFrame:
    rows = []
    for i in items:
        r = {"Row": i.line or "", "Status": i.status, "Record": i.label,
             "Changes": "; ".join(i.changes), "Message": i.message}
        if with_result:
            r["Result"] = i.result
        rows.append(r)
    cols = ["Row", "Status", "Record", "Changes", "Message"] + (["Result"] if with_result else [])
    return pd.DataFrame(rows, columns=cols)


def findings_frame(book: Book) -> pd.DataFrame | None:
    sheet = book.sheets.get("findings")
    if not sheet:
        return None
    heads = {k: sheet.headers[i] for i, k in sheet.columns.items()}
    return pd.DataFrame([{heads[k]: text(v) for k, v in d.items()} for _, d in sheet.rows])


def results_bytes(plan: Plan) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, items in plan.sections().items():
            if items:
                frame(items, with_result=plan.done).to_excel(xw, sheet_name=name[:31], index=False)
        if not any(plan.sections().values()):
            pd.DataFrame({"Result": ["Nothing in the file"]}).to_excel(xw, sheet_name="Result", index=False)
        for ws in xw.book.worksheets:
            for col, w in zip("ABCDEF", (7, 11, 40, 70, 60, 40)):
                ws.column_dimensions[col].width = w
            ws.freeze_panes = "A2"
    return buf.getvalue()

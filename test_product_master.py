"""Offline tests with a fake Odoo 16 and 19.  Run:  python test_product_master.py"""

import io
import itertools

from openpyxl import Workbook

import product_master as core

SEL = {
    "property_cost_method": [("standard", "Standard Price"), ("fifo", "First In First Out (FIFO)"),
                             ("average", "Average Cost (AVCO)")],
    "property_valuation": [("manual_periodic", "Manual"), ("real_time", "Automated")],
    "purchase_method": [("purchase", "On ordered quantities"), ("receive", "On received quantities")],
    "invoice_policy": [("order", "Ordered quantities"), ("delivery", "Delivered quantities")],
    "tracking": [("serial", "By Unique Serial Number"), ("lot", "By Lots"), ("none", "By Quantity")],
}
M2O = {"categ_id": "product.category", "parent_id": "product.category", "uom_id": "uom.uom", "uom_po_id": "uom.uom",
       "attribute_id": "product.attribute", "product_tmpl_id": "product.template",
       "property_account_income_categ_id": "account.account", "property_account_expense_categ_id": "account.account",
       "property_stock_valuation_account_id": "account.account", "property_stock_journal": "account.journal"}


def match(rec, dom):
    def term(t):
        f, op, v = t
        val = rec.get(f)
        if isinstance(val, list) and f not in ("value_ids", "product_template_attribute_value_ids"):
            val = val[0] if val else False
        if op == "=":
            return val == v
        if op == "in":
            return val in v
        if op == "like":
            return isinstance(val, str) and v in val
        raise NotImplementedError(op)

    def ev(i):
        if dom[i] == "|":
            a, i = ev(i + 1)
            b, i = ev(i)
            return a or b, i
        return term(dom[i]), i + 1

    i, ok = 0, True
    while i < len(dom):
        r, i = ev(i)
        ok = ok and r
    return ok


class FakeOdoo:
    def __init__(self, version=19):
        self.version = version
        self.next_id = 1000
        self.db = {
            "res.lang": [{"id": 1, "code": "ar_001"}],
            "uom.uom": [{"id": 1, "name": "Units"}, {"id": 2, "name": "kg"}, {"id": 3, "name": "m"}],
            "account.account": [{"id": 11, "code": "400100", "name": "Sales"},
                                {"id": 12, "code": "500100", "name": "Cost of goods"},
                                {"id": 13, "code": "110300", "name": "Stock Valuation"}],
            "account.journal": [{"id": 21, "name": "Inventory Valuation", "code": "STJ"}],
            "product.category": [{"id": 1, "name": "All", "complete_name": "All", "parent_id": False,
                                  "property_cost_method": "standard", "property_valuation": "manual_periodic",
                                  "property_account_income_categ_id": False,
                                  "property_account_expense_categ_id": False,
                                  "property_stock_valuation_account_id": False, "property_stock_journal": False}],
            "product.attribute": [{"id": 31, "name": "Size", "create_variant": "always"}],
            "product.attribute.value": [{"id": 41, "name": "100mm", "attribute_id": [31, "Size"], "sequence": 1}],
            "product.template": [],
            "product.product": [],
            "product.template.attribute.line": [],
            "product.template.attribute.value": [],
            "ir.model": [{"id": 77, "model": "product.category"}],
            "ir.model.fields": [],
            "ir.ui.view": [],
            "ir.model.data": [{"id": 9, "module": "product", "name": "product_category_form_view",
                               "model": "ir.ui.view", "res_id": 500}],
        }
        self.custom_fields = {}
        self.ar_names = {}
        # an existing simple product
        self._create_template({"name": "Cement", "default_code": "CEM-01", "list_price": 100.0,
                               "uom_id": 2, "categ_id": 1, "standard_price": 70.0})

    # ---------------------------------------------------------------- fields
    def fields(self, model):
        def f(name, typ="char", **kw):
            return name, dict(type=typ, string=name, **kw)
        if model == "product.template":
            out = dict([f("name"), f("default_code"), f("barcode"), f("description_sale", "text"),
                        f("categ_id", "many2one", relation="product.category"), f("list_price", "float"),
                        f("standard_price", "float"), f("uom_id", "many2one", relation="uom.uom"),
                        f("purchase_ok", "boolean"), f("sale_ok", "boolean"),
                        f("purchase_method", "selection", selection=SEL["purchase_method"]),
                        f("invoice_policy", "selection", selection=SEL["invoice_policy"]),
                        f("tracking", "selection", selection=SEL["tracking"]),
                        f("product_variant_count", "integer")])
            if self.version >= 18:
                out.update([f("type", "selection", selection=[("consu", "Goods"), ("service", "Service"),
                                                               ("combo", "Combo")]), f("is_storable", "boolean")])
            else:
                out.update([f("uom_po_id", "many2one", relation="uom.uom"),
                            f("type", "selection", selection=[("consu", "Consumable"), ("service", "Service"),
                                                               ("product", "Storable Product")]),
                            f("detailed_type", "selection", selection=[("consu", "Consumable"), ("service", "Service"),
                                                                        ("product", "Storable Product")])])
            return out
        if model == "product.category":
            out = dict([f("name"), f("complete_name"), f("parent_id", "many2one", relation="product.category")])
            for k in ("property_cost_method", "property_valuation"):
                out[k] = {"type": "selection", "string": k, "selection": SEL[k]}
            for k in ("property_account_income_categ_id", "property_account_expense_categ_id",
                      "property_stock_valuation_account_id"):
                out[k] = {"type": "many2one", "string": k, "relation": "account.account"}
            out["property_stock_journal"] = {"type": "many2one", "string": "j", "relation": "account.journal"}
            out.update(self.custom_fields)
            return out
        return {"x": {}} if model in self.db else {}

    # ---------------------------------------------------------------- helpers
    def _id(self):
        self.next_id += 1
        return self.next_id

    def _name(self, model, rid):
        rec = next(r for r in self.db[model] if r["id"] == rid)
        return rec.get("complete_name") or rec["name"]

    def _norm(self, model, vals):
        out = {}
        for k, v in vals.items():
            if k in M2O and isinstance(v, int) and not isinstance(v, bool):
                out[k] = [v, self._name(M2O[k], v)]
            else:
                out[k] = v
        return out

    def _create_template(self, vals):
        vals = dict(vals)
        tid = self._id()
        variant = {"id": self._id(), "product_tmpl_id": [tid, vals["name"]], "active": True,
                   "default_code": vals.pop("default_code", False), "barcode": vals.pop("barcode", False),
                   "standard_price": vals.pop("standard_price", 0.0), "product_template_attribute_value_ids": []}
        lines = vals.pop("attribute_line_ids", [])
        rec = {"id": tid, "attribute_line_ids": [], "categ_id": [1, "All"], "uom_id": [1, "Units"],
               "purchase_ok": True, "sale_ok": True, "type": "consu", "is_storable": False, "detailed_type": "consu",
               "tracking": "none", "list_price": 1.0, "description_sale": False}
        rec.update(self._norm("product.template", vals))
        if self.version < 18 and "detailed_type" in vals:
            rec["type"] = vals["detailed_type"]
        self.db["product.template"].append(rec)
        self.db["product.product"].append(variant)
        if lines:
            self._lines(rec, lines)
        return tid

    def _lines(self, tmpl, cmds):
        for cmd in cmds:
            if cmd[0] == 0:
                lid = self._id()
                vids = cmd[2]["value_ids"][0][2]
                self.db["product.template.attribute.line"].append(
                    {"id": lid, "product_tmpl_id": [tmpl["id"], tmpl["name"]],
                     "attribute_id": self._norm("x", {"attribute_id": cmd[2]["attribute_id"]})["attribute_id"],
                     "value_ids": list(vids)})
            elif cmd[0] == 1:
                ln = next(l for l in self.db["product.template.attribute.line"] if l["id"] == cmd[1])
                for c in cmd[2]["value_ids"]:
                    if c[0] == 6:
                        ln["value_ids"] = list(c[2])
                    elif c[1] not in ln["value_ids"]:
                        ln["value_ids"].append(c[1])
            elif cmd[0] == 2:
                self.db["product.template.attribute.line"] = [
                    l for l in self.db["product.template.attribute.line"] if l["id"] != cmd[1]]
        self._regen(tmpl)

    def _ptav(self, tmpl_id, vid):
        for p in self.db["product.template.attribute.value"]:
            if p["product_tmpl_id"] == tmpl_id and p["value_id"] == vid:
                return p["id"]
        val = next(v for v in self.db["product.attribute.value"] if v["id"] == vid)
        pid = self._id()
        self.db["product.template.attribute.value"].append(
            {"id": pid, "product_tmpl_id": tmpl_id, "value_id": vid, "attribute_id": val["attribute_id"],
             "name": val["name"]})
        return pid

    def _regen(self, tmpl):
        lines = [l for l in self.db["product.template.attribute.line"] if l["product_tmpl_id"][0] == tmpl["id"]]
        combos = [frozenset(self._ptav(tmpl["id"], v) for v in c)
                  for c in itertools.product(*[l["value_ids"] for l in lines])]
        variants = [p for p in self.db["product.product"] if p["product_tmpl_id"][0] == tmpl["id"]]
        have = {frozenset(p["product_template_attribute_value_ids"]): p for p in variants}
        bare = [p for p in variants if not p["product_template_attribute_value_ids"] and p["active"]]
        for c in combos:
            if c in have:
                have[c]["active"] = True        # Odoo restores the archived variant of a valid combination
                continue
            if bare:
                p = bare.pop()
                p["product_template_attribute_value_ids"] = sorted(c)
            else:
                self.db["product.product"].append(
                    {"id": self._id(), "product_tmpl_id": [tmpl["id"], tmpl["name"]], "active": True,
                     "default_code": False, "barcode": False, "standard_price": 0.0,
                     "product_template_attribute_value_ids": sorted(c)})
        for p in bare:
            p["active"] = False
        valid = set(combos)
        for p in variants:              # like Odoo: variants of combinations that no longer exist are archived
            if p["product_template_attribute_value_ids"] and frozenset(p["product_template_attribute_value_ids"]) not in valid:
                p["active"] = False

    def _computed(self, model, rec):
        rec = dict(rec)
        if model == "product.template":
            vs = [p for p in self.db["product.product"] if p["product_tmpl_id"][0] == rec["id"] and p["active"]]
            rec["product_variant_count"] = len(vs)
            rec["default_code"] = vs[0]["default_code"] if len(vs) == 1 else False
            rec["barcode"] = vs[0]["barcode"] if len(vs) == 1 else False
            rec["standard_price"] = vs[0]["standard_price"] if len(vs) == 1 else 0.0
        if model == "product.category":
            rec["complete_name"] = rec.get("complete_name") or rec["name"]
        return rec

    # ---------------------------------------------------------------- API
    def search_read_all(self, model, domain, fields, order="id", context=None):
        out = []
        for r in self.db[model]:
            r2 = self._computed(model, r)
            if model == "product.product" and not r2.get("active", True) \
                    and not any(isinstance(t, (tuple, list)) and t[0] == "active" for t in domain):
                continue
            if match(r2, domain):
                if context and context.get("lang") and (model, r["id"]) in self.ar_names:
                    r2["name"] = self.ar_names[(model, r["id"])]
                out.append({k: r2.get(k, False) for k in set(fields) | {"id"}})
        return out

    def call(self, model, method, *args, **kw):
        if method == "read":
            return [{k: self._computed(model, r).get(k, False) for k in kw["fields"] + ["id"]}
                    for r in self.db[model] if r["id"] in args[0]]
        if method == "create":
            vals = args[0]
            if model == "product.template":
                return self._create_template(vals)
            if model == "ir.model.fields":
                assert vals["name"].startswith("x_") and vals["ttype"] in ("char", "boolean")
                self.custom_fields[vals["name"]] = {"type": vals["ttype"], "string": vals["field_description"]}
                vals = dict(vals, model="product.category")
            rec = {"id": self._id(), **self._norm(model, vals)}
            if model == "product.category":
                parent = rec.get("parent_id")
                rec["complete_name"] = f"{parent[1]} / {rec['name']}" if parent else rec["name"]
                for k in self.fields(model):
                    rec.setdefault(k, False)
            self.db[model].append(rec)
            return rec["id"]
        if method == "write":
            ids, vals = args
            if kw.get("context", {}).get("lang"):
                for i in ids:
                    self.ar_names[(model, i)] = vals["name"]
                return True
            for r in self.db[model]:
                if r["id"] not in ids:
                    continue
                if model == "ir.model.fields" and "field_description" in vals:
                    self.custom_fields[r["name"]]["string"] = vals["field_description"]
                if model == "product.template":
                    vals = dict(vals)
                    lines = vals.pop("attribute_line_ids", None)
                    vs = [p for p in self.db["product.product"] if p["product_tmpl_id"][0] == r["id"]]
                    for k in ("default_code", "barcode", "standard_price"):
                        if k in vals:
                            v = vals.pop(k)
                            if len(vs) == 1:
                                vs[0][k] = v
                    r.update(self._norm(model, vals))
                    if lines:
                        self._lines(r, lines)
                else:
                    r.update(self._norm(model, vals))
            return True
        raise NotImplementedError(method)


# --------------------------------------------------------------------------- #
def workbook() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Product Categories"
    ws.append(["Name of the Category", "The name of the category that it will fall under", "How valued", "", "", "", "", ""])
    ws.append(["Category Name", "Parent Category", "Costing Method", "Inventory Valuation Method", "Income Account",
               "Expense Account", "Stock Valuation Account", "Stock Journal"])
    ws.append(["Chillers", "All / HVAC", "First In First Out (FIFO)", "Automated", "400100", "500100 Cost of goods",
               "110300", "Inventory Valuation"])
    ws.append(["HVAC", "All", "Average Cost (AVCO)", "Automated", "400100", "500100", "110300", "Inventory Valuation"])
    ws.append(["Broken", "All / Nowhere", "FIFO", "", "", "", "", ""])
    ws.append(["Pipes", "All", "Wrong method", "", "999999", "", "", ""])

    ws = wb.create_sheet("Products List")
    ws.append(["Product Name", "Product Description", "Internal Reference", "Product Barcode", "Product Type",
               "Product Attributes", "Attributes Values", "Track Inventory", "Is this item tracked ?",
               "Product Category", "Sale Price", "Cost", "Sale Unit of Measure", "Purchase Unit of Measure",
               "Can this item be purchased", "Can this item be sold", "Purchase Control Policy",
               "Sales Invoice Policy"])
    ws.append(["Chiller unit", "Air-cooled chiller", 2499230101, "622100", "Goods", "", "", "Yes", "By Lots",
               "All / HVAC / Chillers", 1000, 800, "Units", "Units", "Yes", "Yes", "On received quantities",
               "Delivered quantities"])
    ws.append(["Duct pipe", "", "", "", "Goods", "Size; Material", "100mm, 200mm; Steel, Galv", "Yes", "No",
               "Chillers", 50, 30, "m", "m", "Yes", "No", "On ordered quantities", "Ordered quantities"])
    ws.append(["Installation", "", "SRV-1", "", "Service", "", "", "", "", "All", 500, "", "Units", "", "No", "Yes",
               "", "Ordered quantities"])
    ws.append(["Cement", "", "CEM-01", "", "", "", "", "", "", "", 120, "", "", "", "", "", "", ""])
    ws.append(["Bad unit", "", "BAD-1", "", "Goods", "", "", "No", "By Lots", "All", 1, "", "Boxes", "", "", "", "", ""])

    ws = wb.create_sheet("Attributes")
    ws.append(["Odoo Attribute", "Odoo Value", "Sequence", "Source Attr Code", "Source Attribute Name",
               "Source Value Code", "Source Value (as received)", "Attribute (Arabic)", "Value (Arabic)",
               "Used by Templates"])
    ws.append(["Size", "100mm", 1, "S", "size", "1", "100 mm", "المقاس", "100 مم", 1])
    ws.append(["Size", "200mm", 2, "S", "size", "2", "200 mm", "المقاس", "200 مم", 1])
    ws.append(["Material", "Steel", 1, "M", "mat", "1", "steel", "الخامة", "حديد", 1])
    ws.append(["Material", "Galv", 2, "M", "mat", "2", "galv", "الخامة", "مجلفن", 1])

    ws = wb.create_sheet("Variants")
    ws.append(["Template Ref", "Product Template (name on Products List)", "Variant Internal Reference (default_code)",
               "Source Item Name", "Attribute 1", "Value 1", "Attribute 2", "Value 2", "Attribute 3", "Value 3",
               "Variant Values (Odoo format)", "Unit of Measure", "Import Status", "Notes", "Items under Template",
               "Source Row (Mech File)"])
    ws.append(["HVA-001", "Chiller unit", 2499230101, "Chiller unit", "", "", "", "", "", "", "", "Units",
               "Ready (single-variant)", "Internal Reference also set on Products List", 1, 3])
    ws.append(["HVA-002", "Duct pipe", "DP-100-S", "", "Size", "100mm", "Material", "Steel", "", "", "", "m", "Ready", "", 3, 4])
    ws.append(["HVA-002", "Duct pipe", "DP-200-S", "", "Size", "200mm", "Material", "Steel", "", "", "", "m", "Ready", "", 3, 5])
    ws.append(["HVA-002", "Duct pipe", "DP-100-G", "", "", "", "", "", "", "", "Size: 100mm, Material: Galv", "m", "Ready", "", 3, 6])
    ws.append(["HVA-002", "Duct pipe", "DP-XX", "", "Size", "300mm", "", "", "", "", "", "m", "On hold - duplicate", "", 3, 7])

    ws = wb.create_sheet("Data Review")
    ws.append(["#", "Severity", "Area", "Ref / Code", "Item", "Finding", "Action Taken / Required"])
    ws.append([1, "High", "Variants", "HVA-002", "Duct pipe", "Row 7 duplicates row 4", "Put on hold"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def by_label(items, text):
    hits = [i for i in items if text in i.label]
    assert len(hits) == 1, (text, [i.label for i in items])
    return hits[0]


def run(version):
    odoo = FakeOdoo(version)
    book = core.read_workbook(workbook())
    assert set(book.sheets) == {"categories", "products", "attributes", "variants", "findings"}, book.sheets.keys()
    assert book.sheets["categories"].header_row == 2
    plan = core.build_plan(odoo, book, archive_unlisted=True, arabic=True)

    cats = {i.label: i for i in plan.categories}
    assert cats["All / HVAC"].status == core.CREATE, cats["All / HVAC"]
    assert cats["All / HVAC / Chillers"].status == core.CREATE, cats["All / HVAC / Chillers"]
    assert [i.label for i in plan.categories][:2] == ["All / HVAC", "All / Pipes"]   # parents first
    assert cats["All / Nowhere / Broken"].status == core.ERROR
    assert cats["All / Pipes"].status == core.CREATE and "Wrong method" in cats["All / Pipes"].message
    assert "property_cost_method" not in cats["All / Pipes"].vals
    assert cats["All / HVAC / Chillers"].vals["property_cost_method"] == "fifo"
    assert cats["All / HVAC / Chillers"].vals["property_account_expense_categ_id"] == 12

    assert by_label(plan.attributes, "Size: 100mm").status == core.UPDATE        # Arabic name added
    assert by_label(plan.attributes, "Material: Steel").status == core.CREATE

    chiller = by_label(plan.products, "Chiller unit")
    duct = by_label(plan.products, "Duct pipe")
    cement = by_label(plan.products, "Cement")
    assert chiller.status == core.CREATE, chiller
    assert duct.status == core.CREATE and duct.data["multi"], duct
    assert "default_code" not in duct.vals
    assert cement.status == core.UPDATE and cement.vals == {"list_price": 120.0}, cement
    bad = by_label(plan.products, "Bad unit")
    assert bad.status == core.ERROR and "Boxes" in bad.message and "Track Inventory" in bad.message, bad.message
    if version >= 18:
        assert chiller.vals["type"] == "consu" and chiller.vals["is_storable"] is True
        assert "uom_po_id" not in chiller.vals
    else:
        assert chiller.vals["detailed_type"] == "product" and chiller.vals["uom_po_id"] == 1
    assert chiller.vals["tracking"] == "lot" and chiller.vals["purchase_method"] == "receive"
    assert isinstance(chiller.vals["categ_id"], core.Ref)
    srv = by_label(plan.products, "Installation")
    assert srv.status == core.CREATE and srv.vals[("type" if version >= 18 else "detailed_type")] == "service"

    g = plan.groups["duct pipe"]
    assert g.line.status == core.CREATE and "archived" in g.line.message, g.line
    statuses = sorted(v.status for v in g.variants)
    assert statuses == [core.CREATE] * 3 + [core.SKIP], statuses
    single = plan.groups["chiller unit"].variants[0]
    assert single.status == core.CREATE and "Products List" in single.message, single

    core.apply_plan(odoo, plan)
    failed = [(i.section, i.label, i.result) for i in plan.all_items() if i.result.startswith("Failed")]
    assert not failed, failed

    cat = next(c for c in odoo.db["product.category"] if c["name"] == "Chillers")
    assert cat["complete_name"] == "All / HVAC / Chillers" and cat["property_valuation"] == "real_time"
    tmpl = next(t for t in odoo.db["product.template"] if t["name"] == "Duct pipe")
    active = [p for p in odoo.db["product.product"] if p["product_tmpl_id"][0] == tmpl["id"] and p["active"]]
    assert sorted(p["default_code"] for p in active) == ["DP-100-G", "DP-100-S", "DP-200-S"], active
    assert all(p["standard_price"] == 30 for p in active)
    ch = next(t for t in odoo.db["product.template"] if t["name"] == "Chiller unit")
    ch_v = next(p for p in odoo.db["product.product"] if p["product_tmpl_id"][0] == ch["id"])
    assert ch_v["default_code"] == "2499230101" and ch_v["standard_price"] == 800
    assert ch["categ_id"][0] == cat["id"]
    assert odoo.ar_names[("product.attribute.value", 41)] == "100 مم"
    assert core.results_bytes(plan)[:2] == b"PK"

    # Uploading the same file again changes nothing.
    again = core.build_plan(odoo, core.read_workbook(workbook()), archive_unlisted=True, arabic=True)
    changes = [(i.section, i.label, i.changes) for i in again.all_items() if i.status in core.WRITE]
    assert not changes, changes
    print(f"Odoo {version}: ok  ({plan.to_write} writes planned, second upload: no changes)")


def test_units_by_xmlid():
    """Units whose names come back translated are still found through their fixed XML IDs."""
    odoo = FakeOdoo(19)
    odoo.db["uom.uom"] = [{"id": 1, "name": "وحدات"}, {"id": 2, "name": "كجم"}, {"id": 3, "name": "م"}]
    odoo.db["ir.model.data"] = [{"id": 1, "module": "uom", "model": "uom.uom", "name": "product_uom_unit", "res_id": 1},
                                {"id": 2, "module": "uom", "model": "uom.uom", "name": "product_uom_kgm", "res_id": 2},
                                {"id": 3, "module": "uom", "model": "uom.uom", "name": "product_uom_meter", "res_id": 3}]
    env = core.Env(odoo)
    assert env.uom("Units")[0] == 1 and env.uom("kg")[0] == 2 and env.uom("m")[0] == 3
    try:
        env.uom("Boxes")
        raise AssertionError("Boxes should not match")
    except ValueError as exc:
        assert "Odoo has:" in str(exc)
    print("units by XML ID: ok")


def f6_workbook() -> bytes:
    """Like the F6 category sheet: كود الأب / كود البند columns, parent given by its own name only."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Prouduct Gategory-PG-Cood-F6"
    ws.append(["كود الأب", "كود البند", "Control Code", "Parent Category", "Category Name", "Product Category",
               "Description", "Arabic Description / الوصف بالعربي", "M", "S.C.", "CSI Division Title"])
    rows = [
        (1, None, None, "Fixed Assets", None, "Fixed Assets"),
        (1, 101, None, "Fixed Assets", "Hand Tools", "F.A. / Hand Tools"),
        (1, 105, None, "Fixed Assets", "A / C", "F.A. / A / C"),
        (2, None, None, "Goods", None, "Goods"),
        (2, 22, None, "Goods", "Civil", "Goods / Civil"),
        (22, 2203, None, "Civil", "Concrete", "Goods / Civil / Concrete"),
        (2203, 220301, "03-01", "Concrete", "Concrete Reinforcement RC", "Goods / Civil / Concrete / Concrete Reinforcement RC",
         "Concrete Reinforcement RC", "أعمال الخرسانة المسلحة", "√", "√", "Concrete"),
        (22, 2299, None, "Civil", "Civil - Direct Cost", "Goods / Civil / Direct Cost"),
        (2, 24, None, "Goods", "Mechanical", "Goods / Mechanical"),
        (24, 2423, None, "Mechanical", "HVAC", "Mechanical / HVAC"),
        (2423, 242305, "23-05", "HVAC", "HVAC Piping (Chilled / Condenser Water) & Insulation", "Mechanical / HVAC / ..."),
        (21, 210202, "02-02", "General Preliminaries", "Goods / General Preliminaries / Maintenance Works", "x"),
        (2, 21, None, "Goods", "General Preliminaries", "Goods / General Preliminaries"),
        (9, None, None, "Service - Items", None, "Service - Items"),
        (9, 9201, None, "Service - Items", "Srv - Excavation & Backfill", None),
        (77, 7701, None, "Nowhere", "Orphan", None),
    ]
    for r in rows:
        ws.append(list(r))
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def add_cat(odoo, name, parent=None, **extra):
    rid = odoo._id()
    p = next(c for c in odoo.db["product.category"] if c["id"] == parent) if parent else None
    odoo.db["product.category"].append({"id": rid, "name": name, "parent_id": [p["id"], p["complete_name"]] if p else False,
                                        "complete_name": f"{p['complete_name']} / {name}" if p else name, **extra})
    return rid


def test_category_codes():
    """F6 sheet: tree from the codes, existing categories reused, code fields created, second upload clean."""
    odoo = FakeOdoo(19)
    fa = add_cat(odoo, "Fixed Assets")
    tools = add_cat(odoo, "F.A. - Hand Tools", fa)            # found by name under the same parent
    goods = add_cat(odoo, "Goods")
    civil = add_cat(odoo, "Civil", goods)
    add_cat(odoo, "Direct Cost", civil)                        # 'Civil - Direct Cost' finds it
    book = core.read_workbook(f6_workbook())
    assert "categories" in book.sheets, book.notes
    plan = core.build_plan(odoo, book)
    cats = {i.line: i for i in plan.categories}
    assert cats[2].label == "Fixed Assets" and cats[2].status == core.UPDATE and cats[2].rec_id == fa, cats[2]
    assert cats[3].rec_id == tools and "Matched the existing" in cats[3].message, cats[3]
    assert cats[4].label == "Fixed Assets / A / C" and cats[4].status == core.CREATE, cats[4]   # '/' in a name
    assert cats[9].rec_id is not None, cats[9]
    assert cats[10].label == "Goods / Mechanical" and cats[10].status == core.CREATE, cats[10]
    assert cats[13].label == "Goods / General Preliminaries / Maintenance Works", cats[13]
    assert cats[17].status == core.ERROR and "7700" not in cats[17].message, cats[17]
    order = [i.line for i in plan.categories]
    assert order.index(14) < order.index(13), order               # parent row written first
    assert odoo.custom_fields == {}
    core.apply_plan(odoo, plan)
    failed = [(i.label, i.result) for i in plan.all_items() if i.result.startswith("Failed")]
    assert not failed, failed
    assert set(odoo.custom_fields) == {"x_code", "x_parent_code", "x_control_code", "x_description",
                                       "x_arabic_description", "x_m", "x_sc", "x_csi_division_title"}, odoo.custom_fields
    assert odoo.custom_fields["x_code"]["string"] == "Category Code"
    assert odoo.custom_fields["x_m"]["type"] == "boolean"
    assert odoo.db["ir.ui.view"] and odoo.db["ir.ui.view"][0]["inherit_id"] == 500
    rc = next(c for c in odoo.db["product.category"] if c["name"] == "Concrete Reinforcement RC")
    assert rc["x_arabic_description"] == "أعمال الخرسانة المسلحة" and rc["x_m"] is True and rc["x_control_code"] == "03-01"
    rec = {c["id"]: c for c in odoo.db["product.category"]}
    assert rec[tools]["x_code"] == "101" and rec[tools]["x_parent_code"] == "1" and rec[tools]["name"] == "F.A. - Hand Tools"
    mech = next(c for c in odoo.db["product.category"] if c["name"] == "Mechanical")
    assert mech["parent_id"][0] == goods and mech["x_code"] == "24" and mech["x_parent_code"] == "2"
    assert rec[fa]["x_code"] == "1" and not rec[fa].get("x_parent_code")
    piping = next(c for c in odoo.db["product.category"] if c["name"].startswith("HVAC Piping"))
    assert piping["x_parent_code"] == "2423"
    for c in odoo.db["product.category"]:          # the fake doesn't recompute paths after a move
        p = c.get("parent_id")
        c["complete_name"] = c["name"] if not p else None
    for _ in range(5):
        for c in odoo.db["product.category"]:
            p = c.get("parent_id")
            if p:
                par = rec[p[0]]
                if par["complete_name"]:
                    c["complete_name"] = f"{par['complete_name']} / {c['name']}"
    n = len(odoo.db["product.category"])
    again = core.build_plan(odoo, core.read_workbook(f6_workbook()))
    changes = [(i.label, i.changes) for i in again.categories if i.status in core.WRITE]
    assert not changes, changes
    assert len(odoo.db["product.category"]) == n
    # a category in the wrong place is found by its code and moved back under its parent
    mech["parent_id"], mech["complete_name"] = False, "Mechanical"
    moved = core.build_plan(odoo, core.read_workbook(f6_workbook()))
    m = next(i for i in moved.categories if i.line == 10)
    assert m.rec_id == mech["id"] and m.vals.get("parent_id") == goods, m
    # duplicates in Odoo are reported, not guessed
    odoo2 = FakeOdoo(19)
    g = add_cat(odoo2, "Goods")
    add_cat(odoo2, "Civil", g)
    add_cat(odoo2, "Civil", g)
    plan2 = core.build_plan(odoo2, core.read_workbook(f6_workbook()))
    civ = next(i for i in plan2.categories if i.line == 6)
    assert civ.status == core.ERROR and "2 categories" in civ.message, civ
    # fields made earlier with the Arabic labels are reused and get the English label
    odoo3 = FakeOdoo(19)
    odoo3.custom_fields = {"x_code": {"type": "char", "string": "كود البند"},
                           "x_parent_code": {"type": "char", "string": "كود الأب"}}
    odoo3.db["ir.model.fields"] = [{"id": 1, "name": "x_code", "model": "product.category"},
                                   {"id": 2, "name": "x_parent_code", "model": "product.category"}]
    plan3 = core.build_plan(odoo3, core.read_workbook(f6_workbook()))
    core.apply_plan(odoo3, plan3)
    assert odoo3.custom_fields["x_code"]["string"] == "Category Code"
    assert odoo3.custom_fields["x_parent_code"]["string"] == "Parent Code"
    assert len([f for f in odoo3.db["ir.model.fields"] if f["name"] == "x_code"]) == 1
    print("category codes and extra F6 columns: ok")




def test_codes_moving():
    """Codes renumbered: 'New' takes the code 'Old' has today while 'Old' gets the next one.
    The product with the exact name is updated (never 'Old' renamed), and nothing is reported as a duplicate."""
    odoo = FakeOdoo(19)
    w = Workbook(); ws = w.active; ws.title = "Products List"
    ws.append(["Product Name", "Internal Reference", "Product Type", "Sale Unit of Measure"])
    ws.append(["Old item", "C-1", "Goods", "Units"]); ws.append(["New item", None, "Goods", "Units"])
    b = io.BytesIO(); w.save(b)
    core.apply_plan(odoo, core.build_plan(odoo, core.read_workbook(b.getvalue())))
    w = Workbook(); ws = w.active; ws.title = "Products List"
    ws.append(["Product Name", "Internal Reference", "Product Type", "Sale Unit of Measure"])
    ws.append(["New item", "C-1", "Goods", "Units"]); ws.append(["Old item", "C-2", "Goods", "Units"])
    b = io.BytesIO(); w.save(b)
    plan = core.build_plan(odoo, core.read_workbook(b.getvalue()))
    assert [i.status for i in plan.products] == [core.UPDATE, core.UPDATE], [(i.label, i.message) for i in plan.products]
    assert all("Name" not in " ".join(i.changes) for i in plan.products), [i.changes for i in plan.products]
    core.apply_plan(odoo, plan)
    names = {t["id"]: t["name"] for t in odoo.db["product.template"]}
    codes = {names[p["product_tmpl_id"][0]]: p["default_code"] for p in odoo.db["product.product"] if p["active"]}
    assert codes["New item"] == "C-1" and codes["Old item"] == "C-2", codes
    # the same code on two products today: the one with the exact name is meant, the other gets its new code
    for t in odoo.db["product.product"]:
        if t["default_code"] == "C-2":
            t["default_code"] = "C-1"
    plan = core.build_plan(odoo, core.read_workbook(b.getvalue()))
    assert all(i.status != core.ERROR for i in plan.products), [(i.label, i.message) for i in plan.products]
    core.apply_plan(odoo, plan)
    codes = {names[p["product_tmpl_id"][0]]: p["default_code"] for p in odoo.db["product.product"] if p["active"]}
    assert codes["New item"] == "C-1" and codes["Old item"] == "C-2", codes
    assert core.vkey("10 mm") == core.vkey("10MM") and core.vkey("3'' * 1''") == core.vkey('3" *1"')
    assert core.vkey("10 mm") != core.vkey("100 mm")
    print("codes moving between products: ok")


def test_restore_archived():
    """A variant archived in Odoo is restored (Odoo never re-creates that combination) and gets its code."""
    odoo = FakeOdoo(19)
    def book(codes):
        w = Workbook(); ws = w.active; ws.title = "Products List"
        ws.append(["Product Name", "Internal Reference", "Product Type", "Sale Unit of Measure"])
        ws.append(["Seamless pipe", None, "Goods", "Units"])
        a = w.create_sheet("Attributes"); a.append(["Odoo Attribute", "Odoo Value"])
        for v in ("1in", "2in"):
            a.append(["Pipe Size X", v])
        vs = w.create_sheet("Variants")
        vs.append(["Template Ref", "Product Template", "Variant Internal Reference", "Attribute 1", "Value 1"])
        for v, c in codes:
            vs.append(["T1", "Seamless pipe", c, "Pipe Size X", v])
        b = io.BytesIO(); w.save(b)
        return core.read_workbook(b.getvalue())
    core.apply_plan(odoo, core.build_plan(odoo, book([("1in", None), ("2in", None)])))
    for p in odoo.db["product.product"]:
        if p["product_template_attribute_value_ids"]:
            p["active"] = False                                  # someone archived the variants
    plan = core.build_plan(odoo, book([("1in", "S-1"), ("2in", "S-2")]))
    vs = [x for g in plan.groups.values() for x in g.variants]
    assert all(x.status == core.UPDATE and "restored" in " ".join(x.changes) for x in vs), [(x.status, x.changes) for x in vs]
    core.apply_plan(odoo, plan)
    assert all(not x.result.startswith("Failed") for x in vs), [x.result for x in vs]
    live = sorted(p["default_code"] for p in odoo.db["product.product"] if p["active"] and p["default_code"])
    assert [c for c in live if c.startswith("S-")] == ["S-1", "S-2"], live
    # variants gone completely (not even archived): Odoo is asked to build them again
    odoo.db["product.product"] = [p for p in odoo.db["product.product"] if not p["product_template_attribute_value_ids"]]
    plan = core.build_plan(odoo, book([("1in", "S-1"), ("2in", "S-2")]))
    core.apply_plan(odoo, plan)
    vs = [x for g in plan.groups.values() for x in g.variants]
    assert all(not x.result.startswith("Failed") for x in vs), [x.result for x in vs]
    live = sorted(p["default_code"] for p in odoo.db["product.product"] if p["active"] and p["default_code"])
    assert [c for c in live if c.startswith("S-")] == ["S-1", "S-2"], live
    print("archived variants restored: ok")
    # replace mode: the product gets exactly the file's attribute (old line removed, old variants archived)
    w = Workbook(); ws = w.active; ws.title = "Products List"
    ws.append(["Product Name", "Internal Reference", "Product Type", "Sale Unit of Measure"])
    ws.append(["Seamless pipe", None, "Goods", "Units"])
    a = w.create_sheet("Attributes"); a.append(["Odoo Attribute", "Odoo Value"])
    a.append(["Pipe size", "1in"]); a.append(["Pipe size", "2in"])
    vs = w.create_sheet("Variants")
    vs.append(["Template Ref", "Product Template", "Variant Internal Reference", "Attribute 1", "Value 1"])
    vs.append(["T1", "Seamless pipe", "S-1", "Pipe size", "1in"]); vs.append(["T1", "Seamless pipe", "N-2", "Pipe size", "2in"])
    b = io.BytesIO(); w.save(b)
    bk = core.read_workbook(b.getvalue())
    plain = core.build_plan(odoo, bk)
    assert any(g.line and "Remove" not in " ".join(g.line.changes) for g in plain.groups.values())
    plan = core.build_plan(odoo, bk, replace_attributes=True)
    li = next(g.line for g in plan.groups.values() if g.line)
    assert li.status == core.UPDATE and any("Remove line Pipe Size X" in c for c in li.changes), (li.status, li.changes, li.message)
    vs_ = [x for g in plan.groups.values() for x in g.variants]
    assert all(x.status != core.ERROR for x in vs_), [(x.label, x.message) for x in vs_]   # S-1 moves to the new variant
    core.apply_plan(odoo, plan)
    tid = next(t["id"] for t in odoo.db["product.template"] if t["name"] == "Seamless pipe")
    live = sorted(p["default_code"] for p in odoo.db["product.product"] if p["active"] and p["product_tmpl_id"][0] == tid)
    assert live == ["N-2", "S-1"], live
    again = core.build_plan(odoo, core.read_workbook(b.getvalue()), replace_attributes=True)
    assert all(x.status in (core.SAME, core.SKIP) for g in again.groups.values() for x in ([g.line] if g.line else []) + g.variants)
    print("replace attributes: ok")


if __name__ == "__main__":
    test_units_by_xmlid()
    test_category_codes()
    test_codes_moving()
    test_restore_archived()
    for v in (19, 16):
        run(v)
    print("all tests passed")

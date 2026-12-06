# Product Master Upload for Odoo

Uploads the product master-data workbook to Odoo 16 – 19 in one go: **product categories, products,
attributes / values and variants**. Every row is checked against Odoo first and shown as *Create*,
*Update* (old → new), *No change*, *Error* (with the reason) or *Skip*; nothing is written until you
press **Write**.

## Run

```bash
pip install -r requirements.txt
streamlit run app.py --server.port 8503
```

Open http://localhost:8503, type the Odoo URL and database, and sign in with your Odoo login and
password or API key (never saved). **Try it on the test database first.**

## The workbook

Sheets are found by their column headers, so sheet names and an explanation row above the headers
don't matter.

| Sheet | Goes to Odoo |
|---|---|
| Categories | `product.category`: name, parent (`All / Saleable`), codes كود البند / كود الأب and the other F6 columns (custom `x_` fields, see below), costing method, inventory valuation, income / expense / stock valuation / input / output accounts (by account code), stock journal |
| Products List | `product.template`: name, sales description, internal reference, barcode, type, track inventory, lot/serial tracking, category, sale price, cost, sale unit, purchase unit, can be purchased / sold, purchase control policy, sales invoice policy, attributes |
| Attributes | `product.attribute` / `product.attribute.value`: name, sequence, Arabic names (if Arabic is installed) |
| Variants | attribute lines of each template, and each variant's Internal Reference |
| Findings | shown in the app only |

Write order: categories (parents first) → attributes → products → attribute lines and variants →
cost on every variant.

## Category codes (كود البند / كود الأب)

A Categories sheet with **كود البند** and **كود الأب** columns (like the F6 category sheet) is read by its codes:
each row's parent is the row whose كود البند equals its كود الأب, so *Parent Category* can hold just the parent's
name. A row with no name and no code but a Parent Category and كود الأب is a top-level category (*Fixed Assets* 1,
*Goods* 2, *Service - Items* 9).

- Each extra column is saved in its own field on product categories, created on the first write and added to
  the category form (the code also to the list). This needs a user with Administration rights. Fields with the
  same label made with Studio are used instead, and fields this app made earlier with Arabic labels get the
  English one.

  | Column | Field | Label in Odoo |
  |---|---|---|
  | كود البند | `x_code` | Category Code |
  | كود الأب | `x_parent_code` | Parent Code |
  | Control Code | `x_control_code` | Control Code |
  | CSI Division | `x_csi_division` | CSI Division |
  | CSI Division Title | `x_csi_division_title` | CSI Division Title |
  | Description | `x_description` | Description |
  | Consolidated Work Description - FINAL | `x_work_description` | Consolidated Work Description |
  | Arabic Description / الوصف بالعربي | `x_arabic_description` | Arabic Description |
  | Discipline / Trade Group | `x_discipline` | Discipline / Trade Group |
  | M, S.C., L. | `x_m`, `x_sc`, `x_l` | M, S.C., L. (tick boxes; √ = ticked) |
  | Previous Arabic (before review) | `x_previous_arabic` | Previous Arabic (before review) |

  *Product Category* (the full path) isn't stored: the path comes from the codes.
- Existing categories are matched by code, then by full path, then by name under the same parent
  (*Hand Tools* finds *F.A. - Hand Tools*; the Odoo name is kept). A matched category in the wrong place is moved
  under the parent its codes give.
- When two categories in Odoo could be the same row, that row is an error (with their ids) instead of a guess:
  delete or rename the extra ones and upload again.

## Rules

- Categories match by full path, products by Internal Reference → Barcode → exact name, attributes
  and values by name, variants by their attribute values.
- Empty cells never erase anything; nothing is deleted. Unlisted variant combinations are
  **archived** (can be restored) when that box is ticked.
- Product Type: *Goods / Service / Combo*, or *Storable*. With *Track Inventory = Yes* it becomes a
  storable product (Odoo 16–17: "Storable Product"; Odoo 18–19: Goods + Track Inventory).
- *Purchase Unit of Measure* is written on Odoo 16–18. Odoo 19 keeps the purchase unit on vendor
  lines, so set it there (for example with a separate purchase-units tool).
- Multi-variant products get their Internal Reference per variant from the Variants sheet.
- Rows whose *Import Status* says hold / skip / duplicate / pending / exclude are skipped.
- Category accounts are company-specific: they're saved for the company you're signed in to.

## Tests

```bash
python test_product_master.py
```

Runs the whole flow against a fake Odoo 16 and 19 (no real Odoo needed).

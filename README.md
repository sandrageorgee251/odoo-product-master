# Product Master Upload for Odoo

Uploads the product master-data workbook to Odoo 16 – 19 in one go: **product categories, products,
attributes / values and variants**. Every row is checked against Odoo first and shown as *Create*,
*Update* (old → new), *No change*, *Error* (with the reason) or *Skip*; nothing is written until you
press **Write**.

## Run

```bash
cd "/Users/sandrageorge/Desktop/Nextep labor app/odoo-product-master"
~/.venvs/odoo-po-analytic/bin/streamlit run app.py --server.port 8503
```

Open http://localhost:8503, type the Odoo URL and database, and sign in with your Odoo login and
password or API key (never saved). **Try it on the test database first.**

## The workbook

Sheets are found by their column headers, so sheet names and an explanation row above the headers
don't matter.

| Sheet | Goes to Odoo |
|---|---|
| Categories | `product.category`: name, parent (`All / Saleable`), costing method, inventory valuation, income / expense / stock valuation / input / output accounts (by account code), stock journal |
| Products List | `product.template`: name, sales description, internal reference, barcode, type, track inventory, lot/serial tracking, category, sale price, cost, sale unit, purchase unit, can be purchased / sold, purchase control policy, sales invoice policy, attributes |
| Attributes | `product.attribute` / `product.attribute.value`: name, sequence, Arabic names (if Arabic is installed) |
| Variants | attribute lines of each template, and each variant's Internal Reference |
| Findings | shown in the app only |

Write order: categories (parents first) → attributes → products → attribute lines and variants →
cost on every variant.

## Rules

- Categories match by full path, products by Internal Reference → Barcode → exact name, attributes
  and values by name, variants by their attribute values.
- Empty cells never erase anything; nothing is deleted. Unlisted variant combinations are
  **archived** (can be restored) when that box is ticked.
- Product Type: *Goods / Service / Combo*, or *Storable*. With *Track Inventory = Yes* it becomes a
  storable product (Odoo 16–17: "Storable Product"; Odoo 18–19: Goods + Track Inventory).
- *Purchase Unit of Measure* is written on Odoo 16–18. Odoo 19 keeps the purchase unit on vendor
  lines, so use the Purchase Units app (`../odoo-uom-purchase`) for that.
- Multi-variant products get their Internal Reference per variant from the Variants sheet.
- Rows whose *Import Status* says hold / skip / duplicate / pending / exclude are skipped.
- Category accounts are company-specific: they're saved for the company you're signed in to.

## Tests

```bash
~/.venvs/odoo-po-analytic/bin/python test_product_master.py
```

Runs the whole flow against a fake Odoo 16 and 19 (no real Odoo needed).

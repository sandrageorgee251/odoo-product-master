"""
Product Master Upload for Odoo (Streamlit).

Upload the product master-data workbook (Categories, Products List, Attributes,
Variants, Findings), check the preview, and write it to Odoo 16 - 19.

Run:
    ~/.venvs/odoo-po-analytic/bin/streamlit run app.py

Each person signs in with their own Odoo login, so Odoo applies their access
rights. Passwords / API keys stay in that browser session's memory only.

Defaults for the sign-in page (optional, environment or .env next to this file):
    ODOO_URL, ODOO_DB
"""

from __future__ import annotations

import os
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

import product_master as core
from odoo_client import OdooClient, fault_text, list_databases

try:
    from dotenv import load_dotenv
    load_dotenv(Path(__file__).with_name(".env"))
except ImportError:
    pass

st.set_page_config(page_title="Product Master Upload", page_icon="📦", layout="wide")


def setting(name: str) -> str:
    """ODOO_URL / ODOO_DB from the environment, .env, or Streamlit Cloud secrets."""
    value = os.getenv(name, "")
    if not value:
        try:
            value = str(st.secrets.get(name, "") or st.secrets.get("odoo", {}).get(name.split("_", 1)[1].lower(), ""))
        except Exception:
            value = ""
    return value.strip()

STATUS_COLORS = {core.CREATE: "#d4f4dd", core.UPDATE: "#fff1c2", core.ERROR: "#ffd6d6",
                 core.SAME: "#eeeeee", core.SKIP: "#eeeeee"}


def sign_out():
    keep = {k: st.session_state[k] for k in ("last_url", "last_db") if k in st.session_state}
    st.session_state.clear()
    st.session_state.update(keep)


@st.cache_data(ttl=600, show_spinner=False)
def databases_on(url: str) -> list[str]:
    return list_databases(url)


def stamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M")


# --------------------------------------------------------------------------- #
# Sign in
# --------------------------------------------------------------------------- #
def login_screen():
    st.title("📦 Product Master Upload for Odoo")
    st.write("Upload the product master-data workbook — **categories, products, attributes and variants** — "
             "check what will change, then write it to Odoo.")
    col, _ = st.columns([1, 1])
    with col:
        url = st.text_input("Odoo URL", value=st.session_state.get("last_url", setting("ODOO_URL")),
                            placeholder="https://your-db.odoo.com").strip().rstrip("/")
        dbs = databases_on(url) if url.startswith(("http://", "https://")) else []
        wanted = st.session_state.get("last_db", setting("ODOO_DB"))
        if dbs:
            db = st.selectbox("Database", dbs, index=dbs.index(wanted) if wanted in dbs else 0)
        else:
            db = st.text_input("Database", value=wanted).strip()
        with st.form("login"):
            username = st.text_input("Odoo login")
            password = st.text_input("Password or API key", type="password")
            ok = st.form_submit_button("Sign in", type="primary", width="stretch")
            st.caption("Your password is only used for this session and is never saved.")
    if not ok:
        return
    if not (url and db and username and password):
        st.error("Fill in the URL, database, login and password.")
        return
    with st.spinner("Signing in ..."):
        try:
            odoo = OdooClient(url, db, username.strip(), password)
        except Exception as exc:
            st.error(fault_text(exc))
            return
    st.session_state.odoo = odoo
    st.session_state.last_url, st.session_state.last_db = url, db
    st.rerun()


# --------------------------------------------------------------------------- #
# Main screen
# --------------------------------------------------------------------------- #
def show_table(df: pd.DataFrame):
    def color(row):
        bg = STATUS_COLORS.get(row.get("Status"))
        return [f"background-color: {bg}; color: #1f1f1f" if bg else ""] * len(row)
    st.dataframe(df.style.apply(color, axis=1), hide_index=True, width="stretch",
                 height=min(38 + 35 * len(df), 560),
                 column_config={"Changes": st.column_config.TextColumn(width="large"),
                                "Message": st.column_config.TextColumn(width="large")})


def show_sheets(book: core.Book):
    rows = []
    for kind in ("categories", "products", "attributes", "variants", "findings"):
        s = book.sheets.get(kind)
        rows.append({"Part": core.SHEET_TITLES[kind],
                     "Sheet": s.name if s else "— not found —",
                     "Header row": s.header_row if s else "",
                     "Data rows": len(s.rows) if s else 0,
                     "Columns not used": ", ".join(s.unknown) if s else ""})
    with st.expander("Sheets found in the file", expanded=False):
        st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")
        for n in book.notes:
            st.caption("ℹ️ " + n)


def main_screen():
    odoo = st.session_state.odoo
    with st.sidebar:
        st.markdown(f"Signed in as **{odoo.user_name}**")
        st.caption(f"{odoo.url.replace('https://', '')} · {odoo.db} · Odoo {odoo.version}")
        if odoo.company_name:
            st.caption(f"Company: **{odoo.company_name}** — category accounts are saved for this company.")
        st.button("Sign out", on_click=sign_out, width="stretch")

    st.title("📦 Product Master Upload for Odoo")
    st.subheader("1. Upload the master-data workbook")
    up = st.file_uploader("Excel workbook (.xlsx)", type=["xlsx"], label_visibility="collapsed")
    c1, c2 = st.columns(2)
    archive = c1.checkbox("Archive variant combinations that are not in the Variants sheet", value=True,
                          help="Odoo makes every combination of a product's attribute values. With this on, "
                               "combinations you didn't list are archived (they can be restored later).")
    arabic = c2.checkbox("Also save the Arabic attribute / value names", value=True,
                         help="Only works when Arabic is installed in Odoo (Settings > Languages).")
    replace = st.checkbox("Replace the attributes of existing products with the file's", value=False,
                          help="For products already in Odoo: attribute lines that are not in the file are removed "
                               "and the values become exactly the file's. Odoo then archives the old variants and "
                               "creates the file's. Leave off to only add what is missing.")
    if not up:
        st.session_state.pop("plan", None)
        with st.expander("What the workbook should contain"):
            st.markdown(HELP)
        return

    key = (up.file_id, archive, arabic, replace)
    if st.session_state.get("plan_key") != key:
        with st.spinner("Checking every row against Odoo (nothing is written yet) ..."):
            try:
                book = core.read_workbook(up.getvalue())
                st.session_state.plan = core.build_plan(odoo, book, archive_unlisted=archive, arabic=arabic,
                                                         replace_attributes=replace)
                st.session_state.plan_key = key
            except Exception as exc:
                st.session_state.pop("plan", None)
                st.error(fault_text(exc))
                return
    plan: core.Plan = st.session_state.plan
    show_sheets(plan.book)
    if arabic and not plan.env.ar_lang:
        st.caption("Arabic is not installed in this Odoo, so Arabic names are skipped.")

    st.subheader("2. Preview" if not plan.done else "2. Result")
    m = st.columns(5)
    for col, status, label in zip(m, (core.CREATE, core.UPDATE, core.SAME, core.ERROR, core.SKIP),
                                  ("To create", "To update", "No change", "Errors", "Skipped")):
        col.metric(label, plan.count(status))

    sections = {k: v for k, v in plan.sections().items() if v}
    findings = core.findings_frame(plan.book)
    names = [f"{k} ({len(v)})" + (" ⚠️" if plan.count(core.ERROR, v) else "") for k, v in sections.items()]
    if findings is not None:
        names.append(f"Findings ({len(findings)})")
    only = st.segmented_control("Show", ["All", "Changes", "Errors"], default="All", key="only")
    tabs = st.tabs(names) if names else []
    for tab, (name, items) in zip(tabs, sections.items()):
        with tab:
            df = core.frame(items, with_result=plan.done)
            if only == "Changes":
                df = df[df["Status"].isin(core.WRITE)]
            elif only == "Errors":
                df = df[df["Status"] == core.ERROR]
            if df.empty:
                st.caption("Nothing to show.")
            else:
                show_table(df)
    if findings is not None:
        with tabs[-1]:
            st.caption("From the workbook's review sheet — for reading only, nothing here is written to Odoo.")
            st.dataframe(findings, hide_index=True, width="stretch")

    if plan.done:
        failed = sum(1 for i in plan.all_items() if i.result.startswith("Failed"))
        written = sum(1 for i in plan.all_items() if i.result and not i.result.startswith("Failed"))
        (st.success if not failed else st.warning)(
            f"Done: {written} record(s) written" + (f", {failed} failed (see the Result column)." if failed else "."))
        st.download_button("⬇️ Download the result", core.results_bytes(plan),
                           f"product_master_result_{stamp()}.xlsx", type="primary")
        st.caption("Upload the same file again to check: everything written now shows 'No change'.")
        return

    st.download_button("⬇️ Download this preview", core.results_bytes(plan), f"product_master_preview_{stamp()}.xlsx")
    st.subheader("3. Write to Odoo")
    n = plan.to_write
    if plan.count(core.ERROR):
        st.warning(f"{plan.count(core.ERROR)} row(s) have errors and will be skipped (and anything that depends "
                   "on them, e.g. products in a category that failed). Fix them in the file and upload again, "
                   "or write the rest now.")
    if n == 0:
        st.success("Nothing to write: Odoo already matches the file.")
        return
    st.caption("Order: categories → attributes → products → attribute lines and variants → costs. "
               "Empty cells never erase anything and nothing is deleted.")
    if st.button(f"Write {n} change(s) to Odoo", type="primary"):
        bar = st.progress(0.0, "Writing ...")
        core.apply_plan(odoo, plan, progress=lambda i, t: bar.progress(i / t, f"Writing {i} / {t} ..."))
        bar.empty()
        st.rerun()


HELP = """
The sheets are recognised by their **column headers** (sheet names and a row of explanations above the
headers don't matter).

| Sheet | Columns |
|---|---|
| **Categories** | Category Name, Parent Category (`All / Saleable`, with spaces around `/`), كود البند and كود الأب (optional codes), Control Code, CSI Division, CSI Division Title, Description, Consolidated Work Description, Arabic Description, Discipline / Trade Group, M, S.C., L., Previous Arabic (optional), Costing Method, Inventory Valuation Method, Income / Expense / Stock Valuation / Stock Input / Stock Output Account (account code), Stock Journal |
| **Products List** | Product Name, Product Description, Internal Reference, Product Barcode, Product Type (Goods / Service / Combo / Storable), Product Attributes, Attributes Values, Track Inventory, Is this item tracked? (No / By Lots / By Unique Serial Number), Product Category, Sale Price, Cost, Sale Unit of Measure, Purchase Unit of Measure, Can this item be purchased / sold (Yes/No), Purchase Control Policy, Sales Invoice Policy |
| **Attributes** | Odoo Attribute, Odoo Value, Sequence, Attribute (Arabic), Value (Arabic) |
| **Variants** | Template Ref, Product Template (name on Products List), Variant Internal Reference, Attribute 1 / Value 1 … (or Variant Values as `Size: M, Color: Red`), Unit of Measure, Import Status |
| **Findings** | #, Severity, Area, Ref / Code, Item, Finding, Action — shown only |

**Category codes:** with **كود البند** (the category's code) and **كود الأب** (its parent's code), the tree is
built from the codes, so Parent Category may hold just the parent's name. A row with no name and no code but a
Parent Category and كود الأب is a top-level category (e.g. *Fixed Assets*, 1).

**Extra category columns** (the codes, Control Code, CSI Division / Title, Description, Consolidated Work
Description, Arabic Description, Discipline / Trade Group, M, S.C., L., Previous Arabic) are each saved in their own
field on the category (*Category Code*, *Parent Code*, *Control Code* ...). Missing fields are created and added to
the category form the first time you write (this needs Administration rights). M / S.C. / L. are tick boxes
(a √ in the cell ticks them). Existing categories are matched by code, then full path, then name under the same parent.

**Matching:** categories by full path (or code); products by Internal Reference, then Barcode, then exact name;
attributes and values by name; variants by their attribute values. Rows whose *Import Status* says
hold / skip / duplicate / pending are skipped.

**Attributes on the Products List** can be written `Size; Material` + `100mm, 200mm; Steel, Galv`, or
in Attribute Values alone as `Size: 100mm, 200mm; Material: Steel, Galv`.
"""


if "odoo" in st.session_state:
    main_screen()
else:
    login_screen()

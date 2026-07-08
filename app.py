"""
Kaizen Statement Categorizer — Dashboard
Upload Chase Business or Personal Checking PDFs (or credit card statements,
which are treated as Personal), get categorized Excel back.
Editable categorization rules persisted to JSON.

Workflow: Upload -> Parse & Check Categories -> (resolve any unknown
vendors, once each) -> Generate Excel.

Run:  streamlit run app.py
"""

import streamlit as st
import os
import tempfile
import pandas as pd
from datetime import datetime

from parser import parse_statement_pdf
from categorizer import (
    categorize_transactions,
    group_uncategorized,
    apply_manual_categories,
    build_rule_from_group,
)
from excel_builder import build_business_excel, build_personal_excel
from rules_store import load_rules, save_rules, default_business_rules, default_personal_rules

st.set_page_config(
    page_title="Kaizen Statement Categorizer",
    page_icon="📊",
    layout="wide",
)

st.title("📊 Statement Categorizer")
st.markdown(
    "Upload Chase Business or Personal checking statements (including credit card statements — "
    "those go in the Personal box too) and get back a fully categorized Excel workbook with monthly "
    "sheets, an **All Transactions** sheet (filterable by category), a Summary tab, and a "
    "Capital / Non-Operating section. Categorization rules are editable in the **Rules** tab and "
    "persist between runs."
)

tab_upload, tab_rules, tab_about = st.tabs(["📤 Upload & Generate", "⚙️ Edit Rules", "ℹ️ About"])


def _parse_and_categorize(files, account_type, year):
    rules = load_rules(account_type)
    all_months = []
    all_warnings = []
    for uploaded in files:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
            tmp.write(uploaded.getvalue())
            tmp_path = tmp.name
        txs, period_label, warnings = parse_statement_pdf(tmp_path, year=int(year))
        os.unlink(tmp_path)
        for w in warnings:
            all_warnings.append(f"**{period_label}**: {w}")
        categorize_transactions(txs, rules, account_type=account_type)
        all_months.append((period_label, txs))
    all_months.sort(key=lambda m: (m[1][0]["date"] if m[1] and m[1][0]["date"] else datetime.now().date()))
    return all_months, all_warnings


def _render_account_panel(label, caption, account_type, upload_key, year_key, button_label, filename_prefix):
    st.subheader(label)
    st.caption(caption)

    files = st.file_uploader(
        f"Upload {account_type} statement PDFs",
        type="pdf",
        accept_multiple_files=True,
        key=upload_key,
        help="Upload one or more monthly statements. You can drop all 12 at once.",
    )
    year = st.number_input(
        "Statement year",
        min_value=2020, max_value=2099,
        value=datetime.now().year,
        step=1,
        key=year_key,
    )

    state_months = f"{account_type}_months_data"
    state_warnings = f"{account_type}_warnings"
    state_groups = f"{account_type}_uncat_groups"

    if files and st.button(f"🔍 Parse & Check Categories ({button_label})", use_container_width=True, key=f"{account_type}_parse_btn"):
        with st.spinner(f"Parsing {len(files)} statement(s)…"):
            try:
                months_data, warnings = _parse_and_categorize(files, account_type, year)
                st.session_state[state_months] = months_data
                st.session_state[state_warnings] = warnings
                st.session_state[state_groups] = group_uncategorized(months_data)
            except Exception as e:
                st.error(f"Error: {e}")
                st.exception(e)
                st.session_state.pop(state_months, None)

    if state_months in st.session_state:
        months_data = st.session_state[state_months]
        warnings = st.session_state.get(state_warnings, [])
        groups = st.session_state.get(state_groups, [])

        n_tx = sum(len(txs) for _, txs in months_data)
        st.info(f"Parsed {len(months_data)} period(s), {n_tx} transactions.")

        if n_tx == 0:
            st.error(
                "⚠️ Zero transactions were extracted from this PDF. This usually means the "
                "statement uses a layout the parser doesn't recognize yet. If this is a new "
                "type of statement, let the developer know."
            )

        if warnings:
            st.warning(
                "⚠️ Some statements didn't fully reconcile against their own totals:\n\n"
                + "\n\n".join(f"- {w}" for w in warnings)
            )

        if groups:
            st.markdown(f"#### 🏷️ {len(groups)} vendor(s)/counterparties need a category")
            st.caption(
                "Each row below covers every transaction from that vendor across all uploaded statements "
                "— assign a category once and it applies everywhere. Leave a row blank to keep it "
                "uncategorized for now (it'll show up in the Excel's Review tab instead)."
            )

            existing_rules = load_rules(account_type)
            existing_cats = sorted({c for _, c in existing_rules.get("income_rules", [])}
                                    | {c for _, c in existing_rules.get("expense_rules", [])})

            df = pd.DataFrame([
                {
                    "Vendor / Description": g["sample_description"],
                    "Type": g["type"],
                    "Count": g["count"],
                    "Total $": round(g["total_amount"], 2),
                    "Category": "",
                }
                for g in groups
            ])
            edited = st.data_editor(
                df,
                use_container_width=True,
                disabled=["Vendor / Description", "Type", "Count", "Total $"],
                key=f"{account_type}_category_editor",
                column_config={
                    "Category": st.column_config.TextColumn(
                        "Category (type existing name or a new one)",
                        help=f"Existing categories include: {', '.join(existing_cats[:20])}...",
                    ),
                },
            )

            save_as_rules = st.checkbox(
                "Save these as permanent rules (so the same vendor auto-categorizes on future statements)",
                value=True,
                key=f"{account_type}_save_rules_checkbox",
            )

            if st.button(f"✅ Apply categories & Generate Excel ({button_label})", type="primary", use_container_width=True, key=f"{account_type}_apply_btn"):
                category_map = {}
                new_rules_to_save = []
                for i, row in edited.iterrows():
                    chosen = str(row["Category"]).strip()
                    if chosen and chosen.lower() != "nan":
                        g = groups[i]
                        category_map[g["key"]] = chosen
                        new_rules_to_save.append((g, chosen))

                updated_count = apply_manual_categories(months_data, category_map)

                if save_as_rules and new_rules_to_save:
                    rules = load_rules(account_type)
                    for g, chosen in new_rules_to_save:
                        rule = build_rule_from_group(g, chosen)
                        target_list = "income_rules" if g["type"] == "income" else "expense_rules"
                        rules[target_list].insert(0, rule)
                    save_rules(account_type, rules)
                    st.success(f"Saved {len(new_rules_to_save)} new rule(s) for future statements.")

                st.success(f"Categorized {updated_count} transaction(s) from your answers.")

                rules_for_build = load_rules(account_type)
                builder = build_business_excel if account_type == "business" else build_personal_excel
                out_bytes = builder(months_data, rules_for_build)
                st.download_button(
                    f"⬇️ Download {button_label} Excel",
                    data=out_bytes,
                    file_name=f"{filename_prefix}_Categorized_{year}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key=f"{account_type}_download_btn",
                )
        elif n_tx > 0:
            st.success("Every transaction was auto-categorized. Ready to generate.")
            rules_for_build = load_rules(account_type)
            builder = build_business_excel if account_type == "business" else build_personal_excel
            out_bytes = builder(months_data, rules_for_build)
            st.download_button(
                f"⬇️ Download {button_label} Excel",
                data=out_bytes,
                file_name=f"{filename_prefix}_Categorized_{year}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key=f"{account_type}_download_btn_clean",
            )


with tab_upload:
    col_biz, col_pers = st.columns(2, gap="large")

    with col_biz:
        _render_account_panel(
            label="🏢 Business Account",
            caption="Kaizen Outsourcers, LLC — Chase Business Complete Checking",
            account_type="business",
            upload_key="biz_upload",
            year_key="biz_year",
            button_label="Business",
            filename_prefix="Business",
        )

    with col_pers:
        _render_account_panel(
            label="👤 Personal Account",
            caption="Chase Total Checking, and credit card statements — Conta Pessoal",
            account_type="personal",
            upload_key="pers_upload",
            year_key="pers_year",
            button_label="Personal",
            filename_prefix="Personal",
        )

with tab_rules:
    st.markdown("### ⚙️ Categorization Rules")
    st.caption(
        "Each rule is: **a keyword** (matched case-insensitive in the transaction description) → **a category**. "
        "Rules are checked in order, top-to-bottom — the first match wins. "
        "More specific keywords should be higher up."
    )

    rule_account = st.radio(
        "Which account type?",
        ["business", "personal"],
        horizontal=True,
        format_func=lambda x: "🏢 Business" if x == "business" else "👤 Personal",
    )

    rules = load_rules(rule_account)

    st.markdown("#### Income Rules")
    income_df = pd.DataFrame(rules["income_rules"], columns=["Keyword", "Category"])
    edited_income = st.data_editor(
        income_df,
        num_rows="dynamic",
        use_container_width=True,
        key=f"income_editor_{rule_account}",
        column_config={
            "Keyword": st.column_config.TextColumn("Keyword (lowercase substring match)", required=True),
            "Category": st.column_config.TextColumn("Category Name", required=True),
        },
    )

    st.markdown("#### Expense Rules")
    expense_df = pd.DataFrame(rules["expense_rules"], columns=["Keyword", "Category"])
    edited_expense = st.data_editor(
        expense_df,
        num_rows="dynamic",
        use_container_width=True,
        key=f"expense_editor_{rule_account}",
        column_config={
            "Keyword": st.column_config.TextColumn("Keyword (lowercase substring match)", required=True),
            "Category": st.column_config.TextColumn("Category Name", required=True),
        },
    )

    st.markdown("#### Categorization Buckets")
    st.caption(
        "Buckets determine where each category appears: **operating** = normal income/expenses. "
        "**capital** = excluded from the main totals (property, owner distributions, refunds, "
        "credit card payments that would otherwise double-count checking account outflows)."
    )

    all_cats = sorted({c for _, c in edited_income.values.tolist() + edited_expense.values.tolist() if c})
    cap_cats = set(rules.get("capital_categories", []))
    dist_cats = set(rules.get("distribution_categories", []))

    bucket_df = pd.DataFrame([
        {
            "Category": c,
            "Capital / Non-Operating": c in cap_cats,
            "Distribuição de Lucro": c in dist_cats,
        }
        for c in all_cats
    ])
    edited_buckets = st.data_editor(
        bucket_df,
        use_container_width=True,
        disabled=["Category"],
        key=f"bucket_editor_{rule_account}",
        column_config={
            "Capital / Non-Operating": st.column_config.CheckboxColumn(),
            "Distribuição de Lucro": st.column_config.CheckboxColumn(),
        },
    )

    col_save, col_reset = st.columns(2)
    with col_save:
        if st.button("💾 Save Rules", type="primary", use_container_width=True):
            new_rules = {
                "income_rules": [
                    [str(r["Keyword"]).strip().lower(), str(r["Category"]).strip()]
                    for _, r in edited_income.iterrows()
                    if pd.notna(r["Keyword"]) and pd.notna(r["Category"])
                ],
                "expense_rules": [
                    [str(r["Keyword"]).strip().lower(), str(r["Category"]).strip()]
                    for _, r in edited_expense.iterrows()
                    if pd.notna(r["Keyword"]) and pd.notna(r["Category"])
                ],
                "capital_categories": sorted([
                    r["Category"] for _, r in edited_buckets.iterrows() if r["Capital / Non-Operating"]
                ]),
                "distribution_categories": sorted([
                    r["Category"] for _, r in edited_buckets.iterrows() if r["Distribuição de Lucro"]
                ]),
            }
            save_rules(rule_account, new_rules)
            st.success("Rules saved.")
            st.rerun()
    with col_reset:
        if st.button("↩️ Reset to Defaults", use_container_width=True):
            defaults = default_business_rules() if rule_account == "business" else default_personal_rules()
            save_rules(rule_account, defaults)
            st.warning("Rules reset to defaults.")
            st.rerun()

with tab_about:
    st.markdown("""
### About this tool

Built specifically for Kaizen Outsourcers, LLC to categorize Chase Business, Personal, and credit
card statements.

**Supported statement types (auto-detected — just upload, no need to pick a type):**
- Chase Business Complete Checking
- Chase Total Checking (personal), including the newer unified-ledger layout
- Chase credit card statements (Freedom, Sapphire, etc.) — upload these in the **Personal** box.
  Purchases are categorized normally; payments toward the card are excluded from totals by default
  since they're usually already counted as an expense on the checking account that paid the card off.

**How it works:**
1. Upload one or more monthly PDF statements
2. Click **"Parse & Check Categories"** — the parser extracts every transaction and applies your existing rules
3. If any vendor/counterparty isn't recognized, you'll see a compact list — one row per **distinct** vendor
   (not per transaction) — where you can type in a category. Check the box to save these as permanent rules
   so the same vendor is recognized automatically next time.
4. Click **"Apply categories & Generate Excel"** to get your workbook, which includes:
   - **Summary tab** — categories × months grid with totals
   - **All Transactions tab** — every transaction from every period in one filterable table
   - **One sheet per month** — also filterable
   - **Capital / Non-Operating section** — excluded from the main totals
   - **Notes & Methodology tab** — for your accountant
   - **Review tab** — only appears if you left some vendors uncategorized

**Where data lives:**
- Uploaded PDFs are processed in memory and discarded — nothing is stored.
- Your editable rules are saved to `rules_business.json` and `rules_personal.json` in the app directory.

**PDF extraction quality:**
This tool tries `pdftotext` (poppler) first, since it gives the most reliable column-aligned text. If
that's unavailable, it falls back to a word-position reconstruction using `pdfplumber`. After parsing,
the app cross-checks its totals against the numbers the bank itself prints in the statement's summary
box; if they don't match, you'll see a warning banner. **Deploying with the included `packages.txt`
ensures `pdftotext` is available.**

**To deploy publicly:**
- Push this folder to GitHub
- Connect the repo to **Streamlit Community Cloud** (free) at https://streamlit.io/cloud
- Click Deploy. You'll get a permanent URL.

**To run locally:**
```
pip install -r requirements.txt
streamlit run app.py
```
Then open **http://127.0.0.1:8501** in your browser (use this exact address if the auto-opened
page hangs — some browsers try IPv6 first and time out before falling back to IPv4).
""")

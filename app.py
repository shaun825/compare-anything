import streamlit as st
import anthropic
import base64
import json
import re
import io
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Parts Quote Comparator",
    page_icon="🔧",
    layout="wide",
)

st.markdown("""
<style>
    .block-container { padding-top: 2rem; max-width: 1400px; }
    .supplier-name  { font-weight: 700; font-size: 0.9rem; margin: 0; }
    .supplier-ref   { color: #999; font-size: 0.72rem; margin: 0; }
    .cat-header     { font-size: 0.7rem; font-weight: 700; text-transform: uppercase;
                      letter-spacing: 0.12em; color: #bbb; padding: 0.6rem 0 0.1rem; }
    .part-desc      { font-size: 0.85rem; font-weight: 600; color: #111; margin: 0; }
    .part-code      { font-family: monospace; font-size: 0.68rem; color: #bbb; margin: 0; }
    .part-notes     { font-size: 0.72rem; color: #bbb; margin: 0; }
    .price-best     { font-size: 0.9rem; font-weight: 700; color: #111; text-align: right; }
    .price-mid      { font-size: 0.9rem; color: #555; text-align: right; }
    .price-worst    { font-size: 0.9rem; color: #ccc; text-align: right; }
    .price-none     { font-size: 0.9rem; color: #e8e8e8; text-align: right; }
    .price-total    { font-size: 0.75rem; color: #aaa; text-align: right; }
    .price-code     { font-family: monospace; font-size: 0.68rem; color: #bbb; text-align: left; }
    .col-label      { font-size: 0.68rem; text-transform: uppercase; letter-spacing: 0.08em;
                      color: #bbb; margin-bottom: 0.15rem; }
    hr.divider      { border: none; border-top: 1px solid #f0f0f0; margin: 0.15rem 0; }
    .stDownloadButton > button {
        border: 1.5px solid #111 !important; background: #fff !important;
        color: #111 !important; font-size: 0.8rem;
    }
</style>
""", unsafe_allow_html=True)


# ─── Claude prompts ────────────────────────────────────────────────────────────
EXTRACTION_PROMPT = """Extract all parts line items from this supplier quote/estimate PDF.

Return ONLY valid JSON — no markdown fences, no explanation:
{
  "supplier_name": "company name from document",
  "invoice_ref": "invoice/quote/estimate number and date",
  "currency": "ZAR or USD or EUR or GBP",
  "parts": [
    {
      "category": "logical group e.g. Engine Bearings / Timing / Gaskets & Seals / Valvetrain / Ignition / Belts / Performance / Electrical / Body & Seals / Other",
      "description": "part name",
      "part_code": "part number or null",
      "qty": 1,
      "unit_price": 0.00,
      "notes": "fitment notes / brand or null"
    }
  ]
}

Rules:
- unit_price must ALWAYS be per single unit — if only a line total is shown, divide by qty
- Include every part line; skip labour, surcharges, VAT
- Use null for any missing field"""

MATCH_PROMPT = """Match parts across these {n} supplier quotes for the same vehicle/job.

Suppliers (index: name, currency):
{supplier_list}

Parts per supplier (JSON keyed by supplier index):
{parts_json}

Return ONLY a valid JSON array — no markdown, no explanation:
[
  {{
    "category": "string",
    "description": "unified part description",
    "notes": "string or null",
    "qty": 1,
    "entries": {{
      "0": {{"part_code": "string or null", "unit_price": null_or_number}},
      "1": {{"part_code": "string or null", "unit_price": null_or_number}},
      ...
    }}
  }}
]

Rules:
- Keys in entries are supplier indices as strings ("0", "1", etc.)
- null for unit_price if supplier doesn't quote that part
- Include ALL parts from ALL suppliers; unmatched parts get null for missing suppliers
- Match generously: same function = same part even if wording differs
- qty should reflect the realistic quantity needed (use the quoted qty where available)"""


# ─── API helpers ───────────────────────────────────────────────────────────────
def get_client():
    key = st.session_state.get("api_key", "")
    if not key:
        st.error("Enter your Anthropic API key in the sidebar to continue.")
        st.stop()
    return anthropic.Anthropic(api_key=key)


def extract_pdf(pdf_bytes: bytes) -> dict:
    client = get_client()
    b64 = base64.standard_b64encode(pdf_bytes).decode()
    msg = client.messages.create(
        model="claude-opus-4-5",
        max_tokens=4096,
        messages=[{
            "role": "user",
            "content": [
                {"type": "document",
                 "source": {"type": "base64", "media_type": "application/pdf", "data": b64}},
                {"type": "text", "text": EXTRACTION_PROMPT},
            ],
        }],
    )
    raw = re.sub(r"^```[a-z]*\n?|\n?```$", "", msg.content[0].text.strip())
    return json.loads(raw)


def match_parts(supplier_data: list) -> list:
    client = get_client()
    n = len(supplier_data)
    sup_list = "\n".join(f'  {i}: {s["supplier_name"]} ({s["currency"]})'
                         for i, s in enumerate(supplier_data))
    parts_json = json.dumps({str(i): s["parts"] for i, s in enumerate(supplier_data)}, indent=2)
    prompt = MATCH_PROMPT.format(n=n, supplier_list=sup_list, parts_json=parts_json)

    msg = client.messages.create(
        model="claude-opus-4-5",
        max_tokens=8192,
        messages=[{"role": "user", "content": prompt}],
    )
    raw = re.sub(r"^```[a-z]*\n?|\n?```$", "", msg.content[0].text.strip())
    return json.loads(raw)


# ─── Excel export ──────────────────────────────────────────────────────────────
def build_excel(matched: list, supplier_data: list, usd_rate: float) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Quote Comparison"

    white     = Font(name="Arial", color="FFFFFF", bold=True, size=10)
    hdr_fill  = PatternFill("solid", fgColor="111111")
    bold10    = Font(name="Arial", bold=True, size=10)
    norm10    = Font(name="Arial", size=10)
    dim9      = Font(name="Arial", size=9, color="AAAAAA")
    grey9     = Font(name="Arial", size=9, color="999999")
    faint10   = Font(name="Arial", size=10, color="BBBBBB")
    cat_font  = Font(name="Arial", bold=True, size=9, color="999999")
    cat_fill  = PatternFill("solid", fgColor="F7F7F7")
    zar_fmt   = '"R "  #,##0.00'
    usd_fmt   = '"$"#,##0.00'

    n = len(supplier_data)

    # Row 1 – title
    ws.merge_cells(f"A1:{get_column_letter(3 + n * 2)}1")
    ws["A1"] = "Parts Quote Comparator"
    ws["A1"].font = Font(name="Arial", bold=True, size=13)
    ws.row_dimensions[1].height = 22

    # Row 2 – supplier names (spanning unit+total each)
    for col_offset, sup in enumerate(supplier_data):
        c = 4 + col_offset * 2
        ws.merge_cells(f"{get_column_letter(c)}2:{get_column_letter(c+1)}2")
        cell = ws.cell(2, c, sup["supplier_name"])
        cell.font = white; cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center")
    for lbl, col in [("Category", 1), ("Part / Description", 2), ("Qty", 3)]:
        cell = ws.cell(2, col, lbl)
        cell.font = white; cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center" if col == 3 else "left")
    ws.row_dimensions[2].height = 18

    # Row 3 – invoice refs
    for col_offset, sup in enumerate(supplier_data):
        c = 4 + col_offset * 2
        cell = ws.cell(3, c, sup["invoice_ref"])
        ws.merge_cells(f"{get_column_letter(c)}3:{get_column_letter(c+1)}3")
        cell.font = Font(name="Arial", size=8, italic=True, color="777777")
    ws.row_dimensions[3].height = 13

    # Row 4 – unit / total sub-labels
    for col_offset, sup in enumerate(supplier_data):
        c = 4 + col_offset * 2
        cur = sup["currency"]
        ws.cell(4, c,   f"Unit ({cur})").font   = Font(name="Arial", size=8, bold=True, color="888888")
        ws.cell(4, c+1, "Total (ZAR)").font     = Font(name="Arial", size=8, bold=True, color="888888")
        ws.cell(4, c).alignment   = Alignment(horizontal="right")
        ws.cell(4, c+1).alignment = Alignment(horizontal="right")
    ws.row_dimensions[4].height = 13

    # Data rows
    row = 5
    current_cat = None
    for part in matched:
        cat = part.get("category", "Other")
        if cat != current_cat:
            current_cat = cat
            last_col = get_column_letter(3 + n * 2)
            ws.merge_cells(f"A{row}:{last_col}{row}")
            cell = ws.cell(row, 1, cat.upper())
            cell.font = cat_font; cell.fill = cat_fill
            ws.row_dimensions[row].height = 15
            row += 1

        entries = part.get("entries", {})
        qty = part.get("qty", 1) or 1

        # compute ZAR equivalents for ranking
        zar_vals = []
        for i, sup in enumerate(supplier_data):
            e = entries.get(str(i), {})
            up = e.get("unit_price")
            if up is not None:
                zar_vals.append(up * usd_rate if sup["currency"] == "USD" else up)
            else:
                zar_vals.append(None)

        valid = [v for v in zar_vals if v is not None]
        best_v  = min(valid) if len(valid) >= 2 else None
        worst_v = max(valid) if len(valid) >= 2 else None

        ws.cell(row, 1, cat).font = dim9
        ws.cell(row, 2, part.get("description", "")).font = norm10
        ws.cell(row, 2).alignment = Alignment(wrap_text=True)
        qty_cell = ws.cell(row, 3, qty)
        qty_cell.font = norm10; qty_cell.alignment = Alignment(horizontal="center")

        for i, sup in enumerate(supplier_data):
            c = 4 + i * 2
            e = entries.get(str(i), {})
            up  = e.get("unit_price")
            cur = sup["currency"]
            unit_cell  = ws.cell(row, c)
            total_cell = ws.cell(row, c + 1)
            unit_cell.alignment  = Alignment(horizontal="right")
            total_cell.alignment = Alignment(horizontal="right")

            if up is not None:
                unit_cell.value          = up
                unit_cell.number_format  = usd_fmt if cur == "USD" else zar_fmt
                zar_eq = up * usd_rate if cur == "USD" else up
                if best_v is not None and abs(zar_eq - best_v) < 0.01:
                    unit_cell.font = bold10
                elif worst_v is not None and abs(zar_eq - worst_v) < 0.01:
                    unit_cell.font = faint10
                else:
                    unit_cell.font = norm10

                total_zar = (up * usd_rate if cur == "USD" else up) * qty
                total_cell.value          = total_zar
                total_cell.number_format  = zar_fmt
                total_cell.font           = grey9
            else:
                unit_cell.value  = "—"; unit_cell.font  = Font(name="Arial", size=10, color="DDDDDD")
                total_cell.value = "—"; total_cell.font = Font(name="Arial", size=10, color="DDDDDD")

        ws.row_dimensions[row].height = 16
        row += 1

    # Column widths
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 5
    for i in range(n):
        c = 4 + i * 2
        ws.column_dimensions[get_column_letter(c)].width     = 14
        ws.column_dimensions[get_column_letter(c + 1)].width = 14

    ws.freeze_panes = "A5"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ─── Ranking helper ────────────────────────────────────────────────────────────
def rank_entries(entries: dict, supplier_data: list, usd_rate: float):
    """Return (best_idx, worst_idx) as ints, or None if <2 prices."""
    zar_vals = {}
    for i, sup in enumerate(supplier_data):
        up = (entries.get(str(i)) or {}).get("unit_price")
        if up is not None:
            zar_vals[i] = up * usd_rate if sup["currency"] == "USD" else up
    if len(zar_vals) < 2:
        return None, None
    best_idx  = min(zar_vals, key=zar_vals.get)
    worst_idx = max(zar_vals, key=zar_vals.get)
    return best_idx, worst_idx


# ─── Session state ─────────────────────────────────────────────────────────────
def init_state():
    defaults = {
        "stage": "upload",      # upload | extracted | matched
        "supplier_data": [],    # list of extracted dicts
        "matched": [],          # matched parts list
        "usd_rate": 18.5,
        "api_key": st.secrets.get("ANTHROPIC_API_KEY", ""),
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_state()


# ─── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### ⚙️ Settings")
    if not st.secrets.get("ANTHROPIC_API_KEY", ""):
        st.session_state.api_key = st.text_input(
            "Anthropic API Key", type="password",
            value=st.session_state.api_key,
            help="Needed to extract and match parts from PDFs",
        )
    else:
        st.session_state.api_key = st.secrets["ANTHROPIC_API_KEY"]
        st.caption("🔑 API key loaded from secrets")
    st.session_state.usd_rate = st.number_input(
        "USD → ZAR rate", min_value=1.0, max_value=100.0,
        value=st.session_state.usd_rate, step=0.1, format="%.2f",
    )
    st.divider()
    if st.session_state.stage != "upload":
        if st.button("🔄 Start over", use_container_width=True):
            st.session_state.stage        = "upload"
            st.session_state.supplier_data = []
            st.session_state.matched       = []
            st.rerun()
    st.markdown("""
**How it works**
1. Upload 2–4 supplier PDF quotes
2. Claude extracts every parts line
3. Parts are matched across suppliers
4. Compare unit prices side by side
5. Download as Excel

**Bold** = lowest unit price  
Faded = highest unit price  
Comparison converts all prices to ZAR
""")


# ─── Main UI ───────────────────────────────────────────────────────────────────
st.title("🔧 Parts Quote Comparator")

# ══════════════════════════════════════════════════════════════════════════════
# STAGE 1 – UPLOAD
# ══════════════════════════════════════════════════════════════════════════════
if st.session_state.stage == "upload":
    st.markdown("Upload between **2 and 4** supplier quote PDFs. Claude will extract all parts and match them automatically.")
    st.divider()

    uploaded = st.file_uploader(
        "Drop supplier PDFs here",
        type="pdf",
        accept_multiple_files=True,
        label_visibility="collapsed",
    )

    if uploaded:
        if len(uploaded) < 2:
            st.warning("Please upload at least 2 supplier quotes to compare.")
        elif len(uploaded) > 4:
            st.warning("Maximum 4 suppliers supported. Please remove some files.")
        else:
            st.success(f"{len(uploaded)} files ready")
            for f in uploaded:
                st.caption(f"📄 {f.name}  ({f.size / 1024:.0f} KB)")

            st.divider()
            if st.button("Extract & Compare →", type="primary", use_container_width=True):
                supplier_data = []
                errors = []

                progress = st.progress(0, text="Extracting parts from PDFs…")
                for i, f in enumerate(uploaded):
                    progress.progress((i) / len(uploaded), text=f"Extracting: {f.name}")
                    try:
                        data = extract_pdf(f.read())
                        data["_filename"] = f.name
                        supplier_data.append(data)
                    except Exception as e:
                        errors.append(f"{f.name}: {e}")

                if errors:
                    for err in errors:
                        st.error(err)

                if len(supplier_data) >= 2:
                    progress.progress(0.85, text="Matching parts across suppliers…")
                    try:
                        matched = match_parts(supplier_data)
                        st.session_state.supplier_data = supplier_data
                        st.session_state.matched       = matched
                        st.session_state.stage         = "matched"
                        progress.progress(1.0, text="Done!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Matching failed: {e}")
                else:
                    st.error("Could not extract enough data. Check your API key and PDFs.")


# ══════════════════════════════════════════════════════════════════════════════
# STAGE 2 – COMPARISON TABLE
# ══════════════════════════════════════════════════════════════════════════════
elif st.session_state.stage == "matched":
    supplier_data = st.session_state.supplier_data
    matched       = st.session_state.matched
    usd_rate      = st.session_state.usd_rate
    n             = len(supplier_data)

    # ── Top bar ──────────────────────────────────────────────────────────────
    col_title, col_dl = st.columns([3, 1])
    with col_title:
        st.markdown(f"**{len(matched)} parts** matched across **{n} suppliers**")
    with col_dl:
        try:
            xl = build_excel(matched, supplier_data, usd_rate)
            st.download_button(
                "↓ Download Excel",
                data=xl,
                file_name="parts-quote-comparison.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"Excel error: {e}")

    st.divider()

    # ── Supplier header row ───────────────────────────────────────────────────
    # Fixed columns: description (wider) + qty, then 2 cols per supplier
    desc_w  = 3
    qty_w   = 1
    sup_w   = 3   # each supplier = unit col + total col, weight 3 total

    header_cols = st.columns([desc_w, qty_w] + [sup_w] * n)
    header_cols[0].markdown('<div class="col-label">Part</div>', unsafe_allow_html=True)
    header_cols[1].markdown('<div class="col-label" style="text-align:center">Qty</div>', unsafe_allow_html=True)
    for i, sup in enumerate(supplier_data):
        with header_cols[2 + i]:
            st.markdown(
                f'<p class="supplier-name">{sup["supplier_name"]}</p>'
                f'<p class="supplier-ref">{sup["invoice_ref"]}</p>'
                f'<div style="display:flex;gap:0;margin-top:4px">'
                f'<div class="col-label" style="flex:1">Unit ({sup["currency"]})</div>'
                f'<div class="col-label" style="flex:1;text-align:right">Total (ZAR)</div>'
                f'</div>',
                unsafe_allow_html=True,
            )

    st.markdown('<hr class="divider">', unsafe_allow_html=True)

    # ── Parts rows ────────────────────────────────────────────────────────────
    current_cat = None

    for part in matched:
        cat = part.get("category", "Other")

        # Category divider
        if cat != current_cat:
            current_cat = cat
            st.markdown(f'<div class="cat-header">{cat}</div>', unsafe_allow_html=True)

        entries   = part.get("entries", {})
        qty       = part.get("qty") or 1
        best_idx, worst_idx = rank_entries(entries, supplier_data, usd_rate)

        row_cols = st.columns([desc_w, qty_w] + [sup_w] * n)

        # Description column
        with row_cols[0]:
            codes_html = ""
            for i, sup in enumerate(supplier_data):
                pc = (entries.get(str(i)) or {}).get("part_code")
                if pc:
                    label = ["PCH", "RS", "EBS", "S4"][i] if i < 4 else str(i)
                    codes_html += f'<span class="part-code" style="margin-right:8px"><span style="color:#ddd">{label}:</span> {pc}</span>'
            notes = part.get("notes") or ""
            st.markdown(
                f'<p class="part-desc">{part.get("description","")}</p>'
                + (f'<div style="margin-top:2px">{codes_html}</div>' if codes_html else "")
                + (f'<p class="part-notes" style="margin-top:2px">{notes}</p>' if notes else ""),
                unsafe_allow_html=True,
            )

        # Qty column
        with row_cols[1]:
            st.markdown(
                f'<div style="text-align:center;font-size:0.85rem;color:#999;padding-top:2px">{qty}</div>',
                unsafe_allow_html=True,
            )

        # Supplier price columns
        for i, sup in enumerate(supplier_data):
            e  = entries.get(str(i)) or {}
            up = e.get("unit_price")
            cur = sup["currency"]

            with row_cols[2 + i]:
                if up is not None:
                    # Format unit price
                    if cur == "USD":
                        unit_str = f"${up:,.2f}"
                    else:
                        unit_str = f"R\u00a0{up:,.2f}"

                    # ZAR equivalent for total
                    zar_unit = up * usd_rate if cur == "USD" else up
                    total_zar = zar_unit * qty
                    total_str = f"R\u00a0{total_zar:,.2f}"

                    # Pick price class
                    if i == best_idx:
                        price_class = "price-best"
                    elif i == worst_idx:
                        price_class = "price-worst"
                    else:
                        price_class = "price-mid"

                    st.markdown(
                        f'<div style="display:flex;justify-content:space-between;align-items:baseline">'
                        f'  <div class="{price_class}">{unit_str}</div>'
                        f'  <div class="price-total">{total_str}</div>'
                        f'</div>',
                        unsafe_allow_html=True,
                    )
                else:
                    st.markdown(
                        '<div style="display:flex;justify-content:space-between">'
                        '<div class="price-none">—</div>'
                        '<div class="price-none">—</div>'
                        '</div>',
                        unsafe_allow_html=True,
                    )

        st.markdown('<hr class="divider">', unsafe_allow_html=True)

    st.caption(
        f"**Bold** = lowest unit price (ZAR equivalent) · Faded = highest · "
        f"USD converted at R{usd_rate:.2f} · "
        f"Adjust rate in sidebar"
    )

import streamlit as st
import pdfplumber
import re
import io
import pandas as pd
from difflib import SequenceMatcher
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ── Page config ────────────────────────────────────────────────────────────────
st.set_page_config(page_title="Parts Quote Comparator", page_icon="🔧", layout="wide")

st.markdown("""
<style>
    .block-container { padding-top: 1.5rem; max-width: 1400px; }
    .sup-name  { font-weight: 700; font-size: 0.92rem; margin: 0 0 1px 0; }
    .sup-ref   { font-size: 0.72rem; color: #999; margin: 0; }
    .cat-row   { font-size: 0.68rem; font-weight: 700; text-transform: uppercase;
                 letter-spacing: 0.12em; color: #bbb; padding: 8px 0 2px; }
    .part-name { font-size: 0.85rem; font-weight: 600; color: #111; margin: 0; }
    .part-code { font-family: monospace; font-size: 0.68rem; color: #bbb; margin: 0; }
    .part-note { font-size: 0.7rem; color: #bbb; margin: 0; }
    .col-lbl   { font-size: 0.65rem; text-transform: uppercase; letter-spacing: 0.08em; color: #bbb; }
    .p-best    { font-size: 0.88rem; font-weight: 700; color: #111; text-align: right; }
    .p-mid     { font-size: 0.88rem; color: #444; text-align: right; }
    .p-worst   { font-size: 0.88rem; color: #ccc; text-align: right; }
    .p-none    { font-size: 0.88rem; color: #e8e8e8; text-align: right; }
    .p-total   { font-size: 0.72rem; color: #aaa; text-align: right; }
    hr.div     { border: none; border-top: 1px solid #f0f0f0; margin: 3px 0; }
    .match-tag { font-size: 0.6rem; color: #ccc; font-style: italic; }
</style>
""", unsafe_allow_html=True)


# ── PDF parsing ────────────────────────────────────────────────────────────────
def extract_text(pdf_bytes):
    text_pages = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            text_pages.append(page.extract_text() or "")
    return "\n".join(text_pages)


def detect_supplier_info(text, filename):
    """Best-effort extraction of supplier name, invoice ref and currency."""
    name = filename.replace(".pdf", "").replace("_", " ").strip()
    ref  = ""
    currency = "ZAR"

    # Common patterns for invoice/quote numbers
    for pattern in [
        r"(?:Invoice|Quote|Estimate|WIP|Job)\s*(?:No\.?|Number|#)?\s*[:\-]?\s*([A-Z0-9\-/]+)",
        r"(?:Quote|Est\.?)\s*#\s*([A-Z0-9\-]+)",
    ]:
        m = re.search(pattern, text, re.IGNORECASE)
        if m:
            ref = m.group(1).strip()
            break

    # Date
    date_m = re.search(r"\b(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})\b", text)
    if date_m:
        ref = (ref + " · " + date_m.group(1)) if ref else date_m.group(1)

    # Currency hint
    if re.search(r"\$\s*[\d,]+|\bUSD\b", text):
        currency = "USD"
    elif re.search(r"€\s*[\d,]+|\bEUR\b", text):
        currency = "EUR"
    elif re.search(r"£\s*[\d,]+|\bGBP\b", text):
        currency = "GBP"

    # Try to get a better supplier name from common header patterns
    for pattern in [
        r"^([A-Z][A-Za-z &\(\)]+(?:Pty|Ltd|CC|Inc|Corp|GmbH|BV)[^\n]*)",
        r"(?:From|Supplier|Vendor)\s*:\s*([^\n]+)",
    ]:
        m = re.search(pattern, text, re.MULTILINE)
        if m:
            candidate = m.group(1).strip()
            if 3 < len(candidate) < 60:
                name = candidate
                break

    return name, ref, currency


def parse_parts(text, currency):
    """
    Extract parts rows from raw PDF text.
    Returns list of dicts: {description, part_code, qty, unit_price, category, notes}
    """
    parts = []
    lines = text.split("\n")

    # Currency symbol patterns
    price_pat = re.compile(r"[\$R€£]?\s*([\d\s]{1,3}(?:[,\s]\d{3})*(?:[.,]\d{1,2})?)\s*$")
    # Part code: alphanumeric with spaces/dashes, 4-20 chars
    code_pat  = re.compile(r"\b([A-Z0-9]{2,6}(?:[\s\-][A-Z0-9]{2,8}){0,4})\b")

    current_category = "General"
    CATEGORY_KEYWORDS = {
        "engine":     "Engine",
        "bearing":    "Engine Bearings",
        "gasket":     "Gaskets & Seals",
        "seal":       "Gaskets & Seals",
        "timing":     "Timing",
        "chain":      "Timing",
        "valve":      "Valvetrain",
        "rocker":     "Valvetrain",
        "camshaft":   "Valvetrain",
        "ignition":   "Ignition",
        "spark":      "Ignition",
        "plug":       "Ignition",
        "belt":       "Belts",
        "perfor":     "Performance",
        "piston":     "Performance",
        "flywheel":   "Performance",
        "clutch":     "Performance",
        "electric":   "Electrical",
        "sensor":     "Electrical",
        "switch":     "Electrical",
        "body":       "Body & Seals",
        "door":       "Body & Seals",
        "window":     "Body & Seals",
        "light":      "Body & Seals",
        "lens":       "Body & Seals",
        "suspension": "Suspension",
        "shock":      "Suspension",
        "spring":     "Suspension",
        "brake":      "Brakes",
        "hose":       "Hoses & Pipes",
        "pipe":       "Hoses & Pipes",
    }

    def guess_category(desc):
        dl = desc.lower()
        for kw, cat in CATEGORY_KEYWORDS.items():
            if kw in dl:
                return cat
        return current_category

    def clean_price(s):
        s = re.sub(r"[^\d.,]", "", s)
        # Handle formats: 1,234.56 or 1 234,56 or 1234.56
        s = re.sub(r"\s", "", s)
        if s.count(",") == 1 and s.count(".") == 0:
            # Could be 1,234 (thousands) or 1,23 (decimal)
            parts_s = s.split(",")
            if len(parts_s[1]) == 2:
                s = s.replace(",", ".")
            else:
                s = s.replace(",", "")
        elif s.count(",") > 1:
            s = s.replace(",", "")
        try:
            return float(s)
        except:
            return None

    # ── Try table extraction first (works for well-structured PDFs) ──
    with pdfplumber.open(io.BytesIO(b"")) as _:
        pass  # just ensure import is fine

    # Row-based parsing: look for lines with a price at the end
    # and try to split out qty, part code, description
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line:
            i += 1
            continue

        # Skip obvious header/footer lines
        if re.match(r"^(page|date|invoice|estimate|quote|tel|fax|vat reg|po box|cnr|www|http|email|©)", line, re.IGNORECASE):
            i += 1
            continue

        # Price at end of line?
        # Match: anything  qty  price  OR  anything  price
        # Patterns like: "Bearing set    1    R 1,234.56" or "$1,234.56"
        row_match = re.match(
            r"^(.+?)\s+"                          # description (greedy)
            r"(\d+(?:\.\d+)?)\s+"                 # qty
            r"(?:[\$R€£]\s*)?([\d,\s]+\.\d{2})\s*$",  # price
            line
        )
        if not row_match:
            # Try without explicit qty (assume qty=1)
            row_match2 = re.match(
                r"^(.+?)\s+(?:[\$R€£]\s*)?([\d,\s]+\.\d{2})\s*$",
                line
            )
            if row_match2:
                raw_desc  = row_match2.group(1).strip()
                qty       = 1
                raw_price = row_match2.group(2)
            else:
                i += 1
                continue
        else:
            raw_desc  = row_match.group(1).strip()
            qty_str   = row_match.group(2)
            raw_price = row_match.group(3)
            try:
                qty = int(float(qty_str))
            except:
                qty = 1

        price = clean_price(raw_price)
        if price is None or price <= 0:
            i += 1
            continue

        # Skip lines that look like totals/summaries
        if re.search(r"\b(total|subtotal|vat|tax|surcharge|labour|labor|owing|paid)\b", raw_desc, re.IGNORECASE):
            i += 1
            continue

        # Extract part code from description
        part_code = None
        desc = raw_desc

        # Look for known part code patterns at start or end of description
        # Pattern 1: starts with alphanumeric code e.g. "993 103 147 15 Con rod bearing"
        code_at_start = re.match(r"^([A-Z0-9]{3,}(?:[\s\-][A-Z0-9]{2,}){0,4})\s+(.+)$", desc)
        # Pattern 2: ends with alphanumeric code
        code_at_end   = re.match(r"^(.+?)\s+([A-Z0-9]{3,}(?:[\s\-][A-Z0-9]{2,}){1,4})$", desc)

        if code_at_start and len(code_at_start.group(1)) >= 4:
            part_code = code_at_start.group(1).strip()
            desc      = code_at_start.group(2).strip()
        elif code_at_end and len(code_at_end.group(2)) >= 4:
            part_code = code_at_end.group(2).strip()
            desc      = code_at_end.group(1).strip()

        # Unit price: if we have qty > 1, assume the price shown is unit price
        # (most quotes show unit price; some show totals — hard to know without context)
        unit_price = price

        cat = guess_category(desc)

        parts.append({
            "description": desc,
            "part_code":   part_code,
            "qty":         qty,
            "unit_price":  unit_price,
            "category":    cat,
            "notes":       "",
        })
        i += 1

    return parts


# ── Matching logic ─────────────────────────────────────────────────────────────
def normalise(s):
    if not s:
        return ""
    s = s.lower().strip()
    s = re.sub(r"[^a-z0-9 ]", " ", s)
    s = re.sub(r"\s+", " ", s)
    return s


def similarity(a, b):
    return SequenceMatcher(None, normalise(a), normalise(b)).ratio()


def match_parts_across_suppliers(all_suppliers):
    """
    Returns a list of matched groups:
    [{ description, category, qty, entries: {0: {part_code, unit_price}, 1: ...} }]
    """
    n = len(all_suppliers)
    used = [set() for _ in range(n)]
    groups = []

    # Anchor on supplier 0; find best matches in others
    for i0, part0 in enumerate(all_suppliers[0]["parts"]):
        if i0 in used[0]:
            continue
        group = {
            "description": part0["description"],
            "category":    part0["category"],
            "qty":         part0["qty"],
            "match_type":  "anchor",
            "entries": {
                0: {"part_code": part0["part_code"], "unit_price": part0["unit_price"]}
            }
        }
        used[0].add(i0)

        for si in range(1, n):
            best_score = 0
            best_j     = None
            best_type  = None

            for j, partj in enumerate(all_suppliers[si]["parts"]):
                if j in used[si]:
                    continue

                # 1. Exact part code match
                if part0["part_code"] and partj["part_code"]:
                    c0 = normalise(part0["part_code"])
                    cj = normalise(partj["part_code"])
                    if c0 == cj and len(c0) > 2:
                        best_score = 1.0
                        best_j     = j
                        best_type  = "code"
                        break  # exact — stop looking

                # 2. Description similarity
                score = similarity(part0["description"], partj["description"])
                if score > best_score and score > 0.55:
                    best_score = score
                    best_j     = j
                    best_type  = f"desc ({score:.0%})"

            if best_j is not None:
                partj = all_suppliers[si]["parts"][best_j]
                group["entries"][si] = {"part_code": partj["part_code"], "unit_price": partj["unit_price"]}
                group["match_type"]  = best_type
                used[si].add(best_j)
            else:
                group["entries"][si] = {"part_code": None, "unit_price": None}

        groups.append(group)

    # Add any unmatched parts from other suppliers
    for si in range(1, n):
        for j, partj in enumerate(all_suppliers[si]["parts"]):
            if j in used[si]:
                continue
            group = {
                "description": partj["description"],
                "category":    partj["category"],
                "qty":         partj["qty"],
                "match_type":  "unmatched",
                "entries": {},
            }
            for k in range(n):
                group["entries"][k] = {"part_code": None, "unit_price": None}
            group["entries"][si] = {"part_code": partj["part_code"], "unit_price": partj["unit_price"]}
            groups.append(group)

    # Sort by category then description
    groups.sort(key=lambda g: (g["category"], g["description"].lower()))
    return groups


# ── Ranking ────────────────────────────────────────────────────────────────────
def rank_entries(entries, supplier_data, usd_rate):
    zar = {}
    for i, sup in enumerate(supplier_data):
        up = (entries.get(i) or {}).get("unit_price")
        if up is not None:
            zar[i] = up * usd_rate if sup["currency"] == "USD" else up
    if len(zar) < 2:
        return None, None
    return min(zar, key=zar.get), max(zar, key=zar.get)


# ── Excel export ───────────────────────────────────────────────────────────────
def build_excel(groups, supplier_data, usd_rate):
    wb = Workbook()
    ws = wb.active
    ws.title = "Quote Comparison"

    n         = len(supplier_data)
    white     = Font(name="Arial", color="FFFFFF", bold=True, size=10)
    hdr_fill  = PatternFill("solid", fgColor="111111")
    bold10    = Font(name="Arial", bold=True, size=10)
    norm10    = Font(name="Arial", size=10)
    dim9      = Font(name="Arial", size=9, color="AAAAAA")
    grey9     = Font(name="Arial", size=9, color="999999")
    faint10   = Font(name="Arial", size=10, color="CCCCCC")
    cat_fill  = PatternFill("solid", fgColor="F7F7F7")
    cat_font  = Font(name="Arial", bold=True, size=9, color="999999")
    zar_fmt   = '"R "  #,##0.00'
    usd_fmt   = '"$"#,##0.00'

    # Row 1 title
    last = get_column_letter(3 + n * 2)
    ws.merge_cells(f"A1:{last}1")
    ws["A1"] = "Parts Quote Comparator"
    ws["A1"].font = Font(name="Arial", bold=True, size=13)
    ws.row_dimensions[1].height = 22

    # Row 2 supplier names
    for lbl, col in [("Category", 1), ("Part / Description", 2), ("Qty", 3)]:
        c = ws.cell(2, col, lbl)
        c.font = white; c.fill = hdr_fill
    for i, sup in enumerate(supplier_data):
        c1 = 4 + i * 2
        ws.merge_cells(f"{get_column_letter(c1)}2:{get_column_letter(c1+1)}2")
        cell = ws.cell(2, c1, sup["name"])
        cell.font = white; cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 18

    # Row 3 refs
    for i, sup in enumerate(supplier_data):
        c1 = 4 + i * 2
        ws.merge_cells(f"{get_column_letter(c1)}3:{get_column_letter(c1+1)}3")
        cell = ws.cell(3, c1, sup["ref"])
        cell.font = Font(name="Arial", size=8, italic=True, color="777777")
    ws.row_dimensions[3].height = 13

    # Row 4 unit/total labels
    for i, sup in enumerate(supplier_data):
        c1 = 4 + i * 2
        ws.cell(4, c1,   f"Unit ({sup['currency']})").font = Font(name="Arial", size=8, bold=True, color="888888")
        ws.cell(4, c1+1, "Total (ZAR)").font              = Font(name="Arial", size=8, bold=True, color="888888")
        ws.cell(4, c1).alignment   = Alignment(horizontal="right")
        ws.cell(4, c1+1).alignment = Alignment(horizontal="right")
    ws.row_dimensions[4].height = 13

    row = 5
    current_cat = None
    for g in groups:
        cat = g.get("category", "Other")
        if cat != current_cat:
            current_cat = cat
            ws.merge_cells(f"A{row}:{last}{row}")
            cell = ws.cell(row, 1, cat.upper())
            cell.font = cat_font; cell.fill = cat_fill
            ws.row_dimensions[row].height = 15
            row += 1

        entries = g["entries"]
        qty = g.get("qty") or 1

        zar_vals = {}
        for i, sup in enumerate(supplier_data):
            up = (entries.get(i) or {}).get("unit_price")
            if up is not None:
                zar_vals[i] = up * usd_rate if sup["currency"] == "USD" else up
        valid = list(zar_vals.values())
        best_v  = min(valid) if len(valid) >= 2 else None
        worst_v = max(valid) if len(valid) >= 2 else None

        ws.cell(row, 1, cat).font = dim9
        ws.cell(row, 2, g["description"]).font = norm10
        ws.cell(row, 2).alignment = Alignment(wrap_text=True)
        qc = ws.cell(row, 3, qty)
        qc.font = norm10; qc.alignment = Alignment(horizontal="center")

        for i, sup in enumerate(supplier_data):
            c1 = 4 + i * 2
            e  = entries.get(i) or {}
            up = e.get("unit_price")
            cur = sup["currency"]
            uc = ws.cell(row, c1)
            tc = ws.cell(row, c1 + 1)
            uc.alignment = Alignment(horizontal="right")
            tc.alignment = Alignment(horizontal="right")
            if up is not None:
                uc.value = up
                uc.number_format = usd_fmt if cur == "USD" else zar_fmt
                zar_eq = up * usd_rate if cur == "USD" else up
                if best_v is not None and abs(zar_eq - best_v) < 0.01:
                    uc.font = bold10
                elif worst_v is not None and abs(zar_eq - worst_v) < 0.01:
                    uc.font = faint10
                else:
                    uc.font = norm10
                tc.value = zar_eq * qty
                tc.number_format = zar_fmt
                tc.font = grey9
            else:
                uc.value = "—"; uc.font = Font(name="Arial", size=10, color="DDDDDD")
                tc.value = "—"; tc.font = Font(name="Arial", size=10, color="DDDDDD")
        ws.row_dimensions[row].height = 16
        row += 1

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 5
    for i in range(n):
        ws.column_dimensions[get_column_letter(4 + i * 2)].width     = 14
        ws.column_dimensions[get_column_letter(4 + i * 2 + 1)].width = 14
    ws.freeze_panes = "A5"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── Session state ──────────────────────────────────────────────────────────────
for k, v in {"stage": "upload", "supplier_data": [], "groups": [], "usd_rate": 18.5}.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ── Sidebar ────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### ⚙️ Settings")
    st.session_state.usd_rate = st.number_input(
        "USD → ZAR rate", min_value=1.0, max_value=100.0,
        value=float(st.session_state.usd_rate), step=0.1, format="%.2f"
    )
    st.divider()
    if st.session_state.stage != "upload":
        if st.button("🔄 Start over", use_container_width=True):
            st.session_state.stage         = "upload"
            st.session_state.supplier_data = []
            st.session_state.groups        = []
            st.rerun()
    st.markdown("""
**How it works**
1. Upload 2–4 supplier PDF quotes
2. Parts are extracted automatically
3. Matched by part code, then description
4. Compare unit prices side by side
5. Download as Excel

**Bold** = lowest unit price  
Faded = highest unit price  
All prices compared in ZAR
""")


# ── Main ───────────────────────────────────────────────────────────────────────
st.title("🔧 Parts Quote Comparator")

# ══ STAGE: UPLOAD ══
if st.session_state.stage == "upload":
    st.markdown("Upload **2–4 supplier quote PDFs**. Parts are extracted and matched automatically — no AI, no API key required.")
    st.divider()

    uploaded = st.file_uploader(
        "Drop PDFs here", type="pdf",
        accept_multiple_files=True,
        label_visibility="collapsed"
    )

    if uploaded:
        if len(uploaded) < 2:
            st.warning("Please upload at least 2 quotes to compare.")
        elif len(uploaded) > 4:
            st.warning("Maximum 4 suppliers. Please remove some files.")
        else:
            for f in uploaded:
                st.caption(f"📄 {f.name}  ({f.size/1024:.0f} KB)")
            st.divider()

            if st.button("Extract & Compare →", type="primary", use_container_width=True):
                supplier_data = []
                errors        = []
                prog = st.progress(0, text="Reading PDFs…")

                for idx, f in enumerate(uploaded):
                    prog.progress(idx / len(uploaded), text=f"Extracting: {f.name}")
                    try:
                        raw   = f.read()
                        text  = extract_text(raw)
                        name, ref, currency = detect_supplier_info(text, f.name)
                        parts = parse_parts(text, currency)

                        if not parts:
                            errors.append(f"⚠️ No parts found in **{f.name}** — the PDF may be scanned/image-based or have an unusual layout. Try copy-pasting the data manually.")
                        else:
                            supplier_data.append({
                                "name": name, "ref": ref,
                                "currency": currency, "parts": parts,
                                "filename": f.name,
                            })
                    except Exception as e:
                        errors.append(f"❌ {f.name}: {e}")

                for err in errors:
                    st.warning(err)

                if len(supplier_data) >= 2:
                    prog.progress(0.9, text="Matching parts…")
                    groups = match_parts_across_suppliers(supplier_data)
                    st.session_state.supplier_data = supplier_data
                    st.session_state.groups        = groups
                    st.session_state.stage         = "compare"
                    prog.progress(1.0, text="Done!")
                    st.rerun()
                elif supplier_data:
                    st.error("Need at least 2 PDFs with extractable text to compare.")


# ══ STAGE: COMPARE ══
elif st.session_state.stage == "compare":
    supplier_data = st.session_state.supplier_data
    groups        = st.session_state.groups
    usd_rate      = st.session_state.usd_rate
    n             = len(supplier_data)

    # ── Top bar ──
    c1, c2 = st.columns([4, 1])
    with c1:
        st.markdown(f"**{len(groups)} parts** across **{n} suppliers**")
    with c2:
        xl = build_excel(groups, supplier_data, usd_rate)
        st.download_button(
            "↓ Excel", data=xl,
            file_name="parts-quote-comparison.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    st.divider()

    # ── Column weights: desc + qty + n supplier pairs ──
    # Each supplier gets 2 sub-cols (unit, total) but we render as 1 st.column
    WEIGHTS = [3, 1] + [3] * n

    # Header
    hdr = st.columns(WEIGHTS)
    hdr[0].markdown('<div class="col-lbl">Part</div>', unsafe_allow_html=True)
    hdr[1].markdown('<div class="col-lbl" style="text-align:center">Qty</div>', unsafe_allow_html=True)
    for i, sup in enumerate(supplier_data):
        cur = sup["currency"]
        hdr[2 + i].markdown(
            f'<p class="sup-name">{sup["name"]}</p>'
            f'<p class="sup-ref">{sup["ref"]}</p>'
            f'<div style="display:flex;margin-top:4px">'
            f'<span class="col-lbl" style="flex:1">Unit ({cur})</span>'
            f'<span class="col-lbl" style="flex:1;text-align:right">Total (ZAR)</span>'
            f'</div>',
            unsafe_allow_html=True,
        )

    st.markdown('<hr class="div">', unsafe_allow_html=True)

    current_cat = None
    for g in groups:
        cat = g.get("category", "Other")
        if cat != current_cat:
            current_cat = cat
            st.markdown(f'<div class="cat-row">{cat}</div>', unsafe_allow_html=True)

        entries   = g["entries"]
        qty       = g.get("qty") or 1
        best_i, worst_i = rank_entries(entries, supplier_data, usd_rate)

        row = st.columns(WEIGHTS)

        # Description
        codes_html = ""
        for i in range(n):
            pc = (entries.get(i) or {}).get("part_code")
            if pc:
                lbl = ["PCH","RS","EBS","S4"][i] if i < 4 else str(i)
                codes_html += f'<span class="part-code" style="margin-right:8px"><span style="color:#ddd">{lbl}:</span> {pc}</span>'
        row[0].markdown(
            f'<p class="part-name">{g["description"]}</p>'
            + (f'<div style="margin-top:2px">{codes_html}</div>' if codes_html else ""),
            unsafe_allow_html=True,
        )

        # Qty
        row[1].markdown(
            f'<div style="text-align:center;font-size:0.85rem;color:#999;padding-top:3px">{qty}</div>',
            unsafe_allow_html=True,
        )

        # Supplier prices
        for i, sup in enumerate(supplier_data):
            e   = entries.get(i) or {}
            up  = e.get("unit_price")
            cur = sup["currency"]

            if up is not None:
                unit_str = f"${up:,.2f}" if cur == "USD" else f"R\u00a0{up:,.2f}"
                zar_unit = up * usd_rate if cur == "USD" else up
                total_str = f"R\u00a0{zar_unit * qty:,.2f}"

                if i == best_i:
                    cls = "p-best"
                elif i == worst_i:
                    cls = "p-worst"
                else:
                    cls = "p-mid"

                row[2 + i].markdown(
                    f'<div style="display:flex;justify-content:space-between;align-items:baseline">'
                    f'<span class="{cls}">{unit_str}</span>'
                    f'<span class="p-total">{total_str}</span>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
            else:
                row[2 + i].markdown(
                    '<div style="display:flex;justify-content:space-between">'
                    '<span class="p-none">—</span>'
                    '<span class="p-none">—</span>'
                    '</div>',
                    unsafe_allow_html=True,
                )

        st.markdown('<hr class="div">', unsafe_allow_html=True)

    st.caption(
        f"**Bold** = lowest unit price · Faded = highest · "
        f"USD→ZAR at R{usd_rate:.2f} · Parts matched by part code then description similarity"
    )

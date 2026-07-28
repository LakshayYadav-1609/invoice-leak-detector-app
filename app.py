"""
Invoice Leak Detector - MVP
============================
Upload invoices (CSV / Excel) -> detect where money is leaking -> get a rupee-tagged report.

Built for SMBs and CA firms. Runs fully offline on CSV/Excel (no API key needed).
Optional: Anthropic API is used ONLY if you enable PDF parsing (see parse_pdf_invoice()).

Run:
    python -m streamlit run app.py       (use this if pip.exe is blocked by Device Guard)
    streamlit run app.py                 (normal)
"""

import io
import math
from datetime import timedelta

import pandas as pd
import streamlit as st

# --------------------------------------------------------------------------------------
# PAGE CONFIG + THEME  (Porcelain / Boardroom: light bg, dark ink, emerald/blue accents)
# --------------------------------------------------------------------------------------
st.set_page_config(
    page_title="Invoice Leak Detector",
    page_icon="🧾",
    layout="wide",
    initial_sidebar_state="collapsed",
)

PORCELAIN_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Fraunces:ital,opsz,wght@0,9..144,600;0,9..144,700;1,9..144,600&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap');

/* hide Streamlit default chrome so it doesn't look like a dev tool */
#MainMenu {visibility:hidden;}
footer {visibility:hidden;}
[data-testid="stToolbar"] {display:none;}
[data-testid="stDecoration"] {display:none;}
[data-testid="stStatusWidget"] {display:none;}
.stApp > header {background:transparent;}
.block-container {padding-top:2.2rem; max-width:1080px;}

:root {
    --ink:      #14201b;
    --ink-soft: #40514a;
    --porcelain:#f7f5f0;
    --card:     #ffffff;
    --line:     #e4e0d7;
    --emerald:  #0f7a5a;
    --emerald-d:#0a5c43;
    --blue:     #1f5fa8;
    --amber:    #b57d16;
    --red:      #b23b3b;
}
html, body, [class*="css"], .stApp {
    font-family: "Inter", Calibri, Carlito, system-ui, sans-serif;
    color: var(--ink);
}
.stApp { background: var(--porcelain); }
section[data-testid="stSidebar"] { background: #f0ede5; border-right: 1px solid var(--line); }

h1, h2, h3 { color: var(--ink); font-family: "Fraunces", serif; font-weight: 600; letter-spacing: -0.015em; }
.mono { font-family: "IBM Plex Mono", monospace; }

.hero {
    background: var(--card);
    border: 1px solid var(--line);
    border-radius: 14px;
    padding: 30px 32px 28px;
    margin-bottom: 22px;
    position: relative;
    overflow: hidden;
    box-shadow: 0 1px 2px rgba(20,32,27,.04), 0 12px 32px rgba(20,32,27,.07);
}
.hero::before {
    content: ""; position: absolute; inset: 0 0 auto 0; height: 5px;
    background: linear-gradient(90deg, var(--emerald), var(--blue));
}
.hero-top { display: flex; align-items: center; gap: 13px; margin-bottom: 12px; }
.hero-logo { width: 34px; height: 34px; flex: none; }
.hero-name { font-family: "Fraunces", serif; font-weight: 700; font-size: 1.35rem; letter-spacing: -.01em; }
.hero h1 { margin: 0 0 8px 0; font-size: 2.1rem; line-height: 1.05; }
.hero h1 em { font-style: italic; color: var(--red); }
.hero p  { margin: 0; color: var(--ink-soft); font-size: 1.05rem; max-width: 62ch; }

.metric-card {
    background: var(--card);
    border: 1px solid var(--line);
    border-radius: 10px;
    padding: 18px 20px;
    height: 100%;
}
.metric-card .label { color: var(--ink-soft); font-size: 0.82rem; text-transform: uppercase; letter-spacing: 0.05em; }
.metric-card .value { font-size: 1.9rem; font-weight: 700; margin-top: 4px; }
.value.leak   { color: var(--red); }
.value.count  { color: var(--blue); }
.value.clean  { color: var(--emerald); }

.finding {
    background: var(--card);
    border: 1px solid var(--line);
    border-radius: 9px;
    padding: 14px 16px;
    margin-bottom: 10px;
}
.finding .cat {
    display: inline-block; font-size: 0.72rem; font-weight: 700; text-transform: uppercase;
    letter-spacing: 0.04em; padding: 2px 9px; border-radius: 20px; margin-bottom: 6px;
}
.sev-high { background: #f6e2e2; color: var(--red); }
.sev-med  { background: #f6ecd6; color: var(--amber); }
.sev-low  { background: #dceee7; color: var(--emerald-d); }
.finding .amt { float: right; font-weight: 700; color: var(--red); font-size: 1.05rem; }
.finding .desc { color: var(--ink-soft); font-size: 0.95rem; margin-top: 2px; }
.finding .ref  { color: var(--ink); font-weight: 600; }

.stButton>button {
    background: var(--emerald); color: #fff; border: none; border-radius: 8px;
    padding: 0.5rem 1.1rem; font-weight: 600;
}
.stButton>button:hover { background: var(--emerald-d); color: #fff; }
.stDownloadButton>button {
    background: var(--blue); color:#fff; border:none; border-radius:8px; font-weight:600;
}
.footer-note { color: var(--ink-soft); font-size: 0.85rem; margin-top: 26px; }
.opt-title { font-weight: 700; font-size: 1.02rem; margin-bottom: 4px; color: var(--ink); }
.opt-cap { color: var(--ink-soft); font-size: 0.9rem; min-height: 2.6em; margin-bottom: 10px; }
.brand-footer {
    margin-top: 34px; padding-top: 20px; border-top: 1px solid var(--line); text-align: center;
}
.brand-footer .bf-name {
    font-family: "Fraunces", serif; font-weight: 700; font-size: 1.05rem; color: var(--ink);
}
.brand-footer .bf-tag { color: var(--emerald-d); font-style: italic; font-weight: 600; }
.brand-footer .bf-maker { color: var(--ink-soft); font-size: 0.85rem; margin-top: 4px; letter-spacing: .02em; }
.cta-box {
    background: var(--card); border: 1px solid var(--line); border-left: 5px solid var(--blue);
    border-radius: 10px; padding: 16px 20px; margin-top: 22px; font-size: 1rem;
}
.cta-box a { color: var(--blue); font-weight: 700; text-decoration: none; white-space: nowrap; }
.cta-box a:hover { text-decoration: underline; }
</style>
"""
st.markdown(PORCELAIN_CSS, unsafe_allow_html=True)


# --------------------------------------------------------------------------------------
# COLUMN MAPPING  (accept messy real-world headers)
# --------------------------------------------------------------------------------------
COLUMN_ALIASES = {
    "invoice_number": ["invoice_number", "invoice no", "invoice_no", "invoiceno", "bill no",
                        "bill_no", "inv no", "inv_no", "invoice", "invoice number", "voucher no"],
    "invoice_date":   ["invoice_date", "date", "invoice date", "bill date", "bill_date", "inv date"],
    "vendor":         ["vendor", "supplier", "party", "vendor_name", "supplier_name",
                       "party name", "party_name", "seller", "vendor name"],
    "taxable_amount": ["taxable_amount", "taxable value", "taxable_value", "base amount",
                       "base_amount", "taxable", "amount", "net amount", "net_amount", "value"],
    "gst_rate":       ["gst_rate", "gst %", "gst_percent", "tax rate", "tax_rate", "gst rate", "gst%"],
    "gst_amount":     ["gst_amount", "gst amount", "tax amount", "tax_amount", "gst", "tax", "igst",
                       "total tax", "total_tax"],
    "total_amount":   ["total_amount", "total", "grand total", "grand_total", "invoice value",
                       "invoice_value", "total amount", "net payable", "amount payable"],
    "po_number":      ["po_number", "po no", "po_no", "po number", "purchase order"],
    "po_rate":        ["po_rate", "po price", "po_price", "contract rate", "contract_rate", "agreed rate"],
    "rate":           ["rate", "unit price", "unit_price", "price", "rate per unit"],
    "quantity":       ["quantity", "qty", "billed qty", "billed_qty", "invoiced qty"],
    "ordered_qty":    ["ordered_qty", "ordered qty", "po qty", "po_qty", "order quantity"],
    "received_qty":   ["received_qty", "received qty", "grn qty", "grn_qty", "delivered qty"],
}

VALID_GST_SLABS = [0, 0.25, 3, 5, 12, 18, 28]


def normalize_columns(df: pd.DataFrame):
    """Map messy headers -> canonical names. Returns (renamed_df, mapping_used)."""
    lower_map = {c.strip().lower(): c for c in df.columns}
    rename, used = {}, {}
    for canonical, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if alias in lower_map:
                rename[lower_map[alias]] = canonical
                used[canonical] = lower_map[alias]
                break
    return df.rename(columns=rename), used


def to_num(series):
    if series is None:
        return None
    return pd.to_numeric(
        series.astype(str).str.replace(",", "", regex=False).str.replace("₹", "", regex=False).str.strip(),
        errors="coerce",
    )


def rupees(x):
    try:
        return f"₹{x:,.0f}"
    except Exception:
        return "₹0"


# --------------------------------------------------------------------------------------
# LEAK DETECTION ENGINE
# --------------------------------------------------------------------------------------
def detect_leaks(df: pd.DataFrame):
    """Return list of findings. Each finding is a dict with category, ref, desc, amount, severity."""
    findings = []
    cols = set(df.columns)

    # numeric coercions
    taxable = to_num(df["taxable_amount"]) if "taxable_amount" in cols else None
    gst_amt = to_num(df["gst_amount"]) if "gst_amount" in cols else None
    gst_rate = to_num(df["gst_rate"]) if "gst_rate" in cols else None
    total = to_num(df["total_amount"]) if "total_amount" in cols else None
    rate = to_num(df["rate"]) if "rate" in cols else None
    po_rate = to_num(df["po_rate"]) if "po_rate" in cols else None
    qty = to_num(df["quantity"]) if "quantity" in cols else None
    ordered = to_num(df["ordered_qty"]) if "ordered_qty" in cols else None
    received = to_num(df["received_qty"]) if "received_qty" in cols else None

    def ref(i):
        parts = []
        if "invoice_number" in cols:
            parts.append(str(df.iloc[i]["invoice_number"]))
        if "vendor" in cols:
            parts.append(str(df.iloc[i]["vendor"]))
        return " · ".join(parts) if parts else f"Row {i + 1}"

    # ---- 1. Duplicate invoice numbers -------------------------------------------------
    if "invoice_number" in cols:
        dupes = df[df.duplicated(subset=["invoice_number"], keep=False)]
        seen = set()
        for inv, grp in dupes.groupby("invoice_number"):
            if inv in seen:
                continue
            seen.add(inv)
            amt = 0
            if total is not None:
                amt = total[grp.index[1:]].sum()  # money at risk = the repeat payments
            findings.append({
                "category": "Duplicate Invoice",
                "ref": f"Invoice {inv} appears {len(grp)} times",
                "desc": "Same invoice number billed multiple times - likely double payment.",
                "amount": float(amt) if not math.isnan(amt) else 0.0,
                "severity": "high",
            })

    # ---- 2. Duplicate by vendor+total+near-date --------------------------------------
    if {"vendor", "total_amount"}.issubset(cols) and total is not None:
        tmp = df.copy()
        tmp["_total"] = total
        if "invoice_date" in cols:
            tmp["_date"] = pd.to_datetime(tmp["invoice_date"], errors="coerce", dayfirst=True)
        grouped = tmp.groupby(["vendor", "_total"])
        for (vendor, amt), grp in grouped:
            if len(grp) < 2 or pd.isna(amt) or amt == 0:
                continue
            # if we already caught them by invoice number, skip
            if "invoice_number" in cols and grp["invoice_number"].nunique() < len(grp):
                continue
            near = True
            if "_date" in tmp.columns and grp["_date"].notna().all():
                span = (grp["_date"].max() - grp["_date"].min())
                near = span <= timedelta(days=30)
            if near:
                findings.append({
                    "category": "Possible Duplicate Payment",
                    "ref": f"{vendor} - {len(grp)} invoices of {rupees(amt)}",
                    "desc": "Identical amount to same vendor within 30 days. Verify these aren't the same bill paid twice.",
                    "amount": float(amt) * (len(grp) - 1),
                    "severity": "high",
                })

    # ---- 3. Invalid GST rate ----------------------------------------------------------
    if gst_rate is not None:
        for i, r in gst_rate.items():
            if pd.isna(r):
                continue
            if not any(abs(r - slab) < 0.01 for slab in VALID_GST_SLABS):
                findings.append({
                    "category": "Invalid GST Rate",
                    "ref": ref(i),
                    "desc": f"GST rate {r}% is not a valid slab (0/5/12/18/28). Check for wrong tax entry.",
                    "amount": 0.0,
                    "severity": "med",
                })

    # ---- 4. GST amount mismatch -------------------------------------------------------
    if gst_rate is not None and gst_amt is not None and taxable is not None:
        expected = taxable * gst_rate / 100.0
        diff = (gst_amt - expected)
        for i in df.index:
            if pd.isna(diff[i]):
                continue
            if abs(diff[i]) > max(1.0, 0.01 * (expected[i] if not pd.isna(expected[i]) else 0)):
                findings.append({
                    "category": "GST Amount Mismatch",
                    "ref": ref(i),
                    "desc": f"GST charged {rupees(gst_amt[i])} vs expected {rupees(expected[i])} "
                            f"({gst_rate[i]}% of {rupees(taxable[i])}).",
                    "amount": abs(float(diff[i])),
                    "severity": "med",
                })

    # ---- 5. Total mismatch (rounding / calc error) -----------------------------------
    if total is not None and taxable is not None and gst_amt is not None:
        expected_total = taxable + gst_amt
        diff = total - expected_total
        for i in df.index:
            if pd.isna(diff[i]):
                continue
            if abs(diff[i]) > 1.0:
                findings.append({
                    "category": "Total Mismatch",
                    "ref": ref(i),
                    "desc": f"Invoice total {rupees(total[i])} ≠ taxable + GST ({rupees(expected_total[i])}). "
                            f"Difference {rupees(diff[i])}.",
                    "amount": abs(float(diff[i])),
                    "severity": "low" if abs(diff[i]) < 100 else "med",
                })

    # ---- 6. PO price overcharge -------------------------------------------------------
    if rate is not None and po_rate is not None:
        over = rate - po_rate
        q = qty if qty is not None else pd.Series(1, index=df.index)
        for i in df.index:
            if pd.isna(over[i]) or over[i] <= 0:
                continue
            leak = over[i] * (q[i] if not pd.isna(q[i]) else 1)
            findings.append({
                "category": "PO Price Overcharge",
                "ref": ref(i),
                "desc": f"Billed rate {rupees(rate[i])} > agreed PO rate {rupees(po_rate[i])}. "
                        f"Overcharge on {int(q[i]) if not pd.isna(q[i]) else 1} units.",
                "amount": float(leak),
                "severity": "high",
            })

    # ---- 7. Quantity mismatch (billed > received) ------------------------------------
    if received is not None:
        billed = qty if qty is not None else ordered
        if billed is not None:
            gap = billed - received
            unit = rate if rate is not None else pd.Series(float("nan"), index=df.index)
            for i in df.index:
                if pd.isna(gap[i]) or gap[i] <= 0:
                    continue
                leak = gap[i] * unit[i] if not pd.isna(unit[i]) else 0.0
                findings.append({
                    "category": "Quantity Mismatch",
                    "ref": ref(i),
                    "desc": f"Billed {billed[i]:g} units but only {received[i]:g} received. "
                            f"Paying for {gap[i]:g} extra.",
                    "amount": float(leak),
                    "severity": "high" if leak > 0 else "med",
                })

    # ---- 8. Statistical outlier (per vendor) -----------------------------------------
    if "vendor" in cols and total is not None:
        tmp = df.copy()
        tmp["_total"] = total
        for vendor, grp in tmp.groupby("vendor"):
            vals = grp["_total"].dropna()
            if len(vals) < 4:
                continue
            med = vals.median()
            std = vals.std()
            if std == 0 or pd.isna(std):
                continue
            for i, v in vals.items():
                if v > med + 3 * std and v > med * 2:
                    findings.append({
                        "category": "Unusual Amount",
                        "ref": ref(i),
                        "desc": f"{rupees(v)} is far above this vendor's typical {rupees(med)}. Worth a manual look.",
                        "amount": 0.0,
                        "severity": "low",
                    })

    # sort: high severity + big money first
    sev_order = {"high": 0, "med": 1, "low": 2}
    findings.sort(key=lambda f: (sev_order[f["severity"]], -f["amount"]))
    return findings


# --------------------------------------------------------------------------------------
# SAMPLE DATA  (so the app demos instantly with realistic leaks baked in)
# --------------------------------------------------------------------------------------
def sample_dataframe():
    data = [
        # invoice_number, date, vendor, taxable, gst_rate, gst_amount, total, rate, qty, received_qty, po_rate
        ["INV-1001", "2026-06-02", "Sharma Traders",   50000, 18, 9000,  59000, 500, 100, 100, 500],
        ["INV-1002", "2026-06-03", "Apex Supplies",    20000, 18, 3600,  23600, 200, 100, 100, 200],
        ["INV-1001", "2026-06-11", "Sharma Traders",   50000, 18, 9000,  59000, 500, 100, 100, 500],  # DUPLICATE invoice no
        ["INV-1003", "2026-06-05", "Metro Metals",     80000, 18, 12000, 92000, 800, 100, 100, 800],  # GST amount wrong (should be 14400)
        ["INV-1004", "2026-06-06", "Apex Supplies",    15000, 15, 2250,  17250, 150, 100, 100, 150],  # invalid GST slab 15%
        ["INV-1005", "2026-06-08", "Sharma Traders",   40000, 18, 7200,  47250, 400, 100, 100, 400],  # total mismatch (47200 vs 47250)
        ["INV-1006", "2026-06-09", "Metro Metals",     30000, 18, 5400,  35400, 620, 50,  50,  600],  # PO overcharge 620 vs 600
        ["INV-1007", "2026-06-10", "Apex Supplies",    25000, 18, 4500,  29500, 250, 100, 90,  250],  # qty mismatch billed100 recd90
        ["INV-1008", "2026-06-12", "Sharma Traders",   52000, 18, 9360,  61360, 520, 100, 100, 520],
        ["INV-1009", "2026-06-14", "Metro Metals",     78000, 18, 14040, 92040, 780, 100, 100, 780],
        ["INV-1010", "2026-06-15", "Apex Supplies",   480000, 18, 86400, 566400, 4800, 100, 100, 4800],  # outlier vs Apex history
    ]
    cols = ["invoice_number", "invoice_date", "vendor", "taxable_amount", "gst_rate",
            "gst_amount", "total_amount", "rate", "quantity", "received_qty", "po_rate"]
    return pd.DataFrame(data, columns=cols)


# --------------------------------------------------------------------------------------
# REPORT EXPORT
# --------------------------------------------------------------------------------------
def findings_to_df(findings):
    return pd.DataFrame([{
        "Category": f["category"],
        "Reference": f["ref"],
        "Issue": f["desc"],
        "Estimated Leak (INR)": round(f["amount"], 2),
        "Severity": f["severity"].upper(),
    } for f in findings])


# --------------------------------------------------------------------------------------
# CONFIG  (edit these two lines)
# --------------------------------------------------------------------------------------
WHATSAPP_NUMBER = "918587891659"   # your number, country code, no + or spaces
FIRM_NAME = "Invoice Leak Detector"


# --------------------------------------------------------------------------------------
# BRANDED REPORT  (a standalone HTML file you can send to a client; prints clean to PDF)
# --------------------------------------------------------------------------------------
def build_report_html(findings, total_leak, client_name=""):
    from datetime import datetime
    rows = ""
    for f in findings:
        sev = f["severity"]
        chip = {"high": "#b23b3b", "med": "#b57d16", "low": "#0a5c43"}[sev]
        bg = {"high": "#f6e2e2", "med": "#f6ecd6", "low": "#dceee7"}[sev]
        amt = rupees(f["amount"]) if f["amount"] > 0 else "review"
        rows += f"""<tr>
          <td><span style="background:{bg};color:{chip};font-size:11px;font-weight:700;
              text-transform:uppercase;padding:2px 8px;border-radius:12px">{f['category']}</span></td>
          <td style="font-weight:600">{f['ref']}</td>
          <td style="color:#40514a">{f['desc']}</td>
          <td style="text-align:right;font-weight:700;color:#b23b3b;white-space:nowrap">{amt}</td>
        </tr>"""
    client_line = f"<div style='color:#40514a'>Prepared for: <b>{client_name}</b></div>" if client_name else ""
    return f"""<!DOCTYPE html><html><head><meta charset="utf-8"><title>Leak Report</title>
<style>
  body{{font-family:Calibri,Carlito,Arial,sans-serif;color:#14201b;background:#fff;margin:0;padding:40px}}
  .head{{display:flex;justify-content:space-between;align-items:flex-start;border-bottom:3px solid #0f7a5a;padding-bottom:16px}}
  .brand{{font-size:20px;font-weight:700}}
  .brand .drip{{color:#b23b3b}}
  .total{{background:#f7f5f0;border:1px solid #e4e0d7;border-radius:10px;padding:16px 20px;margin:22px 0}}
  .total .cap{{font-size:12px;letter-spacing:.06em;text-transform:uppercase;color:#40514a}}
  .total .big{{font-size:34px;font-weight:700;color:#b23b3b}}
  table{{width:100%;border-collapse:collapse;font-size:13px}}
  th{{text-align:left;color:#40514a;font-size:11px;text-transform:uppercase;letter-spacing:.05em;
      border-bottom:1px solid #e4e0d7;padding:8px 10px}}
  td{{padding:11px 10px;border-bottom:1px solid #eee;vertical-align:top}}
  .foot{{margin-top:26px;color:#40514a;font-size:12px;border-top:1px solid #e4e0d7;padding-top:14px}}
  @media print{{body{{padding:20px}}}}
</style></head><body>
  <div class="head">
    <div>
      <div class="brand">🧾 {FIRM_NAME}</div>
      <div style="color:#40514a;font-size:13px">Invoice Leak Report</div>
    </div>
    <div style="text-align:right;font-size:13px;color:#40514a">
      {client_line}
      <div>Date: {datetime.now().strftime('%d %b %Y')}</div>
      <div>Invoices reviewed findings: {len(findings)}</div>
    </div>
  </div>
  <div class="total"><div class="cap">Estimated recoverable</div><div class="big">{rupees(total_leak)}</div></div>
  <table>
    <thead><tr><th>Category</th><th>Reference</th><th>Issue</th><th style="text-align:right">Amount</th></tr></thead>
    <tbody>{rows}</tbody>
  </table>
  <div class="foot">These figures flag money <b>at risk</b> - verify each finding against source documents
  before recovery. Report generated by {FIRM_NAME}. Questions? WhatsApp {WHATSAPP_NUMBER}.</div>
</body></html>"""


# --------------------------------------------------------------------------------------
# UI
# --------------------------------------------------------------------------------------
st.markdown(
    '<div class="hero">'
    '<div class="hero-top">'
    '<svg class="hero-logo" viewBox="0 0 32 32">'
    '<rect x="6" y="4" width="15" height="15" rx="3.5" fill="#0f7a5a"/>'
    '<rect x="11.5" y="19" width="4" height="9" rx="2" fill="#b23b3b"/></svg>'
    '<span class="hero-name">Invoice Leak Detector</span></div>'
    "<h1>There's money <em>leaking</em> out of your invoices.</h1>"
    '<p>Upload your invoices and see exactly where - duplicate payments, GST errors, '
    'vendor overcharges - with rupee amounts. Nothing is stored; your file is used only to build this report.</p>'
    '</div>',
    unsafe_allow_html=True,
)

if "mode" not in st.session_state:
    st.session_state.mode = "start"

# Start over lives in the main flow (no sidebar), so it never gets stuck when collapsed
if st.session_state.mode != "start":
    if st.button("↺ Start over"):
        st.session_state.mode = "start"
        st.rerun()

df = None

# ---- Entry screen: choose sample or upload ----
if st.session_state.mode == "start":
    st.markdown("#### Try it in 10 seconds")
    col_a, col_b = st.columns(2)
    with col_a:
        st.markdown('<div class="opt-title">See a sample report</div>'
                    '<div class="opt-cap">Sample invoices with real leaks baked in.</div>',
                    unsafe_allow_html=True)
        if st.button("Try with sample data", width="stretch"):
            st.session_state.mode = "sample"
            st.rerun()
    with col_b:
        st.markdown('<div class="opt-title">Scan your own invoices</div>'
                    '<div class="opt-cap">Upload a CSV or Excel export from your books.</div>',
                    unsafe_allow_html=True)
        if st.button("Upload my invoices", type="primary", width="stretch"):
            st.session_state.mode = "upload"
            st.rerun()

elif st.session_state.mode == "sample":
    df = sample_dataframe()
    st.info("Sample data with realistic leaks baked in. Click **Start over** above to upload your own.")

elif st.session_state.mode == "upload":
    up = st.file_uploader("Upload invoices (CSV or Excel)", type=["csv", "xlsx", "xls"])
    if up is not None:
        try:
            df = pd.read_csv(up) if up.name.lower().endswith(".csv") else pd.read_excel(up)
        except Exception as e:
            st.error(f"Couldn't read that file: {e}")
    else:
        st.caption("Tip: first row should be column headers. One row per invoice (or per line item).")

# ---- Results ----
if df is not None:
    df, used = normalize_columns(df)

    if "total_amount" not in df.columns and "taxable_amount" not in df.columns:
        st.error("We couldn't find an amount column. Make sure your file has at least a total or taxable amount column.")
    else:
        with st.expander("Preview data", expanded=False):
            st.dataframe(df, width="stretch")
            st.caption(f"Detected columns: {', '.join(used.keys())}")

        findings = detect_leaks(df)
        total_leak = sum(f["amount"] for f in findings)
        n_high = sum(1 for f in findings if f["severity"] == "high")

        c1, c2, c3 = st.columns(3)
        c1.markdown(f'<div class="metric-card"><div class="label">Estimated Recoverable</div>'
                    f'<div class="value leak">{rupees(total_leak)}</div></div>', unsafe_allow_html=True)
        c2.markdown(f'<div class="metric-card"><div class="label">Issues Found</div>'
                    f'<div class="value count">{len(findings)}</div></div>', unsafe_allow_html=True)
        c3.markdown(f'<div class="metric-card"><div class="label">High Priority</div>'
                    f'<div class="value {"leak" if n_high else "clean"}">{n_high}</div></div>',
                    unsafe_allow_html=True)

        st.markdown("### Findings")
        if not findings:
            st.success("No leaks detected in this batch. Clean invoices! ✅")
        else:
            for f in findings:
                sev_class = {"high": "sev-high", "med": "sev-med", "low": "sev-low"}[f["severity"]]
                amt_html = f'<span class="amt">{rupees(f["amount"])}</span>' if f["amount"] > 0 else \
                           '<span class="amt" style="color:#40514a;">review</span>'
                st.markdown(
                    f'<div class="finding">{amt_html}'
                    f'<span class="cat {sev_class}">{f["category"]}</span><br>'
                    f'<span class="ref">{f["ref"]}</span>'
                    f'<div class="desc">{f["desc"]}</div></div>',
                    unsafe_allow_html=True,
                )

            # ---- Downloads: branded report (to send to client) + CSV ----
            st.markdown("#### Send this report")
            client_name = st.text_input("Client / firm name (optional - appears on the report)", "")
            d1, d2 = st.columns(2)
            report_html = build_report_html(findings, total_leak, client_name)
            d1.download_button("Download branded report (HTML → print to PDF)", report_html,
                               file_name="leak_report.html", mime="text/html", width="stretch")
            csv_buf = io.StringIO()
            findings_to_df(findings).to_csv(csv_buf, index=False)
            d2.download_button("Download raw data (CSV)", csv_buf.getvalue(),
                               file_name="leak_report.csv", mime="text/csv", width="stretch")
            st.caption("Open the HTML file in any browser and Print → Save as PDF to send a clean report.")

        # ---- Convert CTA (for self-serve trial visitors) ----
        wa_msg = "Hi! I tried the Invoice Leak Detector and want a full scan of my invoices."
        wa_link = f"https://wa.me/{WHATSAPP_NUMBER}?text={wa_msg.replace(' ', '%20')}"
        st.markdown(
            f'<div class="cta-box">Want this run on <b>all</b> your invoices every month? '
            f'<a href="{wa_link}" target="_blank">Message us on WhatsApp →</a></div>',
            unsafe_allow_html=True,
        )

st.markdown(
    '<div class="footer-note">Estimates flag money <i>at risk</i> - verify each finding before acting. '
    'Your uploaded file is not stored.</div>'
    '<div class="brand-footer">'
    '<div class="bf-name"><svg width="18" height="18" viewBox="0 0 32 32" style="vertical-align:-3px">'
    '<rect x="6" y="4" width="15" height="15" rx="3.5" fill="#0f7a5a"/>'
    '<rect x="11.5" y="19" width="4" height="9" rx="2" fill="#b23b3b"/></svg> '
    'Invoice Leak Detector - <span class="bf-tag">Plug the leaks. Keep the cash.</span></div>'
    '<div class="bf-maker">Crafted by <b>Lalit Yadav</b> · Delhi</div>'
    '</div>',
    unsafe_allow_html=True,
)

"""
LedgerLens — drag-and-drop web app.

Upload a Prosperity Bank statement PDF and get clean, reconciled credit/debit
breakdowns (plus transfers and checks), ready to download as an Excel report.

Run:
    pip install -r requirements.txt
    streamlit run app.py
"""

import tempfile

import pandas as pd
import streamlit as st

from statement_parser import parse_statement
from exporter import write_workbook

# ---------------------------------------------------------------- page setup
st.set_page_config(
    page_title="LedgerLens — Statement Reader",
    page_icon="📘",
    layout="wide",
)

# Palette
BLUE = "#3B82F6"
BLUE_DARK = "#2563EB"
BLUE_LIGHT = "#93C5FD"
NAVY_BG = "#0E1F3D"
NAVY_CARD = "#16294A"
NAVY_SOFT = "#13294D"
LINE = "#27406B"
INK = "#E6EDF7"
MUTE = "#9FB0CC"
CREDIT = "#34D399"        # green
CREDIT_LINE = "#10B981"
DEBIT = "#F87171"         # red
DEBIT_LINE = "#EF4444"

st.markdown(
    f"""
    <style>
      /* hide the default top chrome so our sticky header sits flush */
      [data-testid="stHeader"] {{ display:none; }}

      .block-container {{ max-width:1200px; padding-top:.4rem; padding-bottom:5rem; font-size:1.06rem; }}
      .block-container p, .block-container label, .stMarkdown, .stCaption {{ font-size:1.05rem; }}
      h5 {{ font-size:1.3rem !important; }}

      /* ---- sticky one-line header ---- */
      div[data-testid="stElementContainer"]:has(.ll-top) {{
        position:sticky; top:0; z-index:1000;
        background:{NAVY_BG}; border-bottom:1px solid {LINE};
        padding:12px 2px 12px 2px; margin-bottom:14px;
      }}
      .ll-top {{ display:flex; align-items:center; justify-content:space-between; gap:16px; }}
      .ll-brand {{ font-size:1.7rem; font-weight:800; color:#fff; letter-spacing:-.5px;
        display:flex; align-items:center; gap:10px; }}
      .ll-brand .dot {{ width:12px; height:12px; border-radius:50%;
        background:linear-gradient(135deg,{BLUE},{CREDIT}); display:inline-block; }}
      .ll-pb {{ font-size:1rem; color:{MUTE}; white-space:nowrap; }}
      .ll-pb a {{ color:{BLUE_LIGHT}; font-weight:700; text-decoration:none; }}
      .ll-pb a:hover {{ text-decoration:underline; }}

      /* ---- step strip ---- */
      .ll-steps {{ display:flex; gap:12px; margin:6px 0; flex-wrap:wrap; }}
      .ll-step  {{ flex:1 1 0; min-width:200px; background:{NAVY_SOFT};
        border:1px solid {LINE}; border-radius:12px; padding:14px 16px; }}
      .ll-step b {{ color:{BLUE_LIGHT}; display:block; font-size:1.02rem; }}
      .ll-step span {{ color:{MUTE}; font-size:.95rem; }}

      /* ---- summary cards (custom) ---- */
      .ll-cards {{ display:flex; gap:14px; flex-wrap:wrap; margin:6px 0 4px 0; }}
      .ll-card  {{ flex:1 1 0; min-width:210px; background:{NAVY_CARD};
        border:1px solid {LINE}; border-left:6px solid {MUTE}; border-radius:13px;
        padding:16px 20px; box-shadow:0 1px 3px rgba(0,0,0,.28); }}
      .ll-card .lbl {{ color:{MUTE}; font-weight:600; font-size:1.05rem; margin-bottom:6px; }}
      .ll-card .val {{ font-size:2.2rem; font-weight:800; line-height:1.1; }}
      .ll-credit {{ border-left-color:{CREDIT_LINE}; }}
      .ll-credit .val {{ color:{CREDIT}; }}
      .ll-debit  {{ border-left-color:{DEBIT_LINE}; }}
      .ll-debit  .val {{ color:{DEBIT}; }}
      .ll-bad {{ display:inline-block; margin-top:9px; background:rgba(239,68,68,.18);
        color:#FCA5A5; padding:3px 11px; border-radius:999px; font-size:.9rem; font-weight:700; }}

      /* ---- per-tab total metric ---- */
      div[data-testid="stMetric"] {{ background:{NAVY_CARD}; border:1px solid {LINE};
        border-left:5px solid {BLUE}; border-radius:12px; padding:14px 18px; }}
      div[data-testid="stMetricLabel"] p {{ color:{MUTE}; font-weight:600; font-size:1.05rem; }}
      div[data-testid="stMetricValue"] {{ color:{INK}; font-size:2rem; }}

      /* ---- tabs ---- */
      button[data-baseweb="tab"] {{ font-weight:600; font-size:1.05rem; }}
      button[data-baseweb="tab"][aria-selected="true"] {{ color:{BLUE_LIGHT} !important; }}
      div[data-baseweb="tab-highlight"] {{ background-color:{BLUE} !important; }}

      /* ---- always-visible dataframe toolbar (search / download / fullscreen) ---- */
      div[data-testid="stElementToolbar"] {{ opacity:1 !important; visibility:visible !important; }}

      /* ---- file / date detail boxes ---- */
      .ll-meta {{ display:flex; gap:14px; flex-wrap:wrap; margin:8px 0 12px 0; }}
      .ll-meta-box {{ flex:1 1 0; min-width:220px; background:{NAVY_CARD};
        border:1px solid {LINE}; border-left:5px solid {BLUE}; border-radius:12px;
        padding:13px 18px; display:flex; flex-direction:column; gap:3px; }}
      .ll-meta-box .k {{ color:{MUTE}; font-size:.9rem; font-weight:700;
        text-transform:uppercase; letter-spacing:.5px; }}
      .ll-meta-box .v {{ color:{INK}; font-size:1.2rem; font-weight:700; word-break:break-all; }}

      /* ---- export banner (distinctive title) ---- */
      .ll-export {{ display:flex; align-items:center; gap:14px;
        background:linear-gradient(135deg,{NAVY_SOFT},{NAVY_CARD});
        border:1px solid {LINE}; border-left:6px solid {BLUE}; border-radius:14px;
        padding:15px 20px; margin:6px 0 14px 0; }}
      .ll-export .ico {{ font-size:1.9rem; line-height:1; }}
      .ll-export .t {{ font-size:1.4rem; font-weight:800; color:#fff; letter-spacing:-.3px; }}
      .ll-export .s {{ font-size:1rem; color:{MUTE}; margin-top:3px; }}

      /* ---- download button (bold, gradient) ---- */
      div[data-testid="stDownloadButton"] button {{
        background:linear-gradient(135deg,{BLUE} 0%, {CREDIT_LINE} 100%);
        color:#fff; border:0; border-radius:12px; padding:.85rem 2rem;
        font-weight:800; font-size:1.15rem; letter-spacing:.3px;
        box-shadow:0 6px 18px rgba(37,99,235,.40); transition:transform .08s ease, filter .15s ease; }}
      div[data-testid="stDownloadButton"] button:hover {{
        filter:brightness(1.08); color:#fff; transform:translateY(-1px); }}
      div[data-testid="stDownloadButton"] button:active {{ transform:translateY(0); }}
    </style>
    """,
    unsafe_allow_html=True,
)

# Sticky header — product name + powered by, all in one line
st.markdown(
    """
    <div class="ll-top">
      <div class="ll-brand"><span class="dot"></span>LedgerLens</div>
      <div class="ll-pb">Powered by
        <a href="https://advetfly.com/" target="_blank" rel="noopener">Advetfly AI Solutions Lab</a></div>
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------- upload
uploaded = st.file_uploader(
    "Upload your statement PDF", type=["pdf"],
    help="Drag and drop a Prosperity Bank statement PDF, or click Browse. Up to 200 MB.",
)

if uploaded is None:
    st.markdown(
        """
        <div class="ll-steps">
          <div class="ll-step"><b>1 · Upload</b><span>Drop in your Prosperity Bank
            statement PDF above.</span></div>
          <div class="ll-step"><b>2 · Review</b><span>See credits, debits, transfers
            and checks — auto-checked against the statement's own totals.</span></div>
          <div class="ll-step"><b>3 · Download</b><span>Export a tidy Excel workbook,
            one sheet per category, each with a total.</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.info("Waiting for a PDF — drag one into the box above to get started.")
    st.stop()

# ---------------------------------------------------------------- parse
with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
    tmp.write(uploaded.read())
    tmp_path = tmp.name

with st.spinner("Reading your statement…"):
    parsed = parse_statement(tmp_path)
    rec = parsed.reconciliation()

c, d = rec["credits"], rec["debits"]

_date_box = (
    f'<div class="ll-meta-box"><span class="k">Statement date</span>'
    f'<span class="v">{parsed.statement_date}</span></div>'
    if parsed.statement_date else ""
)
st.markdown(
    f'<div class="ll-meta">'
    f'<div class="ll-meta-box"><span class="k">File</span>'
    f'<span class="v">{uploaded.name}</span></div>'
    f'{_date_box}</div>',
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------- status banner
if rec["all_ok"]:
    st.success("✅  Reconciled exactly against the statement summary — every credit "
               "and debit ties out to the bank's own totals.")
else:
    st.warning("⚠️  Some figures don't fully match the statement summary. The entries "
               "below are still shown — review the highlighted totals before relying on them.")

# ---------------------------------------------------------------- summary cards
def _bad(ok, text):
    return "" if ok else f'<div class="ll-bad">↑ {text}</div>'

st.markdown("##### Summary")
st.markdown(
    f"""
    <div class="ll-cards">
      <div class="ll-card ll-credit">
        <div class="lbl">Credit entries</div><div class="val">{c['parsed_count']}</div>
        {_bad(c['count_ok'], f"summary {c['expected_count']}")}
      </div>
      <div class="ll-card ll-credit">
        <div class="lbl">Credit total</div><div class="val">${c['parsed_total']:,.2f}</div>
        {_bad(c['total_ok'], "mismatch")}
      </div>
      <div class="ll-card ll-debit">
        <div class="lbl">Debit entries</div><div class="val">{d['parsed_count']}</div>
        {_bad(d['count_ok'], f"summary {d['expected_count']}")}
      </div>
      <div class="ll-card ll-debit">
        <div class="lbl">Debit total</div><div class="val">${d['parsed_total']:,.2f}</div>
        {_bad(d['total_ok'], "mismatch")}
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------- export (before tables)
out_path = tmp_path.replace(".pdf", ".xlsx")
write_workbook(parsed, out_path)
with open(out_path, "rb") as f:
    data = f.read()
base = uploaded.name.rsplit(".", 1)[0]

st.markdown(
    '<div class="ll-export">'
    '<div class="ico">📊</div>'
    '<div><div class="t">Export  (Five sheets: Credits, Debits, Credit Transfers, '
    'Debit Transfers, and Checks — each ending in a live total.)</div></div></div>',
    unsafe_allow_html=True,
)
st.download_button(
    "⬇️  Download Excel report",
    data=data,
    file_name=f"{base}_credits_debits.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

# ---------------------------------------------------------------- tables
cred_df = pd.DataFrame([(e.date, e.description, e.amount) for e in parsed.credits],
                       columns=["Date", "Description", "Credit Amount"])
deb_df = pd.DataFrame([(e.date, e.description, e.amount) for e in parsed.debits],
                      columns=["Date", "Description", "Debit Amount"])
cxfer_df = pd.DataFrame(
    [(e.date, e.description, e.amount) for e in parsed.credit_transfers],
    columns=["Date", "Description", "Credit Amount"])
dxfer_df = pd.DataFrame(
    [(e.date, e.description, e.amount) for e in parsed.debit_transfers],
    columns=["Date", "Description", "Debit Amount"])
checks_df = pd.DataFrame(
    [(e.date, e.description, e.amount) for e in parsed.checks],
    columns=["Date", "Description", "Debit Amount"])

_MONEY = st.column_config.NumberColumn(format="$%.2f")
PAGE_OPTS = ["10", "50", "100", "All"]


def _show(df, amount_col, total, key):
    """Render a paginated transaction table with a per-tab total."""
    st.metric(f"{amount_col.replace(' Amount', '')} total for this tab", f"${total:,.2f}")
    n = len(df)

    size_label = st.session_state.get(f"{key}_size", PAGE_OPTS[0])
    if size_label == "All" or n == 0:
        view, start, end, pages = df, 0, n, 1
    else:
        size = int(size_label)
        pages = max(1, (n + size - 1) // size)
        if st.session_state.get(f"{key}_page", 1) > pages:
            st.session_state[f"{key}_page"] = pages
        page = int(st.session_state.get(f"{key}_page", 1))
        start, end = (page - 1) * size, min((page - 1) * size + size, n)
        view = df.iloc[start:end]

    # When "All" is chosen, expand the table to fit every row (no inner scroll).
    extra = {}
    if size_label == "All" and n:
        extra["height"] = 36 * (n + 1) + 3

    st.dataframe(
        view, use_container_width=True, hide_index=True,
        column_config={amount_col: _MONEY}, **extra,
    )

    cc = st.columns([3, 2, 3])
    with cc[0]:
        st.radio("Rows per page", PAGE_OPTS, horizontal=True, key=f"{key}_size")
    with cc[1]:
        if size_label != "All" and pages > 1:
            st.number_input("Page", min_value=1, max_value=pages, step=1, key=f"{key}_page")
    with cc[2]:
        st.caption(f"Showing {start + 1}–{end} of {n} entries" if n else "No entries")


st.markdown("##### Transactions")
tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [f"Credits - All ({len(cred_df)})", f"Debits - All ({len(deb_df)})",
     f"Credit Transfers ({len(cxfer_df)})", f"Debit Transfers ({len(dxfer_df)})",
     f"Checks ({len(checks_df)})"])
with tab1:
    _show(cred_df, "Credit Amount", parsed.credit_total, "credits")
with tab2:
    _show(deb_df, "Debit Amount", parsed.debit_total, "debits")
with tab3:
    _show(cxfer_df, "Credit Amount", parsed.credit_transfer_total, "ctransfers")
with tab4:
    _show(dxfer_df, "Debit Amount", parsed.debit_transfer_total, "dtransfers")
with tab5:
    _show(checks_df, "Debit Amount", parsed.check_total, "checks")

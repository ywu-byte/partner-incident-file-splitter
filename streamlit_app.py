import io
import re
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── page config ────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Incident File Splitter",
    page_icon="📂",
    layout="wide",
)

# ── styling ────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    /* brand colours */
    :root {
        --dw-blue: #003B6F;
        --dw-accent: #0072CE;
        --dw-light: #E8F1FA;
    }

    /* hide default Streamlit chrome */
    #MainMenu, footer { visibility: hidden; }
    header[data-testid="stHeader"] { background: transparent; }

    /* top banner */
    .banner {
        background: var(--dw-blue);
        padding: 1.2rem 2rem;
        border-radius: 10px;
        margin-bottom: 1.5rem;
        display: flex;
        align-items: center;
        gap: 1rem;
    }
    .banner h1 { color: #fff; margin: 0; font-size: 1.5rem; font-family: Arial, sans-serif; }
    .banner p  { color: #c8dff4; margin: 0; font-size: 0.9rem; }

    /* metric cards */
    .metric-row { display: flex; gap: 1rem; margin-bottom: 1.5rem; flex-wrap: wrap; }
    .metric-card {
        background: var(--dw-light);
        border-left: 4px solid var(--dw-accent);
        border-radius: 8px;
        padding: 0.8rem 1.2rem;
        flex: 1;
        min-width: 140px;
    }
    .metric-card .label { font-size: 0.75rem; color: #555; font-family: Arial; text-transform: uppercase; letter-spacing: 0.05em; }
    .metric-card .value { font-size: 1.6rem; font-weight: 700; color: var(--dw-blue); font-family: Arial; }

    /* section headers */
    .section-header {
        font-size: 1rem; font-weight: 700; color: var(--dw-blue);
        font-family: Arial; border-bottom: 2px solid var(--dw-accent);
        padding-bottom: 0.3rem; margin-bottom: 1rem;
    }

    /* email card */
    .email-card {
        background: #f8fafd;
        border: 1px solid #d0e3f5;
        border-radius: 8px;
        padding: 1rem 1.2rem;
        margin-bottom: 0.8rem;
        font-family: 'Courier New', monospace;
        font-size: 0.82rem;
        white-space: pre-wrap;
        color: #222;
    }

    /* partner badge */
    .partner-badge {
        display: inline-block;
        background: var(--dw-accent);
        color: #fff;
        border-radius: 20px;
        padding: 0.15rem 0.7rem;
        font-size: 0.75rem;
        font-family: Arial;
        margin-bottom: 0.5rem;
    }

    /* step pill */
    .step-pill {
        display: inline-block;
        background: var(--dw-blue);
        color: #fff;
        border-radius: 20px;
        padding: 0.15rem 0.65rem;
        font-size: 0.75rem;
        font-family: Arial;
        margin-right: 0.4rem;
    }
</style>
""", unsafe_allow_html=True)

# ── banner ─────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="banner">
    <div>
        <h1>📂 Incident File Splitter</h1>
        <p>Upload an incident spreadsheet → split by partner → download files & email drafts</p>
    </div>
</div>
""", unsafe_allow_html=True)


# ── helpers ────────────────────────────────────────────────────────────────────

def find_partner_sheet(xl: pd.ExcelFile):
    for name in xl.sheet_names:
        df = pd.read_excel(xl, sheet_name=name)
        # preserve original column names but detect a PARTNER column case-insensitively
        cols = [str(c).strip() for c in df.columns]
        cols_upper = [c.upper() for c in cols]
        if "PARTNER" in cols_upper:
            partner_idx = cols_upper.index("PARTNER")
            cols[partner_idx] = "PARTNER"
            df.columns = cols
            return df, name
    return None, None


def safe_filename(name: str) -> str:
    return re.sub(r'[\\/*?:"<>|]', "_", name).strip()


def build_partner_excel(partner_df: pd.DataFrame) -> bytes:
    partner_df = partner_df.reset_index(drop=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Order Details"

    header_font  = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill  = PatternFill("solid", start_color="003B6F")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell_font    = Font(name="Arial", size=10)
    alt_fill     = PatternFill("solid", start_color="E8F1FA")
    thin         = Side(style="thin", color="BFBFBF")
    border       = Border(left=thin, right=thin, top=thin, bottom=thin)
    cols = list(partner_df.columns)

    for ci, col in enumerate(cols, 1):
        c = ws.cell(row=1, column=ci, value=col)
        c.font = header_font; c.fill = header_fill
        c.alignment = header_align; c.border = border

    for ri, (_, row) in enumerate(partner_df.iterrows(), 2):
        fill = alt_fill if ri % 2 == 0 else None
        for ci, col in enumerate(cols, 1):
            val = row[col]
            if pd.isna(val):
                val = None
            c = ws.cell(row=ri, column=ci, value=val)
            c.font = cell_font; c.border = border
            c.alignment = Alignment(horizontal="left", vertical="center")
            if fill:
                c.fill = fill

    for ci, col in enumerate(cols, 1):
        values_len = [len(str(v)) for v in partner_df[col].fillna("")]
        max_len = max([len(str(col))] + values_len)
        ws.column_dimensions[get_column_letter(ci)].width = min(max_len + 4, 60)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_zip(stem: str, partner_groups: dict) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for partner, group in partner_groups.items():
            fname = f"{stem}_{safe_filename(partner)}.xlsx"
            zf.writestr(fname, build_partner_excel(group))
    return buf.getvalue()


def build_email(partner: str, order_count: int, stat_lines: list,
                                incident_name: str, incident_date: str, count_label: str = "Orders") -> str:
        stats = "\n".join(f"  • {l}" for l in stat_lines)
        return f"""Subject: [{incident_name}] Incident Summary – {partner}

Dear {partner} Team,

I hope this message finds you well.

We are reaching out regarding incident reference "{incident_name}" (date: {incident_date}).

Below is a summary of the affected {count_label} for your account:

    • Total {count_label} affected: {order_count:,}
{stats}

We have prepared a detailed breakdown and will share the supporting data file separately. Please do not hesitate to reach out if you have any questions or require additional information.

We apologize for any inconvenience caused and remain committed to resolving this matter promptly.

Best regards,
[Your Name]
[Your Title]
DriveWealth
[Email] | [Phone]"""


# ── sidebar ────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown('<div class="section-header">Incident Details</div>', unsafe_allow_html=True)
    incident_name = st.text_input("Incident Reference", placeholder="e.g. SPCX_Disadvantaged")
    incident_date = st.text_input("Incident Date", placeholder="e.g. 2026-06-23")
    sender_name   = st.text_input("Your Name", placeholder="e.g. Jane Smith")
    sender_title  = st.text_input("Your Title", placeholder="e.g. Relationship Manager")

    st.markdown("---")
    st.markdown('<div class="section-header">How to use</div>', unsafe_allow_html=True)
    st.markdown("""
<span class="step-pill">1</span> Fill in the incident details above<br><br>
<span class="step-pill">2</span> Upload your incident Excel file<br><br>
<span class="step-pill">3</span> Review the summary & email drafts<br><br>
<span class="step-pill">4</span> Download all partner files as a ZIP
""", unsafe_allow_html=True)


# ── main upload ────────────────────────────────────────────────────────────────
uploaded = st.file_uploader(
    "Upload incident Excel file (.xlsx)",
    type=["xlsx"],
    help="The file must contain a sheet with a PARTNER column.",
)

if uploaded is None:
    st.info("Upload an incident file above to get started.")
    st.stop()

# ── process ────────────────────────────────────────────────────────────────────
raw = uploaded.read()
xl  = pd.ExcelFile(io.BytesIO(raw))
df, sheet_name = find_partner_sheet(xl)

if df is None:
    st.error("No sheet with a PARTNER column found in this file. Please check the upload.")
    st.stop()

stem          = Path(uploaded.name).stem
numeric_cols  = [c for c in df.columns if c != "PARTNER" and pd.api.types.is_numeric_dtype(df[c])]
partner_groups = {p: g for p, g in df.groupby("PARTNER", sort=True)}
n_partners    = len(partner_groups)
n_rows        = len(df)

# Use the first non-PARTNER column name as the summary count column label
# (fallback to 'Orders' if not found). If that name collides with a numeric
# column we append ' Count' to avoid duplicate columns in the summary table.
first_non_partner = next((c for c in df.columns if c != "PARTNER"), None)
count_label = first_non_partner or "Orders"
if count_label in numeric_cols:
    count_label = f"{count_label} Count"

# ── metric cards ───────────────────────────────────────────────────────────────
total_amount = df[numeric_cols[0]].sum() if numeric_cols else None

amount_html = f"""
<div class="metric-card">
    <div class="label">Total {numeric_cols[0].replace('_',' ').title()}</div>
    <div class="value">{total_amount:,.2f}</div>
</div>""" if total_amount is not None else ""

st.markdown(f"""
<div class="metric-row">
    <div class="metric-card">
        <div class="label">Sheet Detected</div>
        <div class="value" style="font-size:1rem;padding-top:0.3rem">{sheet_name}</div>
    </div>
    <div class="metric-card">
        <div class="label">Total Rows</div>
        <div class="value">{n_rows:,}</div>
    </div>
    <div class="metric-card">
        <div class="label">Partners</div>
        <div class="value">{n_partners}</div>
    </div>
    {amount_html}
</div>
""", unsafe_allow_html=True)

# ── download all ───────────────────────────────────────────────────────────────
st.markdown('<div class="section-header">Download</div>', unsafe_allow_html=True)

zip_bytes = build_zip(stem, partner_groups)
st.download_button(
    label=f"⬇ Download all {n_partners} partner files (.zip)",
    data=zip_bytes,
    file_name=f"{stem}_by_partner.zip",
    mime="application/zip",
    use_container_width=True,
)

# ── summary table ──────────────────────────────────────────────────────────────
st.markdown('<div class="section-header">Partner Summary</div>', unsafe_allow_html=True)

summary_rows = []
def format_label(col_name: str) -> str:
    return str(col_name).replace("_", " ").strip()

for partner, group in partner_groups.items():
    row = {"Partner": partner, count_label: len(group)}
    for col in numeric_cols:
        row[format_label(col)] = round(group[col].sum(), 2)
    summary_rows.append(row)

summary_df = pd.DataFrame(summary_rows)
st.dataframe(summary_df, use_container_width=True, hide_index=True)

# ── email drafts ───────────────────────────────────────────────────────────────
st.markdown('<div class="section-header">Email Drafts</div>', unsafe_allow_html=True)

inc_name = incident_name or stem
inc_date = incident_date or "N/A"
s_name   = sender_name or "[Your Name]"
s_title  = sender_title or "[Your Title]"

search = st.text_input("Filter partners", placeholder="Type to search…")

for partner, group in partner_groups.items():
    if search and search.lower() not in partner.lower():
        continue

    order_count = len(group)
    stat_lines  = []
    for col in numeric_cols:
        val = group[col].sum()
        stat_lines.append(f"{format_label(col)}: {val:,.2f}")

    # use the original first non-PARTNER column name for email wording
    display_count_label = first_non_partner or "Orders"
    email_body = build_email(partner, order_count, stat_lines, inc_name, inc_date, display_count_label)
    email_body = email_body.replace("[Your Name]", s_name).replace("[Your Title]", s_title)
    with st.expander(f"📧  {partner}  ({order_count:,} {display_count_label})"):
        st.markdown(f'<span class="partner-badge">{partner}</span>', unsafe_allow_html=True)
        st.markdown(f'<div class="email-card">{email_body}</div>', unsafe_allow_html=True)
        st.download_button(
            label="Download this email as .txt",
            data=email_body,
            file_name=f"email_{safe_filename(partner)}.txt",
            mime="text/plain",
            key=f"dl_{partner}",
        )
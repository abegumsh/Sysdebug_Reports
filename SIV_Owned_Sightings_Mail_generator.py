"""
NVL-Hx SIV-owned Sighting Status Mail Generator
================================================
Version : 1.0  (FROZEN TEMPLATE - 2026-04-22)
Author  : Asiya Begum
Purpose : Generate Outlook mail draft (.msg) and HTML preview summarizing
          SIV-owned sightings on NVL-Hx for weekly status reporting.

Inputs  : HSDES Excel export (hsdes_response_<query_id>_<date>.xlsx)
Outputs : - HTML preview file
          - Outlook .msg draft (saved via win32com)
          - CSV export of full issue list

Notes:
  - Domain renames applied:
      "Security/Manageability" -> "Security"
      "Thermal_Management"     -> "Thermal"
  - Stacked column chart rendered using nested HTML tables
    (Outlook-safe; data labels embedded inside the bar table itself
    so they sit flush against the top of the bar).
  - Single horizontal legend below the chart with 4 levels.
  - No fallback pivot table under the chart.
"""

import html as htmllib
import os
from datetime import date
from pathlib import Path
import pandas as pd
import requests
import urllib3
from requests_kerberos import HTTPKerberosAuth
import win32com.client
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import base64
from io import BytesIO


# ---------------------------------------------------------------------------
# HSDES Download
# ---------------------------------------------------------------------------
SCRIPT_DIR = Path(__file__).parent
BASE_DIR = SCRIPT_DIR / "HSD Download"


def load_domain_mapping(csv_path: Path) -> dict:
    mapping_df = pd.read_csv(csv_path, header=None, names=["id", "domain", "Mapping"])
    mapping_df["domain"] = mapping_df["domain"].astype(str).str.strip()
    mapping_df["Mapping"] = mapping_df["Mapping"].astype(str).str.strip()
    mapping_df = mapping_df[(mapping_df["domain"] != "") & (mapping_df["Mapping"] != "")]
    return dict(zip(mapping_df["domain"], mapping_df["Mapping"]))


def load_component_mapping(excel_path: Path) -> dict:
    mapping_df = pd.read_excel(excel_path)
    mapping_df["Component"] = mapping_df["Component"].astype(str).str.strip()
    mapping_df["Mapping"] = mapping_df["Mapping"].astype(str).str.strip()
    mapping_df = mapping_df[(mapping_df["Component"] != "") & (mapping_df["Mapping"] != "")]
    return dict(zip(mapping_df["Component"], mapping_df["Mapping"]))


def load_qrc_mapping(excel_path: Path) -> dict:
    mapping_df = pd.read_excel(excel_path)
    mapping_df["QRC"] = mapping_df["QRC"].astype(str).str.strip()
    mapping_df["Mapping"] = mapping_df["Mapping"].astype(str).str.strip()
    mapping_df = mapping_df[(mapping_df["QRC"] != "") & (mapping_df["Mapping"] != "")]
    return dict(zip(mapping_df["QRC"], mapping_df["Mapping"]))


def download_hsdes_query(query_id: str) -> Path:
    """Download HSDES query results, apply mappings, add Ownership, save as Excel."""
    print(f"Downloading HSDES query {query_id}...")
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    headers = {"Content-type": "application/json"}
    url = f"https://hsdes-api.intel.com/rest/query/{query_id}?include_text_fields=Y&start_at=1&max_results=100000"
    response = requests.get(url, verify=False, auth=HTTPKerberosAuth(), headers=headers)

    if response.status_code != 200:
        raise RuntimeError(f"HSDES API returned status {response.status_code}: {response.text[:300]}")

    data_rows = response.json()["data"]
    if not data_rows:
        raise ValueError("No data returned for the provided query.")
    print(f"Downloaded {len(data_rows)} records.")

    dataframe = pd.DataFrame(data_rows)

    # Apply domain mapping
    domains_csv = BASE_DIR / "Domains.csv"
    if "domain_debug" in dataframe.columns and domains_csv.exists():
        domain_mapping = load_domain_mapping(domains_csv)
        dataframe["domain_debug"] = dataframe["domain_debug"].map(domain_mapping).fillna(dataframe["domain_debug"])

    # Apply component mapping
    ip_mapping_excel = BASE_DIR / "IP_Mapping.xlsx"
    if "component" in dataframe.columns and ip_mapping_excel.exists():
        component_mapping = load_component_mapping(ip_mapping_excel)
        dataframe["component"] = dataframe["component"].map(component_mapping).fillna(dataframe["component"])

    # Apply QRC mapping
    qrc_mapping_excel = BASE_DIR / "QRC.xlsx"
    if "qrc_vector" in dataframe.columns and qrc_mapping_excel.exists():
        qrc_mapping = load_qrc_mapping(qrc_mapping_excel)
        dataframe["qrc_vector"] = dataframe["qrc_vector"].map(qrc_mapping).fillna(dataframe["qrc_vector"])

    # Add Ownership column
    _siv_reasons = {
        "new", "awaiting_triage", "triage", "awaiting_debug", "debug",
        "awaiting_promoted", "clone", "awaiting_submitter", "retest", "verify_failed",
    }
    if "reason" in dataframe.columns:
        is_siv = dataframe["reason"].astype(str).str.strip().str.lower().isin(_siv_reasons)
        fallback = dataframe["component"] if "component" in dataframe.columns else ""
        ownership = is_siv.map({True: "SIV", False: None}).fillna(fallback)
        dataframe.insert(0, "Ownership", ownership)
    elif "component" in dataframe.columns:
        dataframe.insert(0, "Ownership", dataframe["component"])
    else:
        dataframe.insert(0, "Ownership", "")

    today_str = date.today().strftime("%Y-%m-%d")
    BASE_DIR.mkdir(exist_ok=True)
    destination = BASE_DIR / f"hsdes_response_{query_id}_{today_str}.xlsx"
    dataframe.to_excel(destination, index=False)
    print(f"Saved: {destination}")
    return destination


def compute_ww_tag() -> str:
    """Return Intel work-week tag like WW20_1'2026 (ISO week, day-of-week)."""
    today = date.today()
    iso_year, iso_week, iso_day = today.isocalendar()
    return f"WW{iso_week}_{iso_day}'{iso_year}"


# ---------------------------------------------------------------------------
# Prompt for query ID and download
# ---------------------------------------------------------------------------
QUERY_ID = input("Enter HSDES Query ID: ").strip()
if not QUERY_ID:
    raise ValueError("A query ID is required.")

INPUT_FILE = download_hsdes_query(QUERY_ID)
WW_TAG = compute_ww_tag()

# Resolve current Outlook user dynamically
_outlook_app = win32com.client.Dispatch("Outlook.Application")
_current_user = _outlook_app.Session.CurrentUser
SENDER_EMAIL = _current_user.Address
_display_name = _current_user.Name
# Handle both "Last, First" (Exchange) and "First Last" formats
SIGNATURE_NAME = _display_name.split(",")[-1].strip() if "," in _display_name else _display_name.split()[0]

OUT_HTML = BASE_DIR / f"NVL_Hx_Unique_SIV_owned_sighting_status_mail_draft_{WW_TAG.replace(chr(39), '_')}.html"
OUT_MSG  = BASE_DIR / f"NVL_Hx_Unique_SIV_owned_sighting_status_{WW_TAG.replace(chr(39), '_')}_DRAFT.msg"
OUT_CSV  = BASE_DIR / f"NVL_Hx_Unique_SIV_owned_sightings_details_{WW_TAG.replace(chr(39), '_')}.csv"
SUBJECT  = f"[NVL-Hx] Unique SIV owned Sighting status - {WW_TAG} (AI Generated)"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def build_summary(gdf):
    if gdf.empty:
        return pd.DataFrame(columns=["domain_debug", "1-critical", "2-high", "3-medium", "Grand Total", "Critical/High Avg Days open", "All Avg Days Open"])
    rows = []
    for dom, g in gdf.groupby("domain_debug", dropna=False):
        ch = g.loc[g["exposure"].isin(["1-critical", "2-high"]), "days_open_num"]
        rows.append({
            "domain_debug": dom,
            "1-critical": int((g["exposure"] == "1-critical").sum()),
            "2-high": int((g["exposure"] == "2-high").sum()),
            "3-medium": int((g["exposure"] == "3-medium").sum()),
            "Grand Total": int(len(g)),
            "Critical/High Avg Days open": round(ch.mean(), 1) if ch.notna().any() else 0,
            "All Avg Days Open": round(g["days_open_num"].mean(), 1) if g["days_open_num"].notna().any() else 0,
        })
    out = pd.DataFrame(rows).sort_values(["Grand Total", "1-critical", "2-high"], ascending=[False, False, False])
    ch_all = gdf.loc[gdf["exposure"].isin(["1-critical", "2-high"]), "days_open_num"]
    grand = {
        "domain_debug": "Grand Total",
        "1-critical": int(out["1-critical"].sum()),
        "2-high": int(out["2-high"].sum()),
        "3-medium": int(out["3-medium"].sum()),
        "Grand Total": int(out["Grand Total"].sum()),
        "Critical/High Avg Days open": round(ch_all.mean(), 1) if ch_all.notna().any() else 0,
        "All Avg Days Open": round(gdf["days_open_num"].mean(), 1) if gdf["days_open_num"].notna().any() else 0,
    }
    return pd.concat([out, pd.DataFrame([grand])], ignore_index=True)


def to_html_table(df_table):
    if df_table.empty:
        return "<p><i>No data.</i></p>"
    col_rename = {
        "domain_debug": "Domain",
        "1-critical": "Critical",
        "2-high": "High",
        "3-medium": "Medium",
        "Grand Total": "Total",
        "Critical/High Avg Days open": "Crit/High Avg Days",
        "All Avg Days Open": "All Avg Days",
    }
    display_df = df_table.rename(columns=col_rename)
    return display_df.to_html(index=False, border=1, justify="left", classes="mail-table", na_rep="", escape=False)


def build_domain_exposure_stacked_columns_html(siv_df):
    """Matplotlib stacked bar chart embedded as base64 image for Outlook compatibility."""
    exp_order = ["1-critical", "2-high", "3-medium", "4-low"]
    colors = {"1-critical": "#c0392b", "2-high": "#e67e22", "3-medium": "#2980b9", "4-low": "#95a5a6"}
    legend_labels = {"1-critical": "Critical", "2-high": "High", "3-medium": "Medium", "4-low": "Low"}

    top_domains = siv_df.groupby("domain_debug", dropna=False).size().sort_values(ascending=False).head(10).index.tolist()
    if not top_domains:
        return "<p><i>No data for domain/exposure graph.</i></p>"

    pvt = pd.pivot_table(
        siv_df[siv_df["domain_debug"].isin(top_domains)],
        index="domain_debug",
        columns="exposure",
        values="id",
        aggfunc="count",
        fill_value=0,
    ).reindex(index=top_domains)

    for e in exp_order:
        if e not in pvt.columns:
            pvt[e] = 0
    pvt = pvt[exp_order]

    n = len(pvt)
    fig_w = max(8, n * 0.9)
    fig, ax = plt.subplots(figsize=(fig_w, 4.5))
    fig.patch.set_facecolor("#f0f7ff")
    ax.set_facecolor("#f0f7ff")

    x = range(n)
    bar_width = 0.55
    bottoms = [0] * n

    for exp in exp_order:
        vals = pvt[exp].tolist()
        bars = ax.bar(x, vals, bar_width, bottom=bottoms, color=colors[exp],
                       label=legend_labels[exp], edgecolor="none", linewidth=0)
        # Add value labels inside segments that are large enough
        for i, (v, b) in enumerate(zip(vals, bottoms)):
            if v > 0:
                ax.text(i, b + v / 2, str(v), ha="center", va="center",
                        fontsize=8, fontweight="bold", color="white")
        bottoms = [b + v for b, v in zip(bottoms, vals)]

    # Total labels on top of each bar
    for i, total in enumerate(bottoms):
        if total > 0:
            ax.text(i, total + 0.3, str(int(total)), ha="center", va="bottom",
                    fontsize=9, fontweight="bold", color="#1f3864")

    ax.set_xticks(x)
    ax.set_xticklabels(pvt.index, fontsize=9, fontfamily="Calibri", rotation=30, ha="right")
    ax.set_ylabel("Sighting Count", fontsize=10, fontfamily="Calibri", color="#1f3864")
    ax.set_ylim(0, max(bottoms) * 1.15)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#c7d7ea")
    ax.spines["bottom"].set_color("#c7d7ea")
    ax.tick_params(axis="y", labelsize=9, colors="#555")
    ax.yaxis.set_major_locator(plt.MaxNLocator(integer=True))

    # Legend at bottom
    legend = ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.22), ncol=4,
                       frameon=True, fontsize=9, edgecolor="#c7d7ea",
                       facecolor="white", prop={"family": "Calibri"})

    plt.tight_layout(rect=[0, 0.08, 1, 1])

    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=150, bbox_inches="tight",
                facecolor=fig.get_facecolor(), edgecolor="none")
    plt.close(fig)
    buf.seek(0)
    img_b64 = base64.b64encode(buf.read()).decode("utf-8")

    return (
        "<div style='text-align:center;margin:8px 0 16px 0'>"
        f"<img src='data:image/png;base64,{img_b64}' "
        "style='max-width:100%;height:auto;border:1px solid #c7d7ea;border-radius:4px' "
        "alt='Domain vs Exposure Distribution'/>"
        "</div>"
    )


# ---------------------------------------------------------------------------
# Load and prepare data
# ---------------------------------------------------------------------------
df = pd.read_excel(INPUT_FILE)
siv = df[df["Ownership"].astype(str).str.strip().eq("SIV")].copy()
for c in ["domain_debug", "exposure", "priority", "owner", "title", "status", "reason", "qrc_vector"]:
    if c in siv.columns:
        siv[c] = siv[c].astype(str).str.strip()

domain_map = {
    "Security/Manageability": "Security",
    "Thermal_Management": "Thermal",
}
siv["domain_debug"] = siv["domain_debug"].map(lambda x: domain_map.get(x, x))

siv["days_open_num"] = pd.to_numeric(siv["days_open"], errors="coerce")

is_dpmo_dpmt = siv["qrc_vector"].isin(["DPMO", "DPMT"])
sum_all = build_summary(siv)
sum_without = build_summary(siv[~is_dpmo_dpmt].copy())
sum_only = build_summary(siv[is_dpmo_dpmt].copy())

crit = int((siv["exposure"] == "1-critical").sum())
high = int((siv["exposure"] == "2-high").sum())
medium = int((siv["exposure"] == "3-medium").sum())
low = int((siv["exposure"] == "4-low").sum())
total_siv = len(siv)
aged30 = int((siv["days_open_num"] >= 30).sum())
aged60 = int((siv["days_open_num"] >= 60).sum())

crit_pct = (crit / total_siv * 100) if total_siv else 0
high_pct = (high / total_siv * 100) if total_siv else 0
medium_pct = (medium / total_siv * 100) if total_siv else 0
low_pct = (low / total_siv * 100) if total_siv else 0

bug_top = siv.groupby("domain_debug", dropna=False).size().sort_values(ascending=False).head(3)
bug_top_text = ", ".join([f"{htmllib.escape(str(k))} ({int(v)})" for k, v in bug_top.items()]) if len(bug_top) else "N/A"

tpt_top = siv.groupby("domain_debug", dropna=False)["days_open_num"].mean().sort_values(ascending=False).head(3)
tpt_top_text = ", ".join([f"{htmllib.escape(str(k))} ({round(float(v), 1)} days)" for k, v in tpt_top.items()]) if len(tpt_top) else "N/A"

issue = siv.copy().sort_values(["exposure", "days_open_num"], ascending=[True, False])
issue["days_open_clean"] = issue["days_open_num"].where(issue["days_open_num"].notna(), pd.to_numeric(issue["days_open"], errors="coerce"))
issue["id_linked"] = issue["id"].apply(lambda x: f'<a href="https://hsdes.intel.com/appstore/article-one/#/{int(x)}">{int(x)}</a>' if pd.notna(x) else "")
exposure_colors = {
    "1-critical": "#c0392b",
    "2-high": "#e67e22",
    "3-medium": "#2980b9",
    "4-low": "#95a5a6",
}

def color_exposure(val):
    color = exposure_colors.get(val, "#333")
    return f'<span style="color:{color};font-weight:bold">{htmllib.escape(str(val))}</span>'

issue_out = pd.DataFrame({
    "QRC Vector": issue["qrc_vector"],
    "ID": issue["id_linked"],
    "Title": issue["title"],
    "Exposure": issue["exposure"].apply(color_exposure),
    "Priority": issue["priority"],
    "Domain": issue["domain_debug"],
    "Owner": issue["owner"],
    "Days Open": issue["days_open_clean"],
})
csv_out = issue_out.copy()
csv_out["id"] = issue["id"].apply(lambda x: int(x) if pd.notna(x) else "")
csv_out["exposure"] = issue["exposure"]
csv_out.to_csv(OUT_CSV, index=False)
issue_html = issue_out.to_html(index=False, border=1, justify="left", classes="mail-table issue-table", na_rep="", escape=False)


# ---------------------------------------------------------------------------
# HTML body assembly
# ---------------------------------------------------------------------------
summary_exposure_bullets = f"""
<ul>
<li><b>Exposure details:</b> 1-critical: {crit} ({crit_pct:.1f}%), 2-high: {high} ({high_pct:.1f}%), 3-medium: {medium} ({medium_pct:.1f}%), 4-low: {low} ({low_pct:.1f}%)</li>
</ul>
"""

graph_html = build_domain_exposure_stacked_columns_html(siv)

end_disclaimer = """
<hr style='border:none;border-top:1px solid #ccc;margin:20px 0'>
<div style='font-size:9pt;color:#666;line-height:1.5'>
<p style='margin:5px 0'><b>Disclaimer:</b></p>
<ul style='margin:5px 0 5px 20px;padding:0'>
<li>This report is automatically generated using AI algorithms and may contain errors or inaccuracies.</li>
<li>The data analysis is based on HSDES database queries and should be verified with domain experts.</li>
<li>Recommendations in this report are suggestions only and should be evaluated with business context and team knowledge.</li>
<li>For questions or concerns about this report, please contact the System Debug team.</li>
</ul>
</div>
"""

html_body = f"""<html><head><style>
body{{font-family:Calibri,sans-serif;font-size:11pt;color:#222;margin:0;padding:12px 16px}}
h2.report-title{{font-family:Calibri,sans-serif;font-size:16pt;font-weight:bold;color:#1f3864;margin:0 0 4px 0;padding:0}}
.mail-table{{border-collapse:collapse;width:100%;margin:6px 0 18px 0;font-family:Calibri,sans-serif;box-shadow:0 1px 3px rgba(0,0,0,0.08)}}
.mail-table th{{background:linear-gradient(to bottom,#1f3864,#2a4a7f);color:#ffffff;border:1px solid #1a3058;padding:9px 14px;text-align:left;font-family:Calibri,sans-serif;font-size:10pt;font-weight:600;text-transform:uppercase;letter-spacing:0.5px}}
.mail-table td{{border:1px solid #d4dfe9;padding:7px 14px;vertical-align:top;font-family:Calibri,sans-serif;font-size:10.5pt;color:#333}}
.mail-table tr:nth-child(odd) td{{background:#ffffff}}
.mail-table tr:nth-child(even) td{{background:#f2f6fb}}
.mail-table tr:hover td{{background:#e8eff8}}
.mail-table tr:last-child td{{font-weight:bold;background:#dbe5f1;color:#1f3864;border-top:2px solid #4f81bd}}
.issue-table tr:last-child td{{font-weight:normal;background:#f2f6fb;color:#333;border-top:1px solid #d4dfe9}}
.sec{{margin:28px 0 10px 0;font-family:Calibri,sans-serif;font-size:12pt;font-weight:bold;color:#1f3864;background:#dbe5f1;padding:10px 16px;border-left:5px solid #e67e22;border-radius:0 4px 4px 0;letter-spacing:0.4px}}
.card{{border:1px solid #4f81bd;background:linear-gradient(to bottom,#f8fbff,#eaf1f9);padding:16px 20px;margin:12px 0 20px 0;border-radius:6px;font-family:Calibri,sans-serif;box-shadow:0 2px 6px rgba(0,0,0,0.06)}}
.disclaimer-box{{border-left:4px solid #ff8c00;background:#fffdf5;padding:10px 16px;margin:10px 0 16px 0;border-radius:0 4px 4px 0;font-size:10pt;color:#444;font-family:Calibri,sans-serif}}
ul{{margin:8px 0 6px 20px;font-family:Calibri,sans-serif}}li{{margin-bottom:6px;line-height:1.55;font-family:Calibri,sans-serif}}
a{{color:#1f3864;text-decoration:none;font-weight:500}}a:hover{{text-decoration:underline}}
</style></head><body>
<p style=\"margin:0 0 5px 0\">Hi Team,</p>

<div class=\"disclaimer-box\">
<b style=\"color:#ff6600\">AI-Generated Report:</b> This mail is automatically generated using AI. The analysis and recommendations are based on automated processing of HSDES data. Please verify data accuracy and consider domain-specific context before taking action.
</div>

<p style=\"margin:0 0 15px 0\">Below is the current status of SIV-owned sightings on NVL-Hx. These require focused attention for timely resolution and promotion through the pipeline.</p>

<div class=\"card\">
<div style=\"font-size:13pt;font-weight:bold;color:#1f3864;margin-bottom:10px;border-bottom:2px solid #4f81bd;padding-bottom:6px\">Executive Summary</div>
<div style=\"font-size:13pt;font-weight:bold;color:#1f3864\">Total SIV-owned Issues: <span style=\"color:#c0392b;font-size:14pt\">{total_siv}</span></div>
{summary_exposure_bullets}

<div style=\"margin-top:14px\"><b style=\"font-size:11.5pt;color:#1f3864\">Key Actionable Items:</b></div>
<ul>
<li><b>Top Bug Domains (by count):</b> {bug_top_text}</li>
<li><b>Highest TPT Domains (avg days open):</b> {tpt_top_text}</li>
<li><b>Backlog Risk:</b> {aged60} sightings aged 60+ days; recommend escalation and resource review</li>
<li><b>Aged 30+ days:</b> {aged30} sightings need priority review</li>
</ul>
</div>

<div class=\"sec\">Domain vs Exposure Distribution (Top 10 Domains)</div>
{graph_html}

<div class=\"sec\">1) Overall Sightings (All SIV-owned)</div>
{to_html_table(sum_all)}

<div class=\"sec\">2) Sightings Without DPMO/DPMT</div>
{to_html_table(sum_without)}

<div class=\"sec\">3) Sightings With DPMO/DPMT Only</div>
{to_html_table(sum_only)}

<div class=\"sec\">Issue List (All SIV-owned Sightings - Sorted by Exposure)</div>
{issue_html}

<p style=\"margin-top:20px;font-size:10pt;color:#999\">Generated: {pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')} | Query: {QUERY_ID}</p>
<p>Regards,<br/><b>{SIGNATURE_NAME}</b></p>

{end_disclaimer}

</body></html>"""

OUT_HTML.write_text(html_body, encoding="utf-8")


# ---------------------------------------------------------------------------
# Outlook MSG generation (closes any existing draft with same subject first)
# ---------------------------------------------------------------------------
try:
    outlook = win32com.client.Dispatch("Outlook.Application")
    inspectors = outlook.Inspectors
    for i in range(inspectors.Count, 0, -1):
        try:
            insp = inspectors.Item(i)
            item = insp.CurrentItem
            if item is not None and getattr(item, "Subject", "") == SUBJECT:
                insp.Close(1)  # 1 = olDiscard
        except Exception:
            pass
except Exception:
    pass

try:
    if OUT_MSG.exists():
        os.remove(OUT_MSG)
except Exception as e:
    print("Warning: could not delete existing MSG:", e)

outlook = win32com.client.Dispatch("Outlook.Application")
mail = outlook.CreateItem(0)
mail.To = SENDER_EMAIL
mail.Subject = SUBJECT
mail.HTMLBody = html_body
mail.Save()
mail.SaveAs(str(OUT_MSG), 3)
mail.Display()

print("Done")
print("HTML:", OUT_HTML)
print("MSG :", OUT_MSG)
print("CSV :", OUT_CSV)

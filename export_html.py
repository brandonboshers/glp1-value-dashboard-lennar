"""
Export GLP-1 Dashboard as static HTML files (one per tab).
No Python/Streamlit needed to view — just open in any browser.
"""
import sys
import os
sys.path.append(os.path.expanduser("~/Documents/dev/automation"))
os.chdir(os.path.expanduser("~/Documents/dev/projects/glp1_value_dashboard"))

import pandas as pd
import numpy as np
import plotly.graph_objects as go
from pathlib import Path

# ---------------------------------------------------------------------------
# Load data
# ---------------------------------------------------------------------------
DATA_DIR = Path("data")
OUTPUT_DIR = Path("html_export")
OUTPUT_DIR.mkdir(exist_ok=True)

df_cohort = pd.read_csv(DATA_DIR / "cohort_ER_USI.csv")
df_claims = pd.read_csv(DATA_DIR / "claims_ER_USI.csv")
df_control = pd.read_csv(DATA_DIR / "control_ER_USI.csv")
df_bio = pd.read_csv(DATA_DIR / "biometrics_ER_USI.csv")
df_engagement = pd.read_csv(DATA_DIR / "engagement_ER_USI.csv")

for df in [df_cohort, df_claims, df_control, df_bio, df_engagement]:
    df.columns = [c.upper() for c in df.columns]
    for col in df.columns:
        if col not in ("CURRENTGUID", "GUID", "INDEX_DATE", "PRIMARY_INDICATION",
                       "PERSISTENCE_COHORT", "COHORT_TYPE", "TESTNAME",
                       "PRE_STATUS", "POST_STATUS", "STATUS_DIRECTION",
                       "PRE_DOS", "POST_DOS", "LAST_FILL_DATE", "ENGAGEMENT_TIER"):
            try:
                converted = pd.to_numeric(df[col], errors="coerce")
                if converted.notna().any():
                    df[col] = converted.fillna(0)
            except (TypeError, ValueError):
                pass

# Merge
df_merged = df_claims.merge(
    df_cohort[["CURRENTGUID", "PERSISTENCE_COHORT", "PDC_12MO", "PERSISTENT_12MO",
               "PRIMARY_INDICATION", "TOTAL_FILLS", "DAYS_ON_THERAPY"]],
    on="CURRENTGUID", how="left"
)
df_merged = df_merged.merge(
    df_engagement[["CURRENTGUID", "MAU_MONTHS_POST", "ENGAGEMENT_TIER"]],
    on="CURRENTGUID", how="left"
)
df_merged["ENGAGEMENT_TIER"] = df_merged["ENGAGEMENT_TIER"].fillna("Low/No Engagement")
df_merged["PRE_TOTAL"] = df_merged["PRE_MED_PAID"] + df_merged["PRE_RX_PAID"]
df_merged["POST_TOTAL"] = df_merged["POST_MED_PAID"] + df_merged["POST_RX_PAID"]
df_merged["PCTILE"] = df_merged["PRE_TOTAL"].rank(pct=True)

n_glp1 = len(df_merged)
n_control = len(df_control)

# Control group metrics
ctrl_pre = df_control["PRE_MED_PAID"].mean()
ctrl_post = df_control["POST_MED_PAID"].mean()
ctrl_growth = (ctrl_post - ctrl_pre) / ctrl_pre * 100

# GLP-1 metrics
glp1_pre = df_merged["PRE_MED_PAID"].mean()
glp1_post = df_merged["POST_MED_PAID"].mean()
glp1_growth = (glp1_post - glp1_pre) / glp1_pre * 100

# Top tiers
top10 = df_merged[df_merged["PCTILE"] >= 0.90]
top20 = df_merged[(df_merged["PCTILE"] >= 0.80) & (df_merged["PCTILE"] < 0.90)]


# ---------------------------------------------------------------------------
# HTML template
# ---------------------------------------------------------------------------
def wrap_html(title, body_content, charts_html=""):
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{title} — GLP-1 Value Dashboard</title>
    <script src="https://cdn.plot.ly/plotly-latest.min.js"></script>
    <style>
        body {{
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            background: #0e1117;
            color: #e0e0e0;
            margin: 0;
            padding: 2rem;
            line-height: 1.6;
        }}
        h1 {{ color: #ffffff; border-bottom: 2px solid #2ecc71; padding-bottom: 0.5rem; }}
        h2 {{ color: #ffffff; margin-top: 2rem; }}
        h3 {{ color: #cccccc; }}
        .metric-row {{ display: flex; gap: 1.5rem; margin: 1rem 0; flex-wrap: wrap; }}
        .metric-card {{
            background: #1e2e3e;
            border-radius: 8px;
            padding: 1.2rem;
            min-width: 200px;
            flex: 1;
        }}
        .metric-card h4 {{ margin: 0; color: #aaa; font-size: 0.85rem; }}
        .metric-card .value {{ font-size: 1.8rem; font-weight: bold; color: #fff; margin: 0.3rem 0; }}
        .metric-card .delta {{ font-size: 0.85rem; }}
        .delta-good {{ color: #66bb6a; }}
        .delta-bad {{ color: #ef5350; }}
        .info-box {{
            background: #143d33;
            border-left: 4px solid #2ecc71;
            padding: 1rem 1.5rem;
            margin: 1rem 0;
            border-radius: 0 6px 6px 0;
        }}
        .caveat-box {{
            background: #3d3415;
            border-left: 4px solid #ffc107;
            padding: 1rem 1.5rem;
            margin: 1rem 0;
            border-radius: 0 6px 6px 0;
            color: #e0d6a8;
        }}
        table {{ border-collapse: collapse; width: 100%; margin: 1rem 0; }}
        th, td {{ padding: 0.6rem 1rem; text-align: left; border-bottom: 1px solid #333; }}
        th {{ color: #2ecc71; font-size: 0.85rem; }}
        .nav {{ margin-bottom: 2rem; }}
        .nav a {{
            color: #64b5f6;
            text-decoration: none;
            margin-right: 1.5rem;
            padding: 0.3rem 0;
            border-bottom: 2px solid transparent;
        }}
        .nav a:hover {{ border-bottom-color: #64b5f6; }}
        .nav a.active {{ border-bottom-color: #2ecc71; color: #2ecc71; }}
        .chart {{ margin: 1.5rem 0; }}
        footer {{ margin-top: 3rem; color: #666; font-size: 0.8rem; border-top: 1px solid #333; padding-top: 1rem; }}
    </style>
</head>
<body>
    <div class="nav">
        <a href="01_one_pager.html">One-Pager</a>
        <a href="02_cost_analysis.html">Cost Analysis</a>
        <a href="03_adherence.html">Adherence</a>
        <a href="04_clinical.html">Clinical</a>
        <a href="05_stratification.html">Stratification</a>
        <a href="06_methodology.html">Methodology</a>
    </div>
    <h1>{title}</h1>
    {body_content}
    {charts_html}
    <footer>
        GLP-1 Value & Outcomes Dashboard — USI | Generated {pd.Timestamp.now().strftime('%Y-%m-%d')} |
        Confidential — Sharecare, Inc.
    </footer>
</body>
</html>"""


def fig_to_html_div(fig, div_id="chart"):
    """Convert a Plotly figure to an embeddable HTML div."""
    return fig.to_html(full_html=False, include_plotlyjs=False, div_id=div_id)


# ---------------------------------------------------------------------------
# TAB 1: One-Pager
# ---------------------------------------------------------------------------
print("Exporting Tab 1: One-Pager...")

top10_pre_med = top10["PRE_MED_PAID"].mean()
top10_post_med = top10["POST_MED_PAID"].mean()
top10_savings = top10_pre_med - top10_post_med
total_savings = top10_savings * len(top10)

fig1 = go.Figure()
fig1.add_trace(go.Bar(
    name="Before GLP-1", x=["Top 10%", "Top 11-20%"],
    y=[top10_pre_med, top20["PRE_MED_PAID"].mean()],
    marker_color="#ef5350",
    text=[f"${top10_pre_med:,.0f}", f"${top20['PRE_MED_PAID'].mean():,.0f}"],
    textposition="outside",
))
fig1.add_trace(go.Bar(
    name="After GLP-1", x=["Top 10%", "Top 11-20%"],
    y=[top10_post_med, top20["POST_MED_PAID"].mean()],
    marker_color="#66bb6a",
    text=[f"${top10_post_med:,.0f}", f"${top20['POST_MED_PAID'].mean():,.0f}"],
    textposition="outside",
))
fig1.update_layout(barmode="group", title="Annual Medical Cost: Before vs After GLP-1",
                   yaxis_title="Medical Claims Paid ($)", height=400,
                   paper_bgcolor="#0e1117", plot_bgcolor="#1e2e3e",
                   font=dict(color="#e0e0e0"))

body1 = f"""
<p><strong>{n_glp1:,}</strong> USI members on GLP-1 therapy | <strong>{n_control:,}</strong> comparison group members</p>

<div class="info-box">
    <h3 style="margin:0; color:#a5d6a7;">Total Medical Savings (Top 10% High-Cost Members)</h3>
    <div style="font-size: 2.5rem; font-weight: bold; color: #66bb6a;">${total_savings:,.0f}</div>
    <p>{len(top10)} members | Pre: ${top10_pre_med:,.0f}/member → Post: ${top10_post_med:,.0f}/member</p>
</div>

<div class="metric-row">
    <div class="metric-card">
        <h4>Comparison Group Trend</h4>
        <div class="value delta-bad">+{ctrl_growth:.1f}%</div>
        <div class="delta">Natural cost growth (no GLP-1)</div>
    </div>
    <div class="metric-card">
        <h4>GLP-1 Members Growth</h4>
        <div class="value">{glp1_growth:+.1f}%</div>
        <div class="delta">Medical cost change</div>
    </div>
    <div class="metric-card">
        <h4>Top 10% Change</h4>
        <div class="value delta-good">{(top10_post_med-top10_pre_med)/top10_pre_med*100:+.1f}%</div>
        <div class="delta">${top10_savings:,.0f}/member saved</div>
    </div>
</div>

<div class="chart">{fig_to_html_div(fig1, "chart1")}</div>

<h2>Clinical Improvements (Lab-Verified)</h2>
<table>
<tr><th>Measure</th><th>N</th><th>Pre</th><th>Post</th><th>Change</th><th>% Change</th></tr>
"""
for test in ["Body Mass Index (BMI)", "Systolic Blood Pressure", "Fasting Glucose", "Triglycerides", "Hemoglobin A1C"]:
    sub = df_bio[df_bio["TESTNAME"] == test]
    if len(sub) < 20:
        continue
    pre = sub["PRE_VALUE"].mean()
    post = sub["POST_VALUE"].mean()
    chg = sub["VALUE_CHANGE"].mean()
    pct = sub["PCT_CHANGE"].mean()
    color = "delta-good" if chg < 0 else "delta-bad"
    body1 += f'<tr><td>{test}</td><td>{len(sub)}</td><td>{pre:.1f}</td><td>{post:.1f}</td><td class="{color}">{chg:+.1f}</td><td class="{color}">{pct:+.1f}%</td></tr>\n'
body1 += "</table>"

body1 += """
<div class="caveat-box">
<strong>Interpretation note:</strong> These are observed associations, not causal claims.
Members on GLP-1 may differ from controls in engagement and motivation. The comparison group
controls for the natural cost trend but does not eliminate all confounders.
</div>
"""

with open(OUTPUT_DIR / "01_one_pager.html", "w") as f:
    f.write(wrap_html("GLP-1 Therapy: Value & Outcomes", body1))


# ---------------------------------------------------------------------------
# TAB 3: Adherence
# ---------------------------------------------------------------------------
print("Exporting Tab 3: Adherence...")

df_merged["PDC_TIER"] = pd.cut(df_merged["PDC_12MO"], bins=[0, 0.60, 0.80, 1.01],
    labels=["Low (<60%)", "Moderate (60-79%)", "High (80%+)"], include_lowest=True)

fig3 = go.Figure()
adh_data = []
for tier in ["Low (<60%)", "Moderate (60-79%)", "High (80%+)"]:
    sub = df_merged[df_merged["PDC_TIER"] == tier]
    if len(sub) < 10:
        continue
    pre = sub["PRE_MED_PAID"].mean()
    post = sub["POST_MED_PAID"].mean()
    g = (post - pre) / pre * 100 if pre > 0 else 0
    adh_data.append({"tier": tier, "growth": g, "n": len(sub)})

if adh_data:
    df_adh = pd.DataFrame(adh_data)
    fig3.add_trace(go.Bar(x=df_adh["tier"], y=df_adh["growth"],
        marker_color=["#ef5350" if v > ctrl_growth else "#66bb6a" for v in df_adh["growth"]],
        text=[f"{v:+.1f}%" for v in df_adh["growth"]], textposition="outside"))
    fig3.add_hline(y=ctrl_growth, line_dash="dash", line_color="#ff8a65",
                   annotation_text=f"Control: +{ctrl_growth:.1f}%")
    fig3.update_layout(title="Medical Cost Growth by Adherence Level",
                       yaxis_title="Cost Growth (%)", height=380,
                       paper_bgcolor="#0e1117", plot_bgcolor="#1e2e3e", font=dict(color="#e0e0e0"))

body3 = f"""
<h2>Adherence Drives Outcomes</h2>
<p>Members segmented by PDC (Proportion of Days Covered) — how consistently they filled their GLP-1 prescription.</p>
<div class="chart">{fig_to_html_div(fig3, "chart3")}</div>

<h2>Persistence by Indication</h2>
<table>
<tr><th>Indication</th><th>N</th><th>12-Mo Persistence</th><th>Avg PDC</th></tr>
"""
for ind in ["Diabetes", "Weight Management"]:
    sub = df_merged[df_merged["PRIMARY_INDICATION"] == ind]
    if len(sub) < 20:
        continue
    body3 += f'<tr><td>{ind}</td><td>{len(sub)}</td><td>{sub["PERSISTENT_12MO"].mean()*100:.0f}%</td><td>{sub["PDC_12MO"].mean()*100:.0f}%</td></tr>\n'
body3 += """</table>
<div class="info-box">
<strong>Aon (Jan 2026):</strong> Members with 80%+ adherence showed 9 percentage points lower
medical cost growth at 30 months. Investing in adherence programs multiplies the value of every
GLP-1 dollar spent.
</div>
"""

with open(OUTPUT_DIR / "03_adherence.html", "w") as f:
    f.write(wrap_html("Adherence & Persistence", body3))


# ---------------------------------------------------------------------------
# TAB 2: Cost Analysis
# ---------------------------------------------------------------------------
print("Exporting Tab 2: Cost Analysis...")

fig2 = go.Figure()
for ind in ["Diabetes", "Weight Management"]:
    sub = df_merged[df_merged["PRIMARY_INDICATION"] == ind]
    if len(sub) < 20:
        continue
    pre = sub["PRE_MED_PAID"].mean()
    post = sub["POST_MED_PAID"].mean()
    fig2.add_trace(go.Bar(name=f"{ind} Pre", x=[ind], y=[pre], marker_color="#5C7AEA"))
    fig2.add_trace(go.Bar(name=f"{ind} Post", x=[ind], y=[post], marker_color="#F77F00"))
fig2.update_layout(barmode="group", title="Medical Cost by Indication: Pre vs Post",
                   yaxis_title="Avg Medical ($)", height=380,
                   paper_bgcolor="#0e1117", plot_bgcolor="#1e2e3e", font=dict(color="#e0e0e0"))

growth_diff = glp1_growth - ctrl_growth
body2 = f"""
<h2>Difference-in-Differences Framework</h2>
<p>Comparison group (obesity/diabetes, no GLP-1): <strong>+{ctrl_growth:.1f}%</strong> cost growth.<br>
GLP-1 members: <strong>{glp1_growth:+.1f}%</strong> cost growth.<br>
Differential: <strong>{growth_diff:+.1f} percentage points</strong>.</p>

<div class="metric-row">
    <div class="metric-card">
        <h4>Control Group</h4>
        <div class="value delta-bad">+{ctrl_growth:.1f}%</div>
        <div class="delta">{n_control:,} members | ${ctrl_pre:,.0f} → ${ctrl_post:,.0f}</div>
    </div>
    <div class="metric-card">
        <h4>GLP-1 Members</h4>
        <div class="value">{glp1_growth:+.1f}%</div>
        <div class="delta">{n_glp1:,} members | ${glp1_pre:,.0f} → ${glp1_post:,.0f}</div>
    </div>
    <div class="metric-card">
        <h4>Top 10% Savings</h4>
        <div class="value delta-good">-${top10_savings:,.0f}/mbr</div>
        <div class="delta">{len(top10)} members | Total: ${total_savings:,.0f}</div>
    </div>
</div>

<h2>Cost Growth by Indication</h2>
<div class="chart">{fig_to_html_div(fig2, "chart2")}</div>

<h2>Number Needed to Treat (NNT)</h2>
"""
threshold = 10000
members_above = len(df_merged[(df_merged["PRE_TOTAL"] - df_merged["POST_TOTAL"]) >= threshold])
nnt = n_glp1 / members_above if members_above > 0 else 999
body2 += f"""
<p>{members_above} of {n_glp1:,} members achieved &#36;{threshold:,}+ total cost reduction → <strong>NNT = {nnt:.1f}</strong></p>
<div class="caveat-box">
<strong>NBER (2025):</strong> "Payers facing the costs of GLP-1 coverage are unlikely to see large
savings from reduced spending on other care in the short term." Value concentrates in the high-cost
tail and compounds over 3-5 years through clinical risk reduction.
</div>
"""

with open(OUTPUT_DIR / "02_cost_analysis.html", "w") as f:
    f.write(wrap_html("Cost Analysis: GLP-1 Financial Impact", body2))


# ---------------------------------------------------------------------------
# TAB 4: Clinical Biometrics
# ---------------------------------------------------------------------------
print("Exporting Tab 4: Clinical...")

body4 = """<h2>Paired Biometric Comparisons</h2>
<p>Same member measured before and after GLP-1 start. Only members with BOTH readings included.</p>
<table>
<tr><th>Measure</th><th>N</th><th>Pre (avg)</th><th>Post (avg)</th><th>Change</th><th>% Change</th><th>% At-Risk → Goal</th></tr>
"""

bio_tests = ["Body Mass Index (BMI)", "Systolic Blood Pressure", "Fasting Glucose",
             "Triglycerides", "Hemoglobin A1C", "LDL Cholesterol", "HDL Cholesterol"]
for test in bio_tests:
    sub = df_bio[df_bio["TESTNAME"] == test]
    if len(sub) < 20:
        continue
    pre = sub["PRE_VALUE"].mean()
    post = sub["POST_VALUE"].mean()
    chg = sub["VALUE_CHANGE"].mean()
    pct = sub["PCT_CHANGE"].mean()
    at_risk = sub[sub["PRE_STATUS"].str.upper().isin(["RED", "YELLOW"])]
    goal_pct = (at_risk["STATUS_DIRECTION"] == "Improved to Goal").mean() * 100 if len(at_risk) > 0 else 0
    color = "delta-good" if (chg < 0 and test != "HDL Cholesterol") or (chg > 0 and test == "HDL Cholesterol") else "delta-bad"
    body4 += f'<tr><td>{test}</td><td>{len(sub)}</td><td>{pre:.1f}</td><td>{post:.1f}</td><td class="{color}">{chg:+.1f}</td><td class="{color}">{pct:+.1f}%</td><td>{goal_pct:.0f}%</td></tr>\n'

body4 += """</table>

<h2>What Clinical Improvements Mean for Cost</h2>
<div class="info-box">
<p>Published cost impact estimates (Milliman, RAND, JAMA):</p>
<ul>
<li>Each <strong>1 BMI point</strong> reduction → ~&#36;500/year in reduced medical spending</li>
<li>Each <strong>1% A1C point</strong> reduction → ~&#36;3,500/year in avoided diabetes complications</li>
<li>Each <strong>10 mmHg BP</strong> reduction → ~&#36;1,200/year (stroke risk -25%, MI -15%)</li>
<li>Each <strong>50 mg/dL triglyceride</strong> reduction → ~&#36;600/year</li>
</ul>
<p><strong>These are projections of expected downstream value, not measured current-year savings.</strong></p>
</div>

<div class="caveat-box">
<strong>Survivorship bias:</strong> Only members who completed a post-period biometric screening
are included. Members who disengaged may not have post readings — these results represent the
engaged subset.
</div>
"""

with open(OUTPUT_DIR / "04_clinical.html", "w") as f:
    f.write(wrap_html("Clinical Outcomes: Lab-Verified Biometric Improvements", body4))


# ---------------------------------------------------------------------------
# TAB 5: Stratification
# ---------------------------------------------------------------------------
print("Exporting Tab 5: Stratification...")

body5 = """<h2>Cost Tier Migration</h2>
<p>Members ranked by pre-period total cost. "% Moved Down" = migrated to a lower tier post-GLP-1.</p>
<table>
<tr><th>Pre Tier</th><th>N</th><th>Avg Pre</th><th>Avg Post</th><th>Change</th><th>% Moved Down</th></tr>
"""

def assign_tier(p):
    if p >= 0.99: return "Top 1%"
    if p >= 0.95: return "Top 5%"
    if p >= 0.90: return "Top 10%"
    if p >= 0.80: return "Top 20%"
    return "Below Top 20%"

df_merged["PRE_TIER"] = df_merged["PCTILE"].apply(assign_tier)
df_merged["POST_PCTILE"] = df_merged["POST_TOTAL"].rank(pct=True)
df_merged["POST_TIER"] = df_merged["POST_PCTILE"].apply(assign_tier)
tier_rank = {"Top 1%": 5, "Top 5%": 4, "Top 10%": 3, "Top 20%": 2, "Below Top 20%": 1}
df_merged["PRE_RANK"] = df_merged["PRE_TIER"].map(tier_rank)
df_merged["POST_RANK"] = df_merged["POST_TIER"].map(tier_rank)

for tier in ["Top 1%", "Top 5%", "Top 10%", "Top 20%", "Below Top 20%"]:
    sub = df_merged[df_merged["PRE_TIER"] == tier]
    if len(sub) == 0:
        continue
    moved = (sub["POST_RANK"] < sub["PRE_RANK"]).sum()
    pre_t = sub["PRE_TOTAL"].mean()
    post_t = sub["POST_TOTAL"].mean()
    chg = (post_t - pre_t) / pre_t * 100 if pre_t > 0 else 0
    color = "delta-good" if chg < 0 else "delta-bad"
    body5 += f'<tr><td>{tier}</td><td>{len(sub)}</td><td>${pre_t:,.0f}</td><td>${post_t:,.0f}</td><td class="{color}">{chg:+.1f}%</td><td>{moved/len(sub)*100:.1f}%</td></tr>\n'

body5 += """</table>

<h2>By Indication: Top 10% Utilization</h2>
<table>
<tr><th>Indication</th><th>N (Top 10%)</th><th>IP Pre/1000</th><th>IP Post/1000</th><th>ER Pre/1000</th><th>ER Post/1000</th></tr>
"""
for ind in ["Diabetes", "Weight Management"]:
    t10_sub = df_merged[(df_merged["PCTILE"] >= 0.90) & (df_merged["PRIMARY_INDICATION"] == ind)]
    if len(t10_sub) < 5:
        continue
    mm = len(t10_sub) * 12
    body5 += f'<tr><td>{ind}</td><td>{len(t10_sub)}</td><td>{t10_sub["PRE_IP_ADMITS"].sum()/mm*1000:.0f}</td><td>{t10_sub["POST_IP_ADMITS"].sum()/mm*1000:.0f}</td><td>{t10_sub["PRE_ER_VISITS"].sum()/mm*1000:.0f}</td><td>{t10_sub["POST_ER_VISITS"].sum()/mm*1000:.0f}</td></tr>\n'

body5 += "</table>"

with open(OUTPUT_DIR / "05_stratification.html", "w") as f:
    f.write(wrap_html("Population Stratification: Cost Tiers & Indication", body5))


# ---------------------------------------------------------------------------
# TAB 6: Methodology
# ---------------------------------------------------------------------------
print("Exporting Tab 6: Methodology...")

body6 = f"""
<h2>Analytical Framework</h2>
<p>Retrospective observational cohort study with Difference-in-Differences (DID) estimation.
Consistent with SOA (2025) and Aon (2026) methodology.</p>

<h3>Study Population</h3>
<table>
<tr><th>Group</th><th>N</th><th>Definition</th></tr>
<tr><td>GLP-1 Cohort</td><td>{n_glp1:,}</td><td>Members with GLP-1 fill (NDC-matched) between 2022-01 and 2025-07</td></tr>
<tr><td>Control Group</td><td>{n_control:,}</td><td>Members with E66.x/E11.x who did NOT start GLP-1</td></tr>
</table>

<h3>Key Design Decisions</h3>
<ul>
<li>Index date = first-ever GLP-1 fill per member</li>
<li>Pre-period: 12 months before index | Post-period: 12 months after</li>
<li>Biometrics post: 6+ months after index (allows clinical effect time)</li>
<li>All joins use CURRENTGUID (handles GUID shifts)</li>
<li>PaidAmt validated with REGEXP_LIKE before casting (handles empty strings)</li>
</ul>

<h3>Published References</h3>
<table>
<tr><th>Source</th><th>Finding</th></tr>
<tr><td>NBER W34678 (Yale, 2025)</td><td>Full-population savings unlikely short-term; value in high-cost tail + long-term</td></tr>
<tr><td>Aon Workforce (Jan 2026)</td><td>80%+ adherent: 9pt lower cost growth at 30 months</td></tr>
<tr><td>SOA (2025)</td><td>Multi-year risk-adjusted framework recommended</td></tr>
<tr><td>UChicago Medicare (2025)</td><td>Net &#36;48B new spending over 10yr even with reduced IP</td></tr>
<tr><td>AJMC (2025)</td><td>Persistence gaps limit ROI; savings in comorbidity reduction</td></tr>
</table>

<h3>Limitations</h3>
<ol>
<li>Observational design — no causal claims</li>
<li>Regression to the mean — high-cost members naturally regress</li>
<li>No continuous eligibility filter — disenrolled members have low post costs</li>
<li>Rx cost includes all pharmacy changes, not just GLP-1</li>
<li>Biometric survivorship bias — only engaged members have post readings</li>
<li>Control matching on diagnosis only (not propensity-scored)</li>
<li>12-month horizon — NBER suggests 3-5 years for full value</li>
</ol>

<h3>Appropriate Language</h3>
<div class="info-box">
<strong>Use:</strong> "Members showed X% less cost growth than the comparison group" / "Lab-verified biometrics confirm clinical improvement"<br>
<strong>Avoid:</strong> "GLP-1 saved &#36;X" / "ROI of X:1" / "Every member saves money"
</div>
"""

with open(OUTPUT_DIR / "06_methodology.html", "w") as f:
    f.write(wrap_html("Methodology, Limitations & References", body6))

print(f"\nDone! {len(list(OUTPUT_DIR.glob('*.html')))} HTML files exported to: {OUTPUT_DIR.resolve()}")

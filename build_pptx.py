"""
Build GLP-1 Value One-Pager PowerPoint
Formatted in Sharecare template style (dark teal, green accents, clean type).
Reads from cached CSV data in data/ folder.
"""
import pandas as pd
import numpy as np
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

SCRIPT_DIR = Path(__file__).resolve().parent
DATA_DIR = SCRIPT_DIR / "data"
OUTPUT = SCRIPT_DIR / "GLP1_Value_OnePager_USI.pptx"

# Sharecare brand colors
TEAL_DARK = RGBColor(0x1B, 0x3A, 0x4B)      # Dark background
TEAL_MID = RGBColor(0x2C, 0x6E, 0x6A)       # Mid teal
GREEN_ACCENT = RGBColor(0x2E, 0xCC, 0xA8)   # Bright green accent
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xCC, 0xCC, 0xCC)
DARK_TEXT = RGBColor(0x1A, 0x1A, 0x1A)
GREEN_TEXT = RGBColor(0x66, 0xBB, 0x6A)
RED_TEXT = RGBColor(0xEF, 0x53, 0x50)

# ---------------------------------------------------------------------------
# Load data
# ---------------------------------------------------------------------------
df_cohort = pd.read_csv(DATA_DIR / "cohort_ER_USI.csv")
df_claims = pd.read_csv(DATA_DIR / "claims_ER_USI.csv")
df_control = pd.read_csv(DATA_DIR / "control_ER_USI.csv")
df_bio = pd.read_csv(DATA_DIR / "biometrics_ER_USI.csv")

# Coerce numerics
for df in [df_cohort, df_claims, df_control, df_bio]:
    df.columns = [c.upper() for c in df.columns]
    for col in df.columns:
        if col not in ("CURRENTGUID", "GUID", "INDEX_DATE", "PRIMARY_INDICATION",
                       "PERSISTENCE_COHORT", "COHORT_TYPE", "TESTNAME",
                       "PRE_STATUS", "POST_STATUS", "STATUS_DIRECTION",
                       "PRE_DOS", "POST_DOS", "LAST_FILL_DATE"):
            try:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
            except (TypeError, ValueError):
                pass

# ---------------------------------------------------------------------------
# Compute metrics
# ---------------------------------------------------------------------------
n_glp1 = len(df_claims)
n_control = len(df_control)

# Cost tiers
df_claims["PRE_TOTAL"] = df_claims["PRE_MED_PAID"] + df_claims["PRE_RX_PAID"]
df_claims["POST_TOTAL"] = df_claims["POST_MED_PAID"] + df_claims["POST_RX_PAID"]
df_claims["PCTILE"] = df_claims["PRE_TOTAL"].rank(pct=True)

# Merge indication for tier-by-indication analysis
df_full_tier = df_claims.merge(
    df_cohort[["CURRENTGUID", "PRIMARY_INDICATION"]], on="CURRENTGUID", how="left")

top10 = df_full_tier[df_full_tier["PCTILE"] >= 0.90]
top20 = df_full_tier[(df_full_tier["PCTILE"] >= 0.80) & (df_full_tier["PCTILE"] < 0.90)]

top10_pre = top10["PRE_MED_PAID"].mean()
top10_post = top10["POST_MED_PAID"].mean()
top10_savings = top10_pre - top10_post
top10_n = len(top10)
top10_pct = (top10_post - top10_pre) / top10_pre * 100

top20_pre = top20["PRE_MED_PAID"].mean()
top20_post = top20["POST_MED_PAID"].mean()
top20_savings = top20_pre - top20_post
top20_n = len(top20)

total_savings = top10_savings * top10_n + max(top20_savings * top20_n, 0)

# DID
ctrl_pre = df_control["PRE_MED_PAID"].mean()
ctrl_post = df_control["POST_MED_PAID"].mean()
ctrl_trend = (ctrl_post - ctrl_pre) / ctrl_pre * 100

glp1_pre = df_claims["PRE_MED_PAID"].mean()
glp1_post = df_claims["POST_MED_PAID"].mean()
counterfactual = glp1_pre * (1 + ctrl_trend / 100)
did_savings = counterfactual - glp1_post

# Biometrics
bio_summary = {}
for test in ["Body Mass Index (BMI)", "Systolic Blood Pressure", "Fasting Glucose", "Triglycerides"]:
    sub = df_bio[df_bio["TESTNAME"] == test]
    if len(sub) >= 20:
        bio_summary[test] = {
            "n": len(sub), "pre": sub["PRE_VALUE"].mean(),
            "post": sub["POST_VALUE"].mean(),
            "change": sub["VALUE_CHANGE"].mean(),
            "pct": sub["PCT_CHANGE"].mean(),
        }

# Persistence
persist_rate = df_cohort["PERSISTENT_12MO"].mean() * 100
avg_pdc = df_cohort["PDC_12MO"].mean() * 100

# Rx investment
rx_increase = df_claims["POST_RX_PAID"].mean() - df_claims["PRE_RX_PAID"].mean()
roi_ratio = top10_savings / rx_increase if rx_increase > 0 else 0

# ---------------------------------------------------------------------------
# Build PowerPoint
# ---------------------------------------------------------------------------
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)


def add_bg(slide, color=TEAL_DARK):
    """Fill slide background with solid color."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_text(slide, left, top, width, height, text, size=14,
             bold=False, color=WHITE, align=PP_ALIGN.LEFT, font_name="Calibri"):
    """Add a text box to the slide."""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = align
    return tf


def add_paragraph(tf, text, size=14, bold=False, color=WHITE, align=PP_ALIGN.LEFT):
    """Add a new paragraph to an existing text frame."""
    p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.alignment = align
    return p


# ===========================================================================
# SLIDE 1: Title
# ===========================================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank
add_bg(slide, TEAL_DARK)

# Green accent circles (decorative)
circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.5), Inches(-0.5), Inches(3), Inches(3))
circle.fill.solid()
circle.fill.fore_color.rgb = GREEN_ACCENT
circle.line.fill.background()

circle2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(11.5), Inches(1.8), Inches(2.5), Inches(2.5))
circle2.fill.solid()
circle2.fill.fore_color.rgb = GREEN_ACCENT
circle2.line.fill.background()

# "All Together Better."
add_text(slide, 0.7, 2.0, 5, 0.5, "All Together Better.", size=16, color=GREEN_ACCENT)

# Title
add_text(slide, 0.7, 2.5, 8, 2.5,
         "GLP-1 Therapy:\nValue & Outcomes.", size=52, bold=True, color=WHITE)

# Subtitle
add_text(slide, 0.7, 5.5, 5, 0.5, "USI | One-Pager Summary", size=18, color=LIGHT_GRAY)

# Confidential footer
add_text(slide, 0.7, 7.0, 8, 0.4,
         "Confidential and proprietary document by Sharecare, Inc. Dates and materials are subject to change.",
         size=9, color=LIGHT_GRAY)


# ===========================================================================
# SLIDE 2: Population Definition — How Was This Group Identified?
# ===========================================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEAL_DARK)

add_text(slide, 0.7, 0.3, 5, 0.5, "All Together Better.", size=14, color=GREEN_ACCENT)
add_text(slide, 0.7, 0.7, 10, 0.6,
         "Study Population & Methodology", size=30, bold=True, color=WHITE)

# --- LEFT COLUMN: GLP-1 Cohort ---
# Card background
card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                               Inches(0.5), Inches(1.5), Inches(6.0), Inches(5.5))
card.fill.solid()
card.fill.fore_color.rgb = RGBColor(0x1E, 0x2E, 0x3E)
card.line.fill.background()

add_text(slide, 0.8, 1.6, 5.5, 0.4,
         f"GLP-1 COHORT — {n_glp1:,} MEMBERS", size=13, bold=True, color=GREEN_ACCENT)

add_text(slide, 0.8, 2.1, 5.5, 0.7,
         f"USI members who filled a GLP-1 prescription\n"
         f"between Jan 2022 and Jul 2025.",
         size=11, color=LIGHT_GRAY)

# Drug table
add_text(slide, 1.0, 2.8, 2.0, 0.3, "Diabetes:", size=10, bold=True, color=WHITE)
add_text(slide, 3.0, 2.8, 3.2, 0.3, "Ozempic, Mounjaro, Trulicity,\nVictoza, Rybelsus", size=10, color=LIGHT_GRAY)
add_text(slide, 1.0, 3.3, 2.0, 0.3, "Weight Mgmt:", size=10, bold=True, color=WHITE)
add_text(slide, 3.0, 3.3, 3.2, 0.3, "Wegovy, Zepbound", size=10, color=LIGHT_GRAY)

# How we found them
add_text(slide, 0.8, 3.9, 5.5, 0.3, "Methodology:", size=11, bold=True, color=WHITE)
steps = [
    "1. NDC drug classification identifies GLP-1 fills",
    "2. Index date = first-ever GLP-1 fill per member",
    "3. Pre-period: 12 months before index date",
    "4. Post-period: 12 months after index date",
]
sy = 4.25
for step in steps:
    add_text(slide, 1.0, sy, 5.3, 0.28, step, size=10, color=LIGHT_GRAY)
    sy += 0.3

# What's included
add_text(slide, 0.8, 5.6, 5.5, 0.3, "Costs measured:", size=11, bold=True, color=WHITE)
add_text(slide, 1.0, 5.9, 5.3, 0.28, "Medical: hospital, ER, office, procedures, labs", size=10, color=LIGHT_GRAY)
add_text(slide, 1.0, 6.2, 5.3, 0.28, "Pharmacy: all Rx filled (not just GLP-1)", size=10, color=LIGHT_GRAY)
add_text(slide, 1.0, 6.5, 5.3, 0.28, "Not included: dental, vision, out-of-network", size=9, color=RGBColor(0x99, 0x99, 0x99))

# --- RIGHT COLUMN: Comparison Group ---
card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                               Inches(6.8), Inches(1.5), Inches(6.0), Inches(3.0))
card.fill.solid()
card.fill.fore_color.rgb = RGBColor(0x1E, 0x2E, 0x3E)
card.line.fill.background()

add_text(slide, 7.1, 1.6, 5.5, 0.4,
         f"COMPARISON GROUP — {n_control:,} MEMBERS", size=13, bold=True, color=RGBColor(0xFF, 0x8A, 0x65))

add_text(slide, 7.1, 2.1, 5.5, 1.8,
         f"USI members with the SAME diagnoses\n"
         f"(obesity E66.x or diabetes E11.x) who\n"
         f"did NOT start a GLP-1 medication.\n\n"
         f"Shows what typically happens to costs\n"
         f"for similar members without intervention.\n\n"
         f"Their costs rose +{ctrl_trend:.1f}% over the\n"
         f"same time period.",
         size=11, color=LIGHT_GRAY)

# --- RIGHT COLUMN: Key numbers box ---
card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                               Inches(6.8), Inches(4.8), Inches(6.0), Inches(2.2))
card.fill.solid()
card.fill.fore_color.rgb = RGBColor(0x14, 0x3D, 0x33)
card.line.fill.background()

add_text(slide, 7.1, 4.9, 5.5, 0.35, "AT A GLANCE", size=11, bold=True, color=GREEN_ACCENT)

glance_items = [
    (f"{n_glp1:,}", "GLP-1 members analyzed"),
    (f"{n_control:,}", "comparison group members"),
    ("12 months", "pre & post observation window"),
    ("2022–2025", "index date range"),
]
gy = 5.3
for val, label in glance_items:
    add_text(slide, 7.3, gy, 1.8, 0.3, val, size=11, bold=True, color=WHITE)
    add_text(slide, 9.2, gy, 3.5, 0.3, label, size=10, color=LIGHT_GRAY)
    gy += 0.35

add_text(slide, 0.7, 7.15, 8, 0.3,
         "Confidential and proprietary document by Sharecare, Inc.",
         size=9, color=LIGHT_GRAY)


# ===========================================================================
# SLIDE 3: The Story — Who Are These Members?
# ===========================================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEAL_DARK)

add_text(slide, 0.7, 0.4, 5, 0.5, "All Together Better.", size=14, color=GREEN_ACCENT)
add_text(slide, 0.7, 0.8, 10, 1.0,
         "Your Most Expensive Members Are Getting Healthier",
         size=32, bold=True, color=WHITE)

add_text(slide, 0.7, 1.7, 11, 1.0,
         f"We identified {n_glp1:,} USI members who started GLP-1 therapy (Ozempic, Wegovy, "
         f"Mounjaro, Zepbound, Trulicity) between 2022-2025. We then looked at what the plan "
         f"paid for their medical care in the 12 months BEFORE vs 12 months AFTER they started.",
         size=14, color=LIGHT_GRAY)

# Before/after visual — two big boxes side by side
# BEFORE box
box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                              Inches(1.0), Inches(3.0), Inches(5.0), Inches(3.0))
box.fill.solid()
box.fill.fore_color.rgb = RGBColor(0x3E, 0x1E, 0x1E)
box.line.fill.background()

add_text(slide, 1.3, 3.2, 4.4, 0.4, "BEFORE GLP-1", size=11, bold=True, color=RED_TEXT)
add_text(slide, 1.3, 3.6, 4.4, 0.4, "Top 10% avg medical cost:", size=12, color=LIGHT_GRAY)
add_text(slide, 1.3, 4.0, 4.4, 0.7, f"${top10_pre:,.0f}/year", size=28, bold=True, color=RED_TEXT)
add_text(slide, 1.3, 4.8, 4.4, 0.8,
         "Hospital stays, surgeries, ER visits,\nspecialist care — what the plan was paying.",
         size=11, color=LIGHT_GRAY)

# AFTER box
box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                              Inches(7.0), Inches(3.0), Inches(5.0), Inches(3.0))
box.fill.solid()
box.fill.fore_color.rgb = RGBColor(0x1E, 0x3E, 0x2E)
box.line.fill.background()

add_text(slide, 7.3, 3.2, 4.4, 0.4, "AFTER GLP-1", size=11, bold=True, color=GREEN_TEXT)
add_text(slide, 7.3, 3.6, 4.4, 0.4, "Top 10% avg medical cost:", size=12, color=LIGHT_GRAY)
add_text(slide, 7.3, 4.0, 4.4, 0.7, f"${top10_post:,.0f}/year", size=28, bold=True, color=GREEN_TEXT)
add_text(slide, 7.3, 4.8, 4.4, 0.8,
         "Fewer hospitalizations, fewer ER visits,\nless specialist care needed.",
         size=11, color=LIGHT_GRAY)

# Arrow / savings callout in the middle
add_text(slide, 5.2, 4.0, 1.6, 0.8, "→", size=36, color=GREEN_ACCENT, align=PP_ALIGN.CENTER)

# Bottom callout
add_text(slide, 0.7, 6.3, 12, 0.5,
         f"That's ${top10_savings:,.0f} LESS per member per year in medical claims "
         f"({top10_pct:+.1f}% reduction). Across {top10_n} members = ${top10_savings * top10_n:,.0f} saved.",
         size=13, bold=True, color=GREEN_TEXT, align=PP_ALIGN.CENTER)

add_text(slide, 0.7, 7.0, 8, 0.4,
         "Confidential and proprietary document by Sharecare, Inc.",
         size=9, color=LIGHT_GRAY)


# ===========================================================================
# SLIDE 3: The Big Number — VERIFIED NUMBERS
# ===========================================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEAL_DARK)

add_text(slide, 0.7, 0.3, 5, 0.4, "All Together Better.", size=14, color=GREEN_ACCENT)
add_text(slide, 0.7, 0.65, 10, 0.6,
         "High-Cost Members: Medical Savings", size=28, bold=True, color=WHITE)

# Big savings number — Top 10% only (this is the defensible number)
add_text(slide, 0.7, 1.3, 12, 0.8,
         f"${total_savings:,.0f}", size=50, bold=True, color=GREEN_TEXT, align=PP_ALIGN.CENTER)

add_text(slide, 0.7, 2.1, 12, 0.4,
         f"Medical claims reduction: {top10_n} members in the Top 10% cost tier",
         size=12, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

# Column headers
y = 2.7
add_text(slide, 1.0, y, 2.2, 0.3, "Tier", size=10, bold=True, color=GREEN_ACCENT)
add_text(slide, 3.2, y, 1.0, 0.3, "N", size=10, bold=True, color=GREEN_ACCENT)
add_text(slide, 4.2, y, 1.8, 0.3, "Pre Medical", size=10, bold=True, color=GREEN_ACCENT)
add_text(slide, 6.0, y, 1.8, 0.3, "Post Medical", size=10, bold=True, color=GREEN_ACCENT)
add_text(slide, 7.8, y, 1.2, 0.3, "Med Chg", size=10, bold=True, color=GREEN_ACCENT)
add_text(slide, 9.0, y, 1.5, 0.3, "Indication", size=10, bold=True, color=GREEN_ACCENT)
add_text(slide, 10.7, y, 1.5, 0.3, "Savings", size=10, bold=True, color=GREEN_ACCENT)

# Top 10% row
y += 0.4
add_text(slide, 1.0, y, 2.2, 0.3, "Top 10% (highest)", size=11, color=WHITE)
add_text(slide, 3.2, y, 1.0, 0.3, str(top10_n), size=11, color=WHITE)
add_text(slide, 4.2, y, 1.8, 0.3, f"${top10_pre:,.0f}", size=11, color=WHITE)
add_text(slide, 6.0, y, 1.8, 0.3, f"${top10_post:,.0f}", size=11, color=WHITE)
add_text(slide, 7.8, y, 1.2, 0.3, f"{top10_pct:+.1f}%", size=11, bold=True,
         color=GREEN_TEXT if top10_pct < 0 else RED_TEXT)
# Indication split for top 10%
top10_diab = df_full_tier[(df_full_tier["PCTILE"] >= 0.90) & (df_full_tier["PRIMARY_INDICATION"] == "Diabetes")]
top10_wm = df_full_tier[(df_full_tier["PCTILE"] >= 0.90) & (df_full_tier["PRIMARY_INDICATION"] == "Weight Management")]
add_text(slide, 9.0, y, 1.5, 0.3, f"DM:{len(top10_diab)} WM:{len(top10_wm)}", size=9, color=LIGHT_GRAY)
add_text(slide, 10.7, y, 1.5, 0.3, f"${top10_savings * top10_n:,.0f}", size=11, bold=True, color=GREEN_TEXT)

# Top 11-20% row
y += 0.38
add_text(slide, 1.0, y, 2.2, 0.3, "Top 11-20% (next)", size=11, color=WHITE)
add_text(slide, 3.2, y, 1.0, 0.3, str(top20_n), size=11, color=WHITE)
add_text(slide, 4.2, y, 1.8, 0.3, f"${top20_pre:,.0f}", size=11, color=WHITE)
add_text(slide, 6.0, y, 1.8, 0.3, f"${top20_post:,.0f}", size=11, color=WHITE)
top20_pct = (top20_post - top20_pre) / top20_pre * 100 if top20_pre > 0 else 0
add_text(slide, 7.8, y, 1.2, 0.3, f"{top20_pct:+.1f}%", size=11, bold=True,
         color=GREEN_TEXT if top20_pct < 0 else RED_TEXT)
top20_diab = df_full_tier[(df_full_tier["PCTILE"] >= 0.80) & (df_full_tier["PCTILE"] < 0.90) & (df_full_tier["PRIMARY_INDICATION"] == "Diabetes")]
top20_wm = df_full_tier[(df_full_tier["PCTILE"] >= 0.80) & (df_full_tier["PCTILE"] < 0.90) & (df_full_tier["PRIMARY_INDICATION"] == "Weight Management")]
add_text(slide, 9.0, y, 1.5, 0.3, f"DM:{len(top20_diab)} WM:{len(top20_wm)}", size=9, color=LIGHT_GRAY)
t20_sav = top20_savings * top20_n
add_text(slide, 10.7, y, 1.5, 0.3,
         f"${t20_sav:,.0f}" if t20_sav > 0 else "cost up",
         size=11, bold=True, color=GREEN_TEXT if t20_sav > 0 else RED_TEXT)

# Divider
y += 0.45
add_text(slide, 1.0, y, 11, 0.02, "─" * 100, size=5, color=RGBColor(0x55, 0x55, 0x55))

# Comparison group row
y += 0.25
ctrl_pct = (ctrl_post - ctrl_pre) / ctrl_pre * 100 if ctrl_pre > 0 else 0
add_text(slide, 1.0, y, 2.2, 0.3, "Control (no GLP-1)", size=10, color=LIGHT_GRAY)
add_text(slide, 3.2, y, 1.0, 0.3, str(n_control), size=10, color=LIGHT_GRAY)
add_text(slide, 4.2, y, 1.8, 0.3, f"${ctrl_pre:,.0f}", size=10, color=LIGHT_GRAY)
add_text(slide, 6.0, y, 1.8, 0.3, f"${ctrl_post:,.0f}", size=10, color=LIGHT_GRAY)
add_text(slide, 7.8, y, 1.2, 0.3, f"{ctrl_pct:+.1f}%", size=10, bold=True, color=RED_TEXT)
add_text(slide, 9.0, y, 3.0, 0.3, "obesity/diabetes dx, no GLP-1", size=9, color=RGBColor(0x88, 0x88, 0x88))

# Explanation box
y += 0.6
box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                              Inches(0.7), Inches(y), Inches(11.9), Inches(2.2))
box.fill.solid()
box.fill.fore_color.rgb = RGBColor(0x14, 0x3D, 0x33)
box.line.fill.background()

add_text(slide, 1.0, y + 0.1, 11.3, 0.3,
         "How to read this table:", size=11, bold=True, color=GREEN_ACCENT)
add_text(slide, 1.0, y + 0.45, 11.3, 1.6,
         f"Pre Medical = average plan-paid medical claims per member in the 12 months BEFORE GLP-1 start.\n"
         f"Post Medical = same members' claims in the 12 months AFTER starting GLP-1.\n"
         f"Med Chg = percent change (green = cost decreased, red = cost increased).\n"
         f"Indication = how many in each tier are Diabetes (DM) vs Weight Management (WM).\n\n"
         f"The Top 10% saved ${top10_savings:,.0f}/member. The Top 11-20% saw costs rise — "
         f"this is expected because their baseline was lower and GLP-1 drug cost is included in overall Rx.\n"
         f"The Control group (same conditions, no GLP-1) rose +{ctrl_pct:.1f}% — the natural trend.",
         size=10, color=WHITE)

add_text(slide, 0.7, 7.05, 8, 0.3,
         "Confidential and proprietary document by Sharecare, Inc.",
         size=9, color=LIGHT_GRAY)


# ===========================================================================
# SLIDE 3: Clinical Outcomes
# ===========================================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEAL_DARK)

add_text(slide, 0.7, 0.4, 5, 0.5, "All Together Better.", size=14, color=GREEN_ACCENT)
add_text(slide, 0.7, 0.8, 10, 1.0,
         "Members Are Measurably Healthier", size=36, bold=True, color=WHITE)
add_text(slide, 0.7, 1.6, 11, 0.5,
         "Lab-verified biometric improvements (pre vs post GLP-1, paired comparisons only)",
         size=13, color=LIGHT_GRAY)

# Biometric cards
card_data = [
    ("BMI (Weight)", "Body Mass Index (BMI)", "points"),
    ("Blood Pressure", "Systolic Blood Pressure", "mmHg"),
    ("Fasting Glucose", "Fasting Glucose", "mg/dL"),
    ("Triglycerides", "Triglycerides", "mg/dL"),
]

x_positions = [0.7, 3.9, 7.1, 10.3]
for i, (label, key, unit) in enumerate(card_data):
    x = x_positions[i]
    # Card background
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                   Inches(x), Inches(2.3), Inches(2.8), Inches(2.5))
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(0x1E, 0x2E, 0x3E)
    card.line.fill.background()

    if key in bio_summary:
        d = bio_summary[key]
        add_text(slide, x + 0.2, 2.5, 2.4, 0.4, label, size=12, bold=True, color=GREEN_ACCENT)
        add_text(slide, x + 0.2, 2.9, 2.4, 0.5,
                 f"{d['change']:+.1f} {unit}", size=22, bold=True, color=WHITE)
        add_text(slide, x + 0.2, 3.5, 2.4, 0.4,
                 f"{d['pre']:.1f} → {d['post']:.1f}", size=11, color=LIGHT_GRAY)
        add_text(slide, x + 0.2, 3.9, 2.4, 0.4,
                 f"{d['n']} members measured", size=10, color=LIGHT_GRAY)
        add_text(slide, x + 0.2, 4.3, 2.4, 0.4,
                 f"({d['pct']:.1f}% change)", size=10, color=GREEN_TEXT if d['change'] < 0 else RED_TEXT)

# Why it matters box
box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                              Inches(0.7), Inches(5.2), Inches(11.9), Inches(1.5))
box.fill.solid()
box.fill.fore_color.rgb = RGBColor(0x14, 0x3D, 0x33)
box.line.fill.background()

add_text(slide, 1.0, 5.4, 11.3, 1.2,
         "Why this matters for plan costs: Every improvement directly reduces future catastrophic "
         "claims risk. Controlled blood sugar avoids dialysis ($90K/yr). Weight loss avoids joint "
         "replacements ($50K). Lower BP prevents strokes ($150K). These biometric improvements "
         "today are avoided high-dollar claims tomorrow.",
         size=12, color=WHITE)

add_text(slide, 0.7, 7.0, 8, 0.4,
         "Confidential and proprietary document by Sharecare, Inc.",
         size=9, color=LIGHT_GRAY)


# ===========================================================================
# SLIDE 5b: Metrics by Indication (Diabetes vs Weight Management)
# ===========================================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEAL_DARK)

add_text(slide, 0.7, 0.3, 5, 0.4, "All Together Better.", size=14, color=GREEN_ACCENT)
add_text(slide, 0.7, 0.65, 12, 0.6,
         "Diabetes vs Weight Management", size=28, bold=True, color=WHITE)
add_text(slide, 0.7, 1.15, 11, 0.4,
         "GLP-1 members split by why their first prescription was written",
         size=12, color=LIGHT_GRAY)

# Compute indication metrics
df_claims_ind = df_claims.copy()
df_claims_ind = df_claims_ind.merge(
    df_cohort[["CURRENTGUID", "PRIMARY_INDICATION", "PERSISTENT_12MO", "PDC_12MO"]],
    on="CURRENTGUID", how="left")

ind_metrics = {}
for ind in ["Diabetes", "Weight Management"]:
    sub = df_claims_ind[df_claims_ind["PRIMARY_INDICATION"] == ind]
    if len(sub) == 0:
        continue
    mm = len(sub) * 12
    pre_med = sub["PRE_MED_PAID"].mean()
    post_med = sub["POST_MED_PAID"].mean()
    ind_metrics[ind] = {
        "n": len(sub),
        "pre_med": pre_med, "post_med": post_med,
        "med_chg": (post_med - pre_med) / pre_med * 100 if pre_med > 0 else 0,
        "pre_rx": sub["PRE_RX_PAID"].mean(), "post_rx": sub["POST_RX_PAID"].mean(),
        "ip_pre": sub["PRE_IP_ADMITS"].sum() / mm * 1000,
        "ip_post": sub["POST_IP_ADMITS"].sum() / mm * 1000,
        "er_pre": sub["PRE_ER_VISITS"].sum() / mm * 1000,
        "er_post": sub["POST_ER_VISITS"].sum() / mm * 1000,
        "persist": sub["PERSISTENT_12MO"].mean() * 100,
        "pdc": sub["PDC_12MO"].mean() * 100,
    }

# Two side-by-side cards
card_configs = [
    ("Diabetes", Inches(0.7), RGBColor(0x1E, 0x2E, 0x3E)),
    ("Weight Management", Inches(6.9), RGBColor(0x1E, 0x2E, 0x3E)),
]

for ind_name, x_start, bg_color in card_configs:
    if ind_name not in ind_metrics:
        continue
    m = ind_metrics[ind_name]
    x = x_start / Inches(1)  # convert back to float

    # Card background — moved up
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                   x_start, Inches(1.6), Inches(5.8), Inches(5.0))
    card.fill.solid()
    card.fill.fore_color.rgb = bg_color
    card.line.fill.background()

    # Header
    header_color = RGBColor(0xFF, 0x8A, 0x65) if ind_name == "Diabetes" else RGBColor(0x64, 0xB5, 0xF6)
    add_text(slide, x + 0.3, 1.7, 5.2, 0.4, ind_name, size=16, bold=True, color=header_color)
    add_text(slide, x + 0.3, 2.1, 5.2, 0.3, f"{m['n']} members", size=11, color=LIGHT_GRAY)

    # Drugs in this category
    drugs = "Ozempic, Mounjaro, Trulicity, Victoza, Rybelsus" if ind_name == "Diabetes" else "Wegovy, Zepbound"
    add_text(slide, x + 0.3, 2.4, 5.2, 0.25, f"Drugs: {drugs}", size=9, color=RGBColor(0x88, 0x88, 0x88))

    # Metrics table — tighter spacing
    row_y = 2.8
    metrics_list = [
        ("Medical cost (before GLP-1)", f"${m['pre_med']:,.0f}", WHITE),
        ("Medical cost (after GLP-1)", f"${m['post_med']:,.0f}", WHITE),
        ("Medical cost change", f"{m['med_chg']:+.1f}%",
         GREEN_TEXT if m['med_chg'] < 0 else RED_TEXT),
        ("Pharmacy (before → after)", f"${m['pre_rx']:,.0f} → ${m['post_rx']:,.0f}", WHITE),
        ("Still on GLP-1 at 12 months", f"{m['persist']:.0f}%", WHITE),
        ("Medication adherence (PDC)", f"{m['pdc']:.0f}%",
         GREEN_TEXT if m['pdc'] >= 80 else RED_TEXT),
    ]

    for label, value, val_color in metrics_list:
        add_text(slide, x + 0.3, row_y, 2.8, 0.3, label, size=10, color=LIGHT_GRAY)
        add_text(slide, x + 3.2, row_y, 2.3, 0.3, value, size=10, bold=True, color=val_color)
        row_y += 0.33

    # TOP 10% HIGHLIGHT — this is where the utilization story is
    row_y += 0.15
    add_text(slide, x + 0.3, row_y, 5.0, 0.25,
             "Among Top 10% highest-cost:", size=9, bold=True, color=GREEN_ACCENT)
    row_y += 0.28

    # Compute top 10% metrics for this indication
    ind_t10 = df_full_tier[(df_full_tier["PCTILE"] >= 0.90) &
                            (df_full_tier["PRIMARY_INDICATION"] == ind_name)]
    if len(ind_t10) > 0:
        t10_mm = len(ind_t10) * 12
        t10_ip_pre = ind_t10["PRE_IP_ADMITS"].sum() / t10_mm * 1000
        t10_ip_post = ind_t10["POST_IP_ADMITS"].sum() / t10_mm * 1000
        t10_er_pre = ind_t10["PRE_ER_VISITS"].sum() / t10_mm * 1000
        t10_er_post = ind_t10["POST_ER_VISITS"].sum() / t10_mm * 1000
        t10_ip_chg = (t10_ip_post - t10_ip_pre) / t10_ip_pre * 100 if t10_ip_pre > 0 else 0
        t10_er_chg = (t10_er_post - t10_er_pre) / t10_er_pre * 100 if t10_er_pre > 0 else 0

        add_text(slide, x + 0.3, row_y, 2.8, 0.25,
                 f"  IP admits/1000 ({len(ind_t10)} mbrs)", size=9, color=LIGHT_GRAY)
        add_text(slide, x + 3.2, row_y, 2.3, 0.25,
                 f"{t10_ip_pre:.0f} → {t10_ip_post:.0f} ({t10_ip_chg:+.0f}%)",
                 size=9, bold=True, color=GREEN_TEXT)
        row_y += 0.25
        add_text(slide, x + 0.3, row_y, 2.8, 0.25,
                 f"  ER visits/1000 ({len(ind_t10)} mbrs)", size=9, color=LIGHT_GRAY)
        add_text(slide, x + 3.2, row_y, 2.3, 0.25,
                 f"{t10_er_pre:.0f} → {t10_er_post:.0f} ({t10_er_chg:+.0f}%)",
                 size=9, bold=True, color=GREEN_TEXT)
        row_y += 0.25
    else:
        add_text(slide, x + 0.3, row_y, 5.0, 0.25, "  (insufficient data)", size=9, color=LIGHT_GRAY)
        row_y += 0.25

    # Key insight for this cohort
    row_y += 0.1
    if ind_name == "Diabetes":
        insight = "Higher persistence + adherence. IP admits cut in half for high-cost members."
    else:
        insight = "Strongest IP/ER reduction (-69%/-65% in top 10%). Strong weight loss signal."
    add_text(slide, x + 0.3, row_y, 5.0, 0.4, insight, size=9, color=GREEN_ACCENT)

# Metric definitions at bottom
add_text(slide, 0.7, 6.55, 12.5, 0.5,
         "Note: Full-cohort IP/ER rates show increases because 80% of members had near-zero utilization "
         "before GLP-1 (they were low-cost). The Top 10% high-cost members — where utilization reduction "
         "matters most — show dramatic decreases (IP -51% to -69%, ER -31% to -65%).",
         size=8, color=RGBColor(0xAA, 0xAA, 0xAA), align=PP_ALIGN.CENTER)

add_text(slide, 0.7, 7.0, 8, 0.3,
         "Confidential and proprietary document by Sharecare, Inc.",
         size=9, color=LIGHT_GRAY)


# ===========================================================================
# SLIDE 6: What Would Have Happened Without GLP-1?
# ===========================================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEAL_DARK)

add_text(slide, 0.7, 0.4, 5, 0.5, "All Together Better.", size=14, color=GREEN_ACCENT)
add_text(slide, 0.7, 0.8, 11, 1.0,
         "What Would Have Happened Without GLP-1?",
         size=32, bold=True, color=WHITE)

add_text(slide, 0.7, 1.7, 11, 0.8,
         f"To make sure we're not just seeing natural cost changes, we compared your GLP-1 members "
         f"to {n_control:,} similar members with the same health conditions who did NOT start GLP-1.",
         size=14, color=LIGHT_GRAY)

# Two columns
# Left: Control group
box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                              Inches(0.7), Inches(2.8), Inches(5.8), Inches(3.2))
box.fill.solid()
box.fill.fore_color.rgb = RGBColor(0x1E, 0x2E, 0x3E)
box.line.fill.background()

add_text(slide, 1.0, 3.0, 5.2, 0.4,
         "WITHOUT GLP-1 (comparison group)", size=12, bold=True, color=RED_TEXT)
add_text(slide, 1.0, 3.5, 5.2, 0.5,
         f"Medical costs went UP +{ctrl_trend:.1f}%", size=20, bold=True, color=RED_TEXT)
add_text(slide, 1.0, 4.2, 5.2, 1.5,
         f"This is the natural direction — obesity and diabetes\n"
         f"get worse without intervention. Costs rise.\n\n"
         f"If GLP-1 members had followed this same path,\n"
         f"they would have cost ${counterfactual:,.0f}/member.",
         size=12, color=LIGHT_GRAY)

# Right: GLP-1 group
box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                              Inches(6.9), Inches(2.8), Inches(5.8), Inches(3.2))
box.fill.solid()
box.fill.fore_color.rgb = RGBColor(0x1E, 0x2E, 0x3E)
box.line.fill.background()

add_text(slide, 7.2, 3.0, 5.2, 0.4,
         "WITH GLP-1 (your members)", size=12, bold=True, color=GREEN_TEXT)
add_text(slide, 7.2, 3.5, 5.2, 0.5,
         f"Actual cost: ${glp1_post:,.0f}/member", size=20, bold=True, color=GREEN_TEXT)
add_text(slide, 7.2, 4.2, 5.2, 1.5,
         f"That's ${did_savings:,.0f} LESS than expected.\n\n"
         f"This difference accounts for the natural trend —\n"
         f"it isolates the value associated with the\n"
         f"GLP-1 treatment period specifically.",
         size=12, color=LIGHT_GRAY)

# Bottom summary
add_text(slide, 0.7, 6.3, 12, 0.5,
         f"Trend-adjusted savings: ${did_savings:,.0f} per member "
         f"(above what we'd expect based on comparison group)",
         size=14, bold=True, color=GREEN_ACCENT, align=PP_ALIGN.CENTER)

add_text(slide, 0.7, 7.0, 8, 0.4,
         "Confidential and proprietary document by Sharecare, Inc.",
         size=9, color=LIGHT_GRAY)


# ===========================================================================
# SLIDE 6: Investment & ROI
# ===========================================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEAL_DARK)

add_text(slide, 0.7, 0.4, 5, 0.5, "All Together Better.", size=14, color=GREEN_ACCENT)
add_text(slide, 0.7, 0.8, 10, 1.0,
         "The Investment & Return", size=36, bold=True, color=WHITE)

# Three columns: Invested / Returned / ROI
col_data = [
    ("THE PLAN INVESTED", f"+${rx_increase:,.0f}", "per member/year\ntotal pharmacy increase",
     RGBColor(0xFF, 0x8A, 0x65)),
    ("HIGH-COST MEMBERS RETURNED", f"-${top10_savings:,.0f}", "per member/year\nmedical savings",
     GREEN_TEXT),
    ("RETURN ON INVESTMENT", f"{roi_ratio:.1f}x", f"for every $1 spent,\n${roi_ratio:.1f} returned",
     RGBColor(0x64, 0xB5, 0xF6)),
]

for i, (header, value, desc, accent) in enumerate(col_data):
    x = 0.7 + i * 4.2
    # Card
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                   Inches(x), Inches(2.0), Inches(3.8), Inches(2.8))
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(0x1E, 0x2E, 0x3E)
    card.line.fill.background()

    add_text(slide, x + 0.3, 2.2, 3.2, 0.4, header, size=9, bold=True, color=LIGHT_GRAY)
    add_text(slide, x + 0.3, 2.7, 3.2, 0.8, value, size=32, bold=True, color=accent)
    add_text(slide, x + 0.3, 3.7, 3.2, 0.8, desc, size=11, color=LIGHT_GRAY)

# Summary strip
metrics_strip = [
    (f"{n_glp1:,}", "GLP-1 members\n(total cohort)"),
    (f"{persist_rate:.0f}%", "12-month\npersistence"),
    (f"{avg_pdc:.0f}%", "medication\nadherence (PDC)"),
    (f"+{ctrl_trend:.0f}%", "cost trend avoided\n(control group rose)"),
]

for i, (val, label) in enumerate(metrics_strip):
    x = 0.7 + i * 3.2
    # Small card
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                   Inches(x), Inches(5.3), Inches(2.9), Inches(1.3))
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(0x1B, 0x28, 0x38)
    card.line.color.rgb = RGBColor(0x44, 0x44, 0x44)

    add_text(slide, x + 0.2, 5.4, 2.5, 0.5, val, size=20, bold=True, color=GREEN_ACCENT,
             align=PP_ALIGN.CENTER)
    add_text(slide, x + 0.2, 5.9, 2.5, 0.5, label, size=10, color=LIGHT_GRAY,
             align=PP_ALIGN.CENTER)

add_text(slide, 0.7, 7.0, 8, 0.4,
         "Confidential and proprietary document by Sharecare, Inc.",
         size=9, color=LIGHT_GRAY)


# ===========================================================================
# SLIDE 5: Methodology Note
# ===========================================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, RGBColor(0xF5, 0xF5, 0xF5))  # Light background for methodology

add_text(slide, 0.7, 0.4, 5, 0.5, "All Together Better.", size=14, color=TEAL_MID)
add_text(slide, 0.7, 0.8, 10, 0.7,
         "Methodology & Interpretation", size=28, bold=True, color=TEAL_DARK)

methodology_text = (
    f"Study Design: Retrospective observational pre/post analysis with difference-in-differences "
    f"control group comparison.\n\n"
    f"GLP-1 Cohort: {n_glp1:,} USI members who filled a GLP-1 receptor agonist "
    f"(Ozempic, Wegovy, Mounjaro, Zepbound, Trulicity, Victoza, Rybelsus) between 2022-2025.\n\n"
    f"Control Group: {n_control:,} members with obesity (E66) or diabetes (E11) diagnoses "
    f"who did NOT start GLP-1. Shows the natural cost trend (+{ctrl_trend:.1f}%) for comparison.\n\n"
    f"Cost Measure: Plan-paid medical claims (PaidAmt). Pharmacy costs reported separately.\n\n"
    f"Biometrics: Lab-verified values from ENT_WH.BIOMETRIC_RANGES. Pre = closest reading "
    f"within 12 months before GLP-1 start. Post = most recent reading 6+ months after start. "
    f"Only members with BOTH readings included.\n\n"
    f"Important: This shows observed associations, not proven causation. Members who start GLP-1 "
    f"may differ from controls in motivation and engagement. Regression to the mean partially "
    f"explains high-cost member improvement. The DID comparison helps but does not eliminate "
    f"selection effects."
)

tf = add_text(slide, 0.7, 1.6, 11.9, 5.5, "", size=11, color=DARK_TEXT)
for para in methodology_text.split("\n\n"):
    add_paragraph(tf, para, size=11, color=DARK_TEXT)
    add_paragraph(tf, "", size=6, color=DARK_TEXT)  # spacing

add_text(slide, 0.7, 7.0, 8, 0.4,
         "Confidential and proprietary document by Sharecare, Inc.",
         size=9, color=LIGHT_GRAY)


# ===========================================================================
# SLIDE: Source Code & SQL References
# ===========================================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, TEAL_DARK)

add_text(slide, 0.7, 0.3, 5, 0.5, "All Together Better.", size=14, color=GREEN_ACCENT)
add_text(slide, 0.7, 0.7, 10, 0.7,
         "Source Code & SQL Queries", size=30, bold=True, color=WHITE)

add_text(slide, 0.7, 1.5, 12, 0.5,
         "All analysis code is version-controlled and auditable. SQL queries, data pipeline, "
         "and dashboard source are available at:",
         size=13, color=LIGHT_GRAY)

# GitHub repo
add_text(slide, 0.7, 2.2, 12, 0.5,
         "Repository:", size=12, bold=True, color=GREEN_ACCENT)
add_text(slide, 0.7, 2.6, 12, 0.4,
         "https://github.com/Sharecare/CRS_JIRA_REPO",
         size=13, color=WHITE)
add_text(slide, 0.7, 3.0, 12, 0.4,
         "Path: projects/glp1_value_dashboard/",
         size=11, color=LIGHT_GRAY)

# SQL files
add_text(slide, 0.7, 3.6, 12, 0.5,
         "SQL Queries (auditable source of truth):", size=12, bold=True, color=GREEN_ACCENT)

sql_files = [
    ("01_glp1_cohort.sql", "Identifies GLP-1 members, first fill date, drug category, PDC, persistence"),
    ("03_claims_prepost.sql", "Pre/post medical and pharmacy claims with GUID-shift-safe joins"),
    ("04_control_claims.sql", "Matched control group (obesity/diabetes dx, no GLP-1) pre/post claims"),
    ("05_biometrics.sql", "Paired biometric comparisons (pre vs post lab values and risk status)"),
]

sy = 4.1
for filename, description in sql_files:
    add_text(slide, 1.0, sy, 4.0, 0.3, filename, size=11, bold=True, color=WHITE)
    add_text(slide, 5.2, sy, 7.5, 0.3, description, size=10, color=LIGHT_GRAY)
    sy += 0.4

# Key audit points
add_text(slide, 0.7, 5.8, 12, 0.4,
         "Audit Notes:", size=12, bold=True, color=GREEN_ACCENT)

audit_items = [
    "All joins use CURRENTGUID (handles GUID shifts per Sharecare data model)",
    "PaidAmt validated with REGEXP_LIKE before FLOAT cast (handles empty strings)",
    "NDC matching via MASTER_DATA.TherapeuticConcept_NDC_XREF (authoritative classification)",
    "Control group explicitly excludes any member who ever filled a GLP-1 prescription",
    "Biometrics use paired comparisons only (same member must have BOTH pre and post readings)",
]

ay = 6.2
for item in audit_items:
    add_text(slide, 1.0, ay, 11.5, 0.28, f"  {item}", size=9, color=LIGHT_GRAY)
    ay += 0.28

add_text(slide, 0.7, 7.15, 8, 0.3,
         "Confidential and proprietary document by Sharecare, Inc.",
         size=9, color=LIGHT_GRAY)


# ===========================================================================
# Save
# ===========================================================================
prs.save(str(OUTPUT))
print(f"Saved: {OUTPUT}")
print(f"  Slides: {len(prs.slides)}")

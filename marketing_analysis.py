"""
====================================================================
PORTFOLIO PROJECT: Marketing Campaign Performance Analysis
Medior Marketing Data Analyst
====================================================================
Dataset : marketing_data.csv  (456 days, Jan 2023 – Mar 2024)
Channels: Google Ads | Meta/Facebook Ads | Email | Organic
Focus   : Campaign ON vs OFF comparison, ROAS, CPA, channel attribution
Output  : marketing_report.xlsx
====================================================================
"""

import pandas as pd
import numpy as np
from scipy import stats
from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side)
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, CellIsRule
from openpyxl.styles.differential import DifferentialStyle
import warnings
warnings.filterwarnings("ignore")

# ══════════════════════════════════════════════════════════════════
# LOAD & PREPARE
# ══════════════════════════════════════════════════════════════════
df = pd.read_csv("marketing_data.csv", parse_dates=["date"])
df["week"] = df["date"].dt.isocalendar().week.astype(int)
df["year"] = df["date"].dt.year
df["quarter"] = "Q" + df["date"].dt.quarter.astype(str) + " " + df["year"].astype(str)

on  = df[df["campaign_active"] == "YES"]
off = df[df["campaign_active"] == "NO"]

print(f"📂 Dataset: {len(df)} days")
print(f"   ON : {len(on)} days | OFF: {len(off)} days")

# ══════════════════════════════════════════════════════════════════
# ANALYSIS 1: ON vs OFF comparison
# ══════════════════════════════════════════════════════════════════
def avg(s): return round(s.mean(), 2)

comparison = pd.DataFrame({
    "Metric": [
        "Avg Daily Revenue (CZK)",
        "Avg Daily Conversions",
        "Avg Daily Sessions",
        "Avg Conversion Rate (%)",
        "Avg Organic Revenue (CZK)",
        "Avg Organic Conversions",
    ],
    "Campaign ON": [
        avg(on["total_revenue_czk"]),
        avg(on["total_conversions"]),
        avg(on["total_sessions"]),
        avg(on["total_cvr_%"]),
        avg(on["organic_revenue_czk"]),
        avg(on["organic_conversions"]),
    ],
    "Campaign OFF": [
        avg(off["total_revenue_czk"]),
        avg(off["total_conversions"]),
        avg(off["total_sessions"]),
        avg(off["total_cvr_%"]),
        avg(off["organic_revenue_czk"]),
        avg(off["organic_conversions"]),
    ],
})
comparison["Uplift %"] = ((comparison["Campaign ON"] - comparison["Campaign OFF"])
                          / comparison["Campaign OFF"] * 100).round(1)

# ══════════════════════════════════════════════════════════════════
# ANALYSIS 2: Monthly summary
# ══════════════════════════════════════════════════════════════════
monthly = df.groupby("month").agg(
    total_revenue   =("total_revenue_czk","sum"),
    total_spend     =("total_spend_czk","sum"),
    total_conv      =("total_conversions","sum"),
    organic_revenue =("organic_revenue_czk","sum"),
    google_revenue  =("google_revenue_czk","sum"),
    meta_revenue    =("meta_revenue_czk","sum"),
    email_revenue   =("email_revenue_czk","sum"),
    google_spend    =("google_spend_czk","sum"),
    meta_spend      =("meta_spend_czk","sum"),
    sessions        =("total_sessions","sum"),
    days_on         =("campaign_active", lambda x: (x=="YES").sum()),
).reset_index()

monthly["roas"]       = (monthly["total_revenue"] / monthly["total_spend"].replace(0, np.nan)).round(2)
monthly["cpa"]        = (monthly["total_spend"] / monthly["total_conv"].replace(0, np.nan)).round(0)
monthly["mom_rev_%"]  = monthly["total_revenue"].pct_change().mul(100).round(1)

# ══════════════════════════════════════════════════════════════════
# ANALYSIS 3: Channel performance
# ══════════════════════════════════════════════════════════════════
channel_data = pd.DataFrame({
    "Channel":     ["Google Ads", "Meta Ads", "Email", "Organic"],
    "Revenue":     [on["google_revenue_czk"].sum(), on["meta_revenue_czk"].sum(),
                    df["email_revenue_czk"].sum(),  df["organic_revenue_czk"].sum()],
    "Spend":       [on["google_spend_czk"].sum(), on["meta_spend_czk"].sum(),
                    df["email_spend_czk"].sum(),  0],
    "Conversions": [on["google_conversions"].sum(), on["meta_conversions"].sum(),
                    df["email_conversions"].sum(),   df["organic_conversions"].sum()],
    "Clicks":      [on["google_clicks"].sum(), on["meta_clicks"].sum(),
                    df["email_clicks"].sum(),   df["organic_sessions"].sum()],
})
channel_data["ROAS"]     = (channel_data["Revenue"] / channel_data["Spend"].replace(0, np.nan)).round(2)
channel_data["CPA (CZK)"]= (channel_data["Spend"] / channel_data["Conversions"].replace(0, np.nan)).round(0)
channel_data["CVR %"]    = (channel_data["Conversions"] / channel_data["Clicks"].replace(0, np.nan) * 100).round(2)
channel_data["Rev Share%"]=(channel_data["Revenue"] / channel_data["Revenue"].sum() * 100).round(1)
channel_data = channel_data.sort_values("Revenue", ascending=False).reset_index(drop=True)

# ══════════════════════════════════════════════════════════════════
# ANALYSIS 4: Statistical significance (t-test ON vs OFF revenue)
# ══════════════════════════════════════════════════════════════════
t_stat, p_value = stats.ttest_ind(on["total_revenue_czk"], off["total_revenue_czk"])
significant = "YES ✅" if p_value < 0.05 else "NO ❌"

# ══════════════════════════════════════════════════════════════════
# ANALYSIS 5: Best / Worst campaign periods
# ══════════════════════════════════════════════════════════════════
weekly = df.groupby(["year","week"]).agg(
    revenue=("total_revenue_czk","sum"),
    spend  =("total_spend_czk","sum"),
    conv   =("total_conversions","sum"),
    days_on=("campaign_active", lambda x: (x=="YES").sum()),
).reset_index()
weekly["roas"] = (weekly["revenue"] / weekly["spend"].replace(0, np.nan)).round(2)
weekly["label"] = weekly["year"].astype(str) + "-W" + weekly["week"].astype(str).str.zfill(2)

# ══════════════════════════════════════════════════════════════════
# BUILD EXCEL REPORT
# ══════════════════════════════════════════════════════════════════
wb = Workbook()

# ── Colors ────────────────────────────────────────────────────────
C_DARK    = "1A1A2E"
C_PURPLE  = "7B2D8B"
C_ORANGE  = "E8621A"
C_TEAL    = "0E7C7B"
C_GREEN   = "1E7E34"
C_RED     = "C0392B"
C_YELLOW  = "F39C12"
C_LIGHT   = "F4F6F9"
C_ACCENT  = "EDE7F6"
C_WHITE   = "FFFFFF"

GOOGLE_C  = "4285F4"
META_C    = "1877F2"
EMAIL_C   = "E8621A"
ORGANIC_C = "0E7C7B"

def hdr(cell, bg=C_DARK, fg=C_WHITE, sz=11, bold=True):
    cell.font      = Font(name="Arial", bold=bold, color=fg, size=sz)
    cell.fill      = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def subhdr(cell, bg=C_PURPLE, fg=C_WHITE):
    cell.font      = Font(name="Arial", bold=True, color=fg, size=10)
    cell.fill      = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center")

def data(cell, align="right", bold=False, color="000000"):
    cell.font      = Font(name="Arial", size=10, bold=bold, color=color)
    cell.alignment = Alignment(horizontal=align, vertical="center")

def border():
    s = Side(style="thin", color="D0D0D0")
    return Border(left=s, right=s, top=s, bottom=s)

def title_row(ws, row, cols, text, bg=C_DARK, fg=C_WHITE, sz=12):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    c = ws.cell(row=row, column=1, value=text)
    c.font      = Font(name="Arial", bold=True, size=sz, color=fg)
    c.fill      = PatternFill("solid", start_color=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 28

def section_hdr(ws, row, cols, text, bg=C_PURPLE):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    c = ws.cell(row=row, column=1, value=text)
    c.font      = Font(name="Arial", bold=True, size=11, color=C_WHITE)
    c.fill      = PatternFill("solid", start_color=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22

# ══════════════════════════════════════════════════════════════════
# SHEET 1 — EXECUTIVE SUMMARY (ON vs OFF)
# ══════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "📊 Campaign Overview"
ws1.sheet_view.showGridLines = False

title_row(ws1, 1, 9,
    "  📣 MARKETING CAMPAIGN PERFORMANCE REPORT  |  Jan 2023 – Mar 2024",
    bg=C_DARK, sz=13)

# KPI row — 6 cards
total_rev   = df["total_revenue_czk"].sum()
total_spend = df["total_spend_czk"].sum()
total_roas  = total_rev / total_spend if total_spend else 0
total_conv  = df["total_conversions"].sum()
total_cpa   = total_spend / total_conv if total_conv else 0
avg_cvr     = df[df["campaign_active"]=="YES"]["total_cvr_%"].mean()

kpi_l = ["💰 Total Revenue","💸 Total Ad Spend","📈 Overall ROAS",
         "🎯 Total Conversions","💵 Avg CPA","⚡ Avg CVR (ON days)"]
kpi_v = [f"{total_rev:,.0f} CZK", f"{total_spend:,.0f} CZK",
         f"{total_roas:.2f}x", f"{total_conv:,}",
         f"{total_cpa:,.0f} CZK", f"{avg_cvr:.2f}%"]
kpi_bg = [C_TEAL, C_RED, C_GREEN, C_PURPLE, C_ORANGE, C_YELLOW]

for i, (lbl, val, bg) in enumerate(zip(kpi_l, kpi_v, kpi_bg)):
    col = i + 1
    lc = ws1.cell(row=3, column=col, value=lbl)
    lc.font      = Font(name="Arial", bold=True, size=9, color=C_WHITE)
    lc.fill      = PatternFill("solid", start_color=bg)
    lc.alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[3].height = 18
    vc = ws1.cell(row=4, column=col, value=val)
    vc.font      = Font(name="Arial", bold=True, size=12, color="1A1A2E")
    vc.fill      = PatternFill("solid", start_color="FAFAFA")
    vc.alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[4].height = 26

# Stat significance note
ws1.merge_cells("A5:F5")
note = ws1["A5"]
note.value = (f"  📊 Statistical significance (t-test, revenue ON vs OFF): "
              f"p-value = {p_value:.4f}  |  Significant: {significant}  "
              f"  |  Mean ON: {on['total_revenue_czk'].mean():,.0f} CZK  "
              f"  |  Mean OFF: {off['total_revenue_czk'].mean():,.0f} CZK")
note.font      = Font(name="Arial", italic=True, size=9, color="444444")
note.fill      = PatternFill("solid", start_color="F0F4FF")
note.alignment = Alignment(horizontal="left", vertical="center")
ws1.row_dimensions[5].height = 18

# ── ON vs OFF Comparison Table ──
section_hdr(ws1, 7, 5, "  Campaign ON vs OFF — Average Daily Metrics")
comp_hdrs = ["Metric", "Campaign ON (avg/day)", "Campaign OFF (avg/day)",
             "Uplift %", "Interpretation"]
for j, h in enumerate(comp_hdrs, 1):
    c = ws1.cell(row=8, column=j, value=h)
    subhdr(c)

interpretations = [
    "Paid campaigns boost daily revenue significantly",
    "More paid traffic → more conversions",
    "Paid channels multiply total traffic volume",
    "Paid traffic converts slightly better on avg",
    "Campaigns halo effect lifts organic too",
    "Paid campaigns drive incremental organic orders",
]

for i, row in comparison.iterrows():
    er = 9 + i
    bg_row = C_LIGHT if i % 2 == 0 else C_WHITE
    uplift = row["Uplift %"]
    vals = [row["Metric"], row["Campaign ON"], row["Campaign OFF"],
            uplift, interpretations[i]]
    for j, v in enumerate(vals, 1):
        c = ws1.cell(row=er, column=j)
        c.fill   = PatternFill("solid", start_color=bg_row)
        c.border = border()
        c.value  = v
        if j == 1:
            data(c, align="left", bold=True)
        elif j == 4:  # Uplift
            c.number_format = '0.0'
            clr = C_GREEN if uplift > 0 else C_RED
            c.font      = Font(name="Arial", bold=True, size=10, color=clr)
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif j == 5:
            data(c, align="left", color="555555")
        else:
            c.number_format = '#,##0.0'
            data(c)

ws1.row_dimensions[9].height = 18

# Column widths
for col, w in zip("ABCDE", [30, 22, 22, 14, 38]):
    ws1.column_dimensions[get_column_letter(col.encode()[0]-64)].width = w
ws1.column_dimensions["F"].width = 4

# ── Monthly Revenue: ON days highlighted
section_hdr(ws1, 16, 9, "  Monthly Revenue vs Ad Spend  (with campaign ON/OFF indicator)",
            bg=C_TEAL)

mon_hdrs = ["Month","Campaign Days ON","Total Revenue (CZK)","Ad Spend (CZK)",
            "ROAS","Conversions","CPA (CZK)","MoM Rev %","Profit from Ads"]
for j, h in enumerate(mon_hdrs, 1):
    c = ws1.cell(row=17, column=j, value=h)
    subhdr(c, bg=C_TEAL)

for i, row in monthly.iterrows():
    er   = 18 + i
    has  = row["days_on"] > 0
    bg_row = "E8F8F5" if has else "FEF9E7"
    profit_ads = row["total_revenue"] - row["google_spend"] - row["meta_spend"]
    vals = [row["month"], f"{'🟢' if has else '🔴'} {row['days_on']}/31",
            row["total_revenue"], row["total_spend"],
            row["roas"] if pd.notna(row["roas"]) else 0,
            row["total_conv"],
            row["cpa"] if pd.notna(row["cpa"]) else 0,
            row["mom_rev_%"] if pd.notna(row["mom_rev_%"]) else 0,
            round(profit_ads, 0)]
    for j, v in enumerate(vals, 1):
        c = ws1.cell(row=er, column=j)
        c.fill   = PatternFill("solid", start_color=bg_row)
        c.border = border()
        c.value  = v
        if j in (3, 4, 7, 9):
            c.number_format = '#,##0'
            data(c)
        elif j == 5:
            c.number_format = '0.00'
            green = C_GREEN if (v or 0) >= 2.0 else (C_YELLOW if (v or 0) >= 1 else C_RED)
            c.font      = Font(name="Arial", bold=True, size=10, color=green)
            c.alignment = Alignment(horizontal="center")
        elif j == 8:
            c.number_format = '0.0'
            clr = C_GREEN if (v or 0) > 0 else C_RED
            c.font      = Font(name="Arial", size=10, color=clr)
            c.alignment = Alignment(horizontal="center")
        else:
            data(c, align="center" if j==2 else "right")

# Line chart — revenue vs spend
last_mon_row = 18 + len(monthly) - 1
chart_rev = LineChart()
chart_rev.title  = "Monthly Revenue vs Ad Spend"
chart_rev.style  = 10
chart_rev.height = 12
chart_rev.width  = 22

rev_ref   = Reference(ws1, min_col=3, max_col=3, min_row=17, max_row=last_mon_row)
spend_ref = Reference(ws1, min_col=4, max_col=4, min_row=17, max_row=last_mon_row)
cats_ref  = Reference(ws1, min_col=1, min_row=18, max_row=last_mon_row)

chart_rev.add_data(rev_ref, titles_from_data=True)
chart_rev.add_data(spend_ref, titles_from_data=True)
chart_rev.set_categories(cats_ref)
chart_rev.series[0].graphicalProperties.line.solidFill = C_TEAL
chart_rev.series[0].graphicalProperties.line.width     = 25000
chart_rev.series[1].graphicalProperties.line.solidFill = C_RED
chart_rev.series[1].graphicalProperties.line.width     = 18000
ws1.add_chart(chart_rev, "J17")

# ══════════════════════════════════════════════════════════════════
# SHEET 2 — CHANNEL BREAKDOWN
# ══════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("📣 Channel Breakdown")
ws2.sheet_view.showGridLines = False
title_row(ws2, 1, 8, "  CHANNEL PERFORMANCE BREAKDOWN  |  Revenue, ROAS, CPA by Channel")

ch_hdrs = ["Channel","Revenue (CZK)","Rev Share %","Ad Spend (CZK)",
           "Conversions","ROAS","CPA (CZK)","CVR %"]
for j, h in enumerate(ch_hdrs, 1):
    c = ws2.cell(row=3, column=j, value=h)
    subhdr(c, bg=C_ORANGE)

CH_COLORS = {"Google Ads": GOOGLE_C, "Meta Ads": META_C,
             "Email": EMAIL_C, "Organic": ORGANIC_C}

for i, row in channel_data.iterrows():
    er    = 4 + i
    ch    = row["Channel"]
    bg_ch = "F0F7FF" if i % 2 == 0 else C_WHITE
    roas_v= row["ROAS"] if pd.notna(row["ROAS"]) else "—"
    cpa_v = row["CPA (CZK)"] if pd.notna(row["CPA (CZK)"]) else "—"
    cvr_v = row["CVR %"] if pd.notna(row["CVR %"]) else "—"

    vals = [ch, row["Revenue"], row["Rev Share%"],
            row["Spend"] if row["Spend"] > 0 else "—",
            row["Conversions"], roas_v, cpa_v, cvr_v]

    for j, v in enumerate(vals, 1):
        c = ws2.cell(row=er, column=j)
        c.fill   = PatternFill("solid", start_color=bg_ch)
        c.border = border()
        c.value  = v
        if j == 1:
            c.font      = Font(name="Arial", bold=True, size=10,
                               color=CH_COLORS.get(ch, "000000"))
            c.alignment = Alignment(horizontal="left", vertical="center")
        elif j == 2:
            c.number_format = '#,##0'
            data(c)
        elif j in (3, 8):
            c.number_format = '0.0'
            data(c)
        elif j == 4:
            if isinstance(v, (int,float)):
                c.number_format = '#,##0'
            data(c)
        elif j == 6:
            if isinstance(v, (int,float)):
                clr = C_GREEN if v >= 3 else (C_YELLOW if v >= 1.5 else C_RED)
                c.font      = Font(name="Arial", bold=True, size=10, color=clr)
                c.alignment = Alignment(horizontal="center")
                c.number_format = '0.00'
            else:
                data(c, align="center", color="888888")
        else:
            if isinstance(v, (int,float)):
                c.number_format = '#,##0'
            data(c)

# Totals row
tr = 4 + len(channel_data)
total_vals = ["TOTAL", channel_data["Revenue"].sum(), 100.0,
              channel_data["Spend"].sum(), channel_data["Conversions"].sum(),
              round(channel_data["Revenue"].sum()/max(channel_data["Spend"].sum(),1),2),
              "", ""]
for j, v in enumerate(total_vals, 1):
    c = ws2.cell(row=tr, column=j)
    c.fill   = PatternFill("solid", start_color="E8F4FD")
    c.border = border()
    c.value  = v
    c.font   = Font(name="Arial", bold=True, size=10)
    c.alignment = Alignment(horizontal="center" if j==1 else "right", vertical="center")
    if j in (2, 4):
        c.number_format = '#,##0'
    elif j == 3:
        c.number_format = '0.0'

# Color scale on Revenue
ws2.conditional_formatting.add(
    f"B4:B{tr-1}",
    ColorScaleRule(start_type="min", start_color="FFFFFF",
                   end_type="max",   end_color=C_ORANGE)
)

# Channel bar chart
chart2 = BarChart()
chart2.type   = "col"
chart2.title  = "Revenue by Channel"
chart2.style  = 10
chart2.height = 11
chart2.width  = 18
dr2 = Reference(ws2, min_col=2, max_col=2, min_row=3, max_row=3+len(channel_data))
cr2 = Reference(ws2, min_col=1, min_row=4, max_row=3+len(channel_data))
chart2.add_data(dr2, titles_from_data=True)
chart2.set_categories(cr2)
ws2.add_chart(chart2, "J3")

# ROAS bar chart
chart2b = BarChart()
chart2b.type   = "col"
chart2b.title  = "ROAS by Channel"
chart2b.style  = 10
chart2b.height = 11
chart2b.width  = 18
roas_vals = [r if isinstance(r,(int,float)) else 0 for r in channel_data["ROAS"]]
ws2.cell(row=20, column=1, value="Channel")
for i, ch in enumerate(channel_data["Channel"]):
    ws2.cell(row=21+i, column=1, value=ch)
    ws2.cell(row=21+i, column=2, value=roas_vals[i])
ws2.cell(row=20, column=2, value="ROAS")
dr2b = Reference(ws2, min_col=2, max_col=2, min_row=20, max_row=20+len(channel_data))
cr2b = Reference(ws2, min_col=1, min_row=21, max_row=20+len(channel_data))
chart2b.add_data(dr2b, titles_from_data=True)
chart2b.set_categories(cr2b)
ws2.add_chart(chart2b, "J18")

for col, w in [("A",16),("B",18),("C",14),("D",18),("E",15),("F",10),("G",14),("H",10)]:
    ws2.column_dimensions[col].width = w

# ══════════════════════════════════════════════════════════════════
# SHEET 3 — DAILY RAW DATA (filtered, key columns)
# ══════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("📅 Daily Data")
ws3.sheet_view.showGridLines = False
title_row(ws3, 1, 10, "  DAILY MARKETING DATA  |  All 456 days with campaign status")

daily_cols = ["date","weekday","campaign_active","active_channels",
              "total_sessions","total_conversions","total_revenue_czk",
              "total_spend_czk","total_roas","total_cvr_%"]
display_hdrs = ["Date","Weekday","Campaign","Active Channels",
                "Sessions","Conversions","Revenue (CZK)","Spend (CZK)","ROAS","CVR %"]

for j, h in enumerate(display_hdrs, 1):
    c = ws3.cell(row=3, column=j, value=h)
    subhdr(c, bg=C_DARK)

for i, row in df[daily_cols].reset_index(drop=True).iterrows():
    er   = 4 + i
    is_on = row["campaign_active"] == "YES"
    bg_row = "F0FFF4" if is_on else "FFFDE7"
    vals = [str(row["date"])[:10], row["weekday"], row["campaign_active"],
            row["active_channels"], row["total_sessions"], row["total_conversions"],
            row["total_revenue_czk"], row["total_spend_czk"],
            row["total_roas"], row["total_cvr_%"]]
    for j, v in enumerate(vals, 1):
        c = ws3.cell(row=er, column=j)
        c.fill   = PatternFill("solid", start_color=bg_row)
        if j == 3:
            c.value = "🟢 ON" if is_on else "🔴 OFF"
            c.font  = Font(name="Arial", bold=True, size=9,
                           color=C_GREEN if is_on else C_RED)
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif j in (7, 8):
            c.value         = v
            c.number_format = '#,##0'
            data(c)
        elif j in (9, 10):
            c.value         = v
            c.number_format = '0.00'
            data(c)
        else:
            c.value = v
            data(c, align="left" if j in (2,4) else "right")

for col, w in [("A",12),("B",12),("C",12),("D",36),
               ("E",12),("F",14),("G",18),("H",16),("I",10),("J",10)]:
    ws3.column_dimensions[col].width = w

# ══════════════════════════════════════════════════════════════════
# SHEET 4 — GOOGLE vs META deep dive
# ══════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("🔍 Google vs Meta")
ws4.sheet_view.showGridLines = False
title_row(ws4, 1, 8, "  GOOGLE ADS vs META ADS  |  Head-to-Head Comparison")

# Monthly Google vs Meta
gm = on.groupby("month").agg(
    g_spend   =("google_spend_czk","sum"),
    g_revenue =("google_revenue_czk","sum"),
    g_conv    =("google_conversions","sum"),
    g_clicks  =("google_clicks","sum"),
    m_spend   =("meta_spend_czk","sum"),
    m_revenue =("meta_revenue_czk","sum"),
    m_conv    =("meta_conversions","sum"),
    m_clicks  =("meta_clicks","sum"),
).reset_index()
gm["g_roas"] = (gm["g_revenue"] / gm["g_spend"].replace(0,np.nan)).round(2)
gm["m_roas"] = (gm["m_revenue"] / gm["m_spend"].replace(0,np.nan)).round(2)
gm["g_cpa"]  = (gm["g_spend"]   / gm["g_conv"].replace(0,np.nan)).round(0)
gm["m_cpa"]  = (gm["m_spend"]   / gm["m_conv"].replace(0,np.nan)).round(0)

# Two header rows
ws4.merge_cells("B3:E3"); ws4.merge_cells("F3:I3")
g_hdr = ws4["B3"]; g_hdr.value = "🔵 GOOGLE ADS"
m_hdr = ws4["F3"]; m_hdr.value = "🔷 META ADS"
for c in [g_hdr, m_hdr]:
    c.font      = Font(name="Arial", bold=True, size=11, color=C_WHITE)
    c.alignment = Alignment(horizontal="center", vertical="center")
g_hdr.fill = PatternFill("solid", start_color=GOOGLE_C)
m_hdr.fill = PatternFill("solid", start_color=META_C)

sub_h = ["Spend","Revenue","ROAS","CPA"]*2
sub_h = ["Month"] + sub_h[:4] + sub_h[4:]
for j, h in enumerate(sub_h, 1):
    c = ws4.cell(row=4, column=j, value=h)
    bg = GOOGLE_C if 2 <= j <= 5 else (META_C if 6 <= j <= 9 else C_DARK)
    subhdr(c, bg=bg)

for i, row in gm.reset_index(drop=True).iterrows():
    er = 5 + i
    bg = "F8F8FF" if i%2==0 else C_WHITE
    vals = [row["month"], row["g_spend"], row["g_revenue"],
            row["g_roas"] if pd.notna(row["g_roas"]) else 0,
            row["g_cpa"]  if pd.notna(row["g_cpa"])  else 0,
            row["m_spend"], row["m_revenue"],
            row["m_roas"] if pd.notna(row["m_roas"]) else 0,
            row["m_cpa"]  if pd.notna(row["m_cpa"])  else 0]
    for j, v in enumerate(vals, 1):
        c = ws4.cell(row=er, column=j)
        c.fill   = PatternFill("solid", start_color=bg)
        c.border = border()
        c.value  = v
        if j in (2,3,5,6,7,9):
            c.number_format = '#,##0'
            data(c)
        elif j in (4, 8):
            c.number_format = '0.00'
            clr = C_GREEN if v>=3 else (C_YELLOW if v>=1.5 else C_RED)
            if v == 0:
                clr = "AAAAAA"
            c.font      = Font(name="Arial", bold=True, size=10, color=clr)
            c.alignment = Alignment(horizontal="center")
        else:
            data(c, align="center" if j==1 else "right")

# Side-by-side ROAS chart
last_gm_row = 5 + len(gm) - 1
chart4 = BarChart()
chart4.type   = "col"
chart4.title  = "Google vs Meta — Monthly ROAS"
chart4.style  = 10
chart4.height = 13
chart4.width  = 24
gr = Reference(ws4, min_col=4, max_col=4, min_row=4, max_row=last_gm_row)
mr = Reference(ws4, min_col=8, max_col=8, min_row=4, max_row=last_gm_row)
cats4 = Reference(ws4, min_col=1, min_row=5, max_row=last_gm_row)
chart4.add_data(gr, titles_from_data=True)
chart4.add_data(mr, titles_from_data=True)
chart4.set_categories(cats4)
chart4.series[0].title        = SeriesLabel(v="Google ROAS")
chart4.series[0].graphicalProperties.solidFill = GOOGLE_C
chart4.series[1].title        = SeriesLabel(v="Meta ROAS")
chart4.series[1].graphicalProperties.solidFill = META_C
ws4.add_chart(chart4, "K4")

for col, w in [("A",12),("B",14),("C",16),("D",10),("E",14),
               ("F",14),("G",16),("H",10),("I",14)]:
    ws4.column_dimensions[col].width = w

# ══════════════════════════════════════════════════════════════════
# SHEET 5 — EMAIL CAMPAIGN LOG
# ══════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("📧 Email Campaigns")
ws5.sheet_view.showGridLines = False
title_row(ws5, 1, 8, "  EMAIL CAMPAIGN PERFORMANCE  |  Send days only")

email_days = df[df["email_sent"] > 0].copy()
email_days["open_to_click_%"] = (email_days["email_clicks"] / email_days["email_opens"].replace(0,np.nan) * 100).round(1)
email_days["revenue_per_email"] = (email_days["email_revenue_czk"] / email_days["email_sent"]).round(2)

em_hdrs = ["Date","Emails Sent","Opens","Open Rate %","Clicks",
           "Conversions","Revenue (CZK)","Rev per Email (CZK)"]
for j, h in enumerate(em_hdrs, 1):
    c = ws5.cell(row=3, column=j, value=h)
    subhdr(c, bg=EMAIL_C)

for i, row in email_days.reset_index(drop=True).iterrows():
    er = 4 + i
    bg = "FFF8F0" if i%2==0 else C_WHITE
    vals = [str(row["date"])[:10], row["email_sent"], row["email_opens"],
            row["email_open_rate_%"], row["email_clicks"],
            row["email_conversions"], row["email_revenue_czk"],
            row["revenue_per_email"]]
    for j, v in enumerate(vals, 1):
        c = ws5.cell(row=er, column=j)
        c.fill   = PatternFill("solid", start_color=bg)
        c.border = border()
        c.value  = v
        if j in (2,3,5,6):
            c.number_format = '#,##0'
            data(c)
        elif j == 4:
            c.number_format = '0.0'
            clr = C_GREEN if v>=25 else (C_YELLOW if v>=18 else C_RED)
            c.font      = Font(name="Arial", bold=True, size=10, color=clr)
            c.alignment = Alignment(horizontal="center")
        elif j in (7,8):
            c.number_format = '#,##0.00'
            data(c)
        else:
            data(c, align="center" if j==1 else "right")

# Summary stats below
last_em = 4 + len(email_days)
ws5.merge_cells(f"A{last_em+2}:H{last_em+2}")
ws5.cell(row=last_em+2, column=1,
         value=f"  📊 Summary: {len(email_days)} email send days  |  "
               f"Avg open rate: {email_days['email_open_rate_%'].mean():.1f}%  |  "
               f"Total conversions: {email_days['email_conversions'].sum():,}  |  "
               f"Total revenue: {email_days['email_revenue_czk'].sum():,.0f} CZK"
).font = Font(name="Arial", italic=True, size=10, color="444444")

for col, w in [("A",12),("B",14),("C",12),("D",14),("E",10),
               ("F",14),("G",18),("H",20)]:
    ws5.column_dimensions[col].width = w

# ══════════════════════════════════════════════════════════════════
# SAVE
# ══════════════════════════════════════════════════════════════════
out = "marketing_report.xlsx"
wb.save(out)
print(f"\n✅ Report saved → {out}")
print("   Sheets:")
print("   📊 Campaign Overview  — KPIs, ON/OFF comparison, monthly trend")
print("   📣 Channel Breakdown  — Google / Meta / Email / Organic")
print("   📅 Daily Data         — All 456 days with campaign status")
print("   🔍 Google vs Meta     — Head-to-head ROAS & CPA")
print("   📧 Email Campaigns    — All email send days")
print()
print(f"   📈 Revenue uplift (ON vs OFF): {comparison['Uplift %'].iloc[0]:+.1f}%")
print(f"   🎯 Best channel by ROAS: {channel_data.dropna(subset=['ROAS']).loc[channel_data.dropna(subset=['ROAS'])['ROAS'].idxmax(),'Channel']}")
print(f"   📊 p-value (significance): {p_value:.4f} → {'Significant ✅' if p_value<0.05 else 'Not significant ❌'}")

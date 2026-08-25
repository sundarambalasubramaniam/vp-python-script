#!/usr/bin/env python3
"""
Azure Service Retirement Assessment — PPTX Report Generator
Modeled after the Microsoft Customer Health retirement report template.
Takes a JSON data file and produces a professional PowerPoint report.
"""

import json
import sys
import os
import re
import html as html_mod
import urllib.request
import urllib.parse
from datetime import datetime, date
from io import BytesIO
from html.parser import HTMLParser

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.chart import XL_CHART_TYPE

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.patches as mpatches

# ─── Brand Colors ───────────────────────────────────────────────
AZURE_BLUE       = RGBColor(0x00, 0x78, 0xD4)
AZURE_DARK       = RGBColor(0x00, 0x2B, 0x50)
AZURE_LIGHT_BLUE = RGBColor(0x50, 0xE6, 0xFF)
WHITE            = RGBColor(0xFF, 0xFF, 0xFF)
BLACK            = RGBColor(0x00, 0x00, 0x00)
DARK_GRAY        = RGBColor(0x33, 0x33, 0x33)
MID_GRAY         = RGBColor(0x66, 0x66, 0x66)
LIGHT_GRAY       = RGBColor(0xF2, 0xF2, 0xF2)
BORDER_GRAY      = RGBColor(0xDD, 0xDD, 0xDD)

# Urgency colors (matching reference template)
COLOR_OVERDUE  = RGBColor(0x8B, 0x00, 0x00)
COLOR_CRITICAL = RGBColor(0xED, 0x7D, 0x31)
COLOR_UPCOMING = RGBColor(0x44, 0x72, 0xC4)
COLOR_FUTURE   = RGBColor(0x70, 0xAD, 0x47)
COLOR_RETIRED  = RGBColor(0x60, 0x60, 0x60)

URGENCY_COLORS = {
    "Overdue": COLOR_OVERDUE,
    "Critical": COLOR_CRITICAL,
    "Upcoming": COLOR_UPCOMING,
    "Future": COLOR_FUTURE,
    "Retired": COLOR_RETIRED,
}

URGENCY_HEX = {
    "Overdue":  "#8B0000",
    "Critical": "#ED7D31",
    "Upcoming": "#4472C4",
    "Future":   "#70AD47",
    "Retired":  "#606060",
}

SLIDE_WIDTH  = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)


# ─── Helpers ────────────────────────────────────────────────────

def add_full_bg(slide, color):
    """Fill the entire slide background with a solid color."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, left, top, width, height, fill_color, line_color=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def add_textbox(slide, left, top, width, height, text, font_size=12,
                bold=False, color=BLACK, alignment=PP_ALIGN.LEFT,
                font_name="Segoe UI"):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    return txBox


def add_paragraph(text_frame, text, font_size=12, bold=False, color=BLACK,
                  alignment=PP_ALIGN.LEFT, space_before=Pt(0), space_after=Pt(4),
                  font_name="Segoe UI"):
    p = text_frame.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    p.space_before = space_before
    p.space_after = space_after
    return p


def days_until(date_str):
    target = datetime.strptime(date_str, "%Y-%m-%d").date()
    return (target - date.today()).days


def fmt_day_month_year(dt, month_fmt="%B"):
    """Format a date as 'D Month YYYY' without relying on platform-specific strftime flags."""
    return f"{dt.day} {dt.strftime(month_fmt)} {dt.year}"


# ─── Azure Updates URL Lookup ──────────────────────────────────

AZURE_UPDATES_API = "https://www.microsoft.com/releasecommunications/api/v2/azure"
AZURE_UPDATES_PAGE = "https://azure.microsoft.com/en-us/updates?id={slug}"
AZURECHARTS_URL = "https://azurecharts.com/timeboards/deprecations"


# ─── AzureCharts Scraper ─────────────────────────────────────────

class _AzureChartsParser(HTMLParser):
    """Parse AzureCharts deprecations HTML for <td> entries."""

    def __init__(self):
        super().__init__()
        self.entries = []

    def handle_starttag(self, tag, attrs):
        if tag != "td":
            return
        attrs_dict = dict(attrs)
        onclick = attrs_dict.get("onclick", "")
        title = attrs_dict.get("title", "") or attrs_dict.get("data-original-title", "")

        if "azure.microsoft.com" not in onclick or "update" not in onclick.lower():
            return

        url_m = re.search(r"window\.open\('([^']+)'\)", onclick)
        if not url_m:
            return
        url = url_m.group(1)

        # Tooltip HTML: <h6>Service</h6><strong>Target deprecation date: ...</strong>...
        decoded = html_mod.unescape(title)

        svc_m = re.search(r"<h6>(.+?)</h6>", decoded)
        svc = svc_m.group(1).strip() if svc_m else ""

        desc_m = re.search(r'class="tooltip-desc-long">(.+?)</div>', decoded, re.DOTALL)
        desc = re.sub(r"<[^>]+>", "", desc_m.group(1)).strip() if desc_m else ""

        date_m = re.search(r"Target deprecation date:\s*(\d+\s+\w+\s+\d+)", decoded)
        dep_date = date_m.group(1) if date_m else ""

        self.entries.append({
            "service": svc,
            "description": desc,
            "date": dep_date,
            "azure_updates_url": url,
        })


def fetch_azurecharts_index(timeout=15):
    """Scrape the AzureCharts deprecations timeboard.

    Each entry on the page is a <td> with:
      - onclick="window.open('<azure-updates-url>')"  → the Azure Updates link
      - title (or data-original-title)                → HTML tooltip with
            service name, deprecation date, and description

    Uses Python's HTMLParser for robust entity handling.

    Returns a list of dicts:
        {service, description, date, azure_updates_url}
    """
    try:
        req = urllib.request.Request(AZURECHARTS_URL, headers={
            "User-Agent": "Mozilla/5.0 (compatible; AzureSREAgent/1.0)",
            "Accept": "text/html",
        })
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
    except Exception as exc:
        print(f"  [AzureCharts] Fetch failed: {exc}")
        return []

    parser = _AzureChartsParser()
    parser.feed(raw)

    print(f"  [AzureCharts] Loaded {len(parser.entries)} deprecation entries")
    return parser.entries


def _match_azurecharts_entry(entries, service, feature):
    """Find the best AzureCharts entry matching a retirement.

    Returns the Azure Updates URL string, or None if no confident match.
    """
    svc_kws = _extract_keywords(service)
    feat_kws = _extract_keywords(feature)
    feat_only = feat_kws - svc_kws  # most distinctive words

    for entry in entries:
        entry_text = f"{entry['service']} {entry['description']}".lower()

        # Service name must appear
        if not any(kw in entry_text for kw in svc_kws):
            continue

        # Feature-specific keywords must appear
        if feat_only:
            if not any(kw in entry_text for kw in feat_only):
                continue
        elif feat_kws:
            if not any(kw in entry_text for kw in feat_kws):
                continue
        else:
            continue  # no keywords at all — skip

        return entry['azure_updates_url']

    return None


def _sanitize_query(query):
    """Remove characters that cause HTTP 400 from the Azure Updates API."""
    # Strip parentheses, brackets, and other problematic chars
    for ch in "()[]{}\"'<>":
        query = query.replace(ch, " ")
    # Collapse whitespace
    return " ".join(query.split())


def _search_azure_updates(query, timeout=10):
    """Query the Azure Updates API and return matching results.

    Returns a list of dicts with 'title' and 'id' keys, or [] on failure.
    """
    clean_query = _sanitize_query(query)
    params = urllib.parse.urlencode({
        "$count": "true",
        "top": "10",
        "skip": "0",
        "search": clean_query,
    })
    url = f"{AZURE_UPDATES_API}?{params}"
    req = urllib.request.Request(url, headers={
        "Accept": "application/json",
        "User-Agent": "AzureSREAgent/1.0",
    })
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read())
            return [
                {"title": item.get("title", ""), "id": item.get("id", "")}
                for item in data.get("value", [])
            ]
    except Exception:
        return []


# Words too generic to be useful for matching
_STOP_WORDS = frozenset({
    "the", "and", "for", "from", "are", "being", "will",
    "azure", "retired", "retirement", "notice",
})


def _extract_keywords(text):
    """Extract significant keywords (>= 3 chars, not stop words) from text."""
    keywords = set()
    for word in text.lower().split():
        cleaned = word.strip("().,;:-/")
        if len(cleaned) >= 3 and cleaned not in _STOP_WORDS:
            keywords.add(cleaned)
    return keywords


def _title_matches_retirement(api_title, service, feature):
    """Check whether an Azure Updates API result title is relevant.

    Matches if the title mentions 'retire' AND enough significant keywords
    from *both* the service AND the feature appear in the title.

    Rules:
      - At least 1 keyword unique to the service must match
      - At least 1 keyword unique to the feature must match
        (or if all feature keywords overlap with service, at least 1 must match)
      - Total unique keyword matches must be >= 50% of all keywords (min 3)
    """
    title_lower = api_title.lower()
    if "retire" not in title_lower:
        return False

    svc_kws = _extract_keywords(service)
    feat_kws = _extract_keywords(feature)
    all_kws = svc_kws | feat_kws

    if not all_kws:
        return False

    # Count hits against the union set (no double-counting)
    total_hits = sum(1 for kw in all_kws if kw in title_lower)

    # Feature-only keywords are the most distinctive — require at least 1 hit
    feat_only = feat_kws - svc_kws
    if feat_only:
        feat_only_hits = sum(1 for kw in feat_only if kw in title_lower)
        if feat_only_hits == 0:
            return False
    else:
        # All feature keywords overlap with service; just require a feature hit
        if not any(kw in title_lower for kw in feat_kws):
            return False

    # Also require at least 1 service keyword hit
    if not any(kw in title_lower for kw in svc_kws):
        return False

    # Require at least 50% overall keyword coverage, minimum 3 hits
    threshold = max(3, len(all_kws) // 2)
    return total_hits >= threshold


def resolve_learn_more_url(retirement, azurecharts_index=None):
    """Resolve the best reference URL for a retirement entry.

    Priority:
      1. AzureCharts (azurecharts.com/timeboards/deprecations)
         — pre-scraped index maps each deprecation to its Azure Updates URL
      2. Azure Updates API (microsoft.com/releasecommunications/api)
         — direct search if AzureCharts didn't match
      3. Existing learn_more URL from the JSON data (Microsoft Learn fallback)

    Returns the resolved URL string.
    """
    service = retirement.get("service", "")
    feature = retirement.get("feature", "")
    fallback = retirement.get("learn_more", "N/A")

    # ── Priority 1: AzureCharts index ──
    if azurecharts_index:
        ac_url = _match_azurecharts_entry(azurecharts_index, service, feature)
        if ac_url:
            print(f"  [AzureCharts]   {service} -> {ac_url}")
            return ac_url

    # ── Priority 2: Azure Updates API search ──
    queries = [
        f"{service} {feature} retired",
        f"{feature} retired",
        f"{service} retired",
    ]
    for query in queries:
        results = _search_azure_updates(query)
        for result in results:
            if _title_matches_retirement(result["title"], service, feature):
                slug = result["id"]
                if slug:
                    resolved = AZURE_UPDATES_PAGE.format(slug=slug)
                    print(f"  [Azure Updates] {service} -> {resolved}")
                    return resolved

    # ── Priority 3: fallback to learn_more from JSON ──
    print(f"  [Fallback]      {service} -> {fallback}")
    return fallback


# ─── Slide Builders ─────────────────────────────────────────────

def build_title_slide(prs, meta, summary, retirements):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    add_full_bg(slide, AZURE_DARK)

    # Right-side stats panel (slightly lighter blue)
    panel_x = Inches(10.0)
    panel_w = Inches(3.333)
    add_rect(slide, panel_x, Inches(0), panel_w, SLIDE_HEIGHT,
             RGBColor(0x00, 0x35, 0x62))

    # Cyan accent bar at very top
    add_rect(slide, Inches(0), Inches(0), SLIDE_WIDTH, Inches(0.07), AZURE_LIGHT_BLUE)

    # ── Microsoft logo (4 colored squares) ──
    logo_x = Inches(0.6)
    logo_y = Inches(0.45)
    sq = Inches(0.22)
    gap = Inches(0.04)
    # Red (top-left), Green (top-right), Blue (bottom-left), Yellow (bottom-right)
    add_rect(slide, logo_x, logo_y, sq, sq, RGBColor(0xF2, 0x51, 0x22))               # red
    add_rect(slide, logo_x + sq + gap, logo_y, sq, sq, RGBColor(0x7F, 0xBA, 0x00))     # green
    add_rect(slide, logo_x, logo_y + sq + gap, sq, sq, RGBColor(0x00, 0xA4, 0xEF))     # blue
    add_rect(slide, logo_x + sq + gap, logo_y + sq + gap, sq, sq, RGBColor(0xFF, 0xB9, 0x00))  # yellow
    add_textbox(slide, logo_x + 2 * sq + Inches(0.15), logo_y + Inches(0.02),
                Inches(2), Inches(0.5),
                "Microsoft", font_size=18, bold=False, color=WHITE)

    # ── Short cyan accent line above title ──
    add_rect(slide, Inches(0.6), Inches(2.4), Inches(1.2), Inches(0.06), AZURE_LIGHT_BLUE)

    # ── Title ──
    add_textbox(slide, Inches(0.6), Inches(2.7), Inches(8.5), Inches(1.2),
                "Azure Service Retirements", font_size=42, bold=True, color=WHITE)

    add_textbox(slide, Inches(0.6), Inches(3.8), Inches(8), Inches(0.7),
                "Report", font_size=30, bold=False, color=AZURE_LIGHT_BLUE)

    # ── Customer & date ──
    add_textbox(slide, Inches(0.6), Inches(4.8), Inches(8), Inches(0.45),
                f"Prepared for {meta['customer_name']}", font_size=15, color=WHITE)

    # Format date nicely
    try:
        dt = datetime.strptime(meta['assessment_date'], '%Y-%m-%d')
        nice_date = fmt_day_month_year(dt, '%B')
    except Exception:
        nice_date = meta['assessment_date']
    add_textbox(slide, Inches(0.6), Inches(5.25), Inches(8), Inches(0.4),
                nice_date, font_size=13, color=RGBColor(0xAA, 0xAA, 0xAA))

    # ── Right panel: stacked stats ──
    stat_cx = panel_x + panel_w / 2  # center x of panel
    stat_w = Inches(2.8)

    # Calculate stats
    total_ret = summary['total_retirements']
    overdue = summary.get('overdue_count', 0)
    critical = summary.get('critical_count', 0)
    total_res = summary['total_affected_resources']

    stats = [
        (str(total_ret), "Service Retirements", AZURE_LIGHT_BLUE),
        (str(overdue), "Overdue", COLOR_OVERDUE),
        (str(critical), "Critical (< 3 months)", COLOR_CRITICAL),
        (str(total_res), "Resources Impacted", COLOR_CRITICAL),
    ]

    stat_start_y = Inches(0.9)
    stat_spacing = Inches(1.6)

    for i, (value, label, color) in enumerate(stats):
        y = stat_start_y + i * stat_spacing
        add_textbox(slide, stat_cx - stat_w / 2, y, stat_w, Inches(0.7),
                    value, font_size=40, bold=True, color=color,
                    alignment=PP_ALIGN.CENTER)
        add_textbox(slide, stat_cx - stat_w / 2, y + Inches(0.65), stat_w, Inches(0.35),
                    label, font_size=12, color=WHITE,
                    alignment=PP_ALIGN.CENTER)

    # ── Footer ──
    add_textbox(slide, Inches(0.6), Inches(7.0), Inches(8), Inches(0.3),
                "Customer Health  \u2022  Azure Service Retirements Report",
                font_size=9, color=RGBColor(0x55, 0x77, 0x99))


def build_scope_slide(prs, meta, summary):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_full_bg(slide, WHITE)

    # Header bar
    add_rect(slide, Inches(0), Inches(0), SLIDE_WIDTH, Inches(1.1), AZURE_DARK)
    add_textbox(slide, Inches(0.8), Inches(0.25), Inches(10), Inches(0.6),
                "Scope & Disclaimer", font_size=28, bold=True, color=WHITE)

    # Scope box
    scope_shape = add_rect(slide, Inches(0.8), Inches(1.6), Inches(5.5), Inches(2.5),
                           LIGHT_GRAY, BORDER_GRAY)
    add_textbox(slide, Inches(1.0), Inches(1.7), Inches(5.1), Inches(0.4),
                "Assessment Scope", font_size=16, bold=True, color=AZURE_DARK)

    scope_items = [
        f"Tenant: {meta['tenant_id']}",
        f"Subscription: {meta['customer_name']}",
        f"Total Retirements Found: {summary['total_retirements']}",
        f"Total Affected Resources: {summary['total_affected_resources']}",
        f"Assessment Date: {meta['assessment_date']}",
    ]
    y = 2.2
    for item in scope_items:
        add_textbox(slide, Inches(1.2), Inches(y), Inches(5), Inches(0.3),
                    f"  {item}", font_size=11, color=DARK_GRAY)
        y += 0.35

    # Disclaimer box
    disc_shape = add_rect(slide, Inches(7.0), Inches(1.6), Inches(5.5), Inches(2.5),
                          RGBColor(0xFF, 0xF8, 0xE1), RGBColor(0xFF, 0xC1, 0x07))
    add_textbox(slide, Inches(7.2), Inches(1.7), Inches(5.1), Inches(0.4),
                "Disclaimer", font_size=16, bold=True, color=RGBColor(0x85, 0x6A, 0x04))

    disc_text = (
        "This report is generated based on Azure Resource Graph and Azure Advisor "
        "data available at the time of assessment. Retirement dates are sourced from "
        "official Microsoft announcements and may change. Always verify dates and "
        "migration guidance against the latest Microsoft documentation before taking action."
    )
    add_textbox(slide, Inches(7.2), Inches(2.3), Inches(5.1), Inches(1.8),
                disc_text, font_size=10, color=RGBColor(0x85, 0x6A, 0x04))

    # Data sources
    add_textbox(slide, Inches(0.8), Inches(4.6), Inches(11), Inches(0.4),
                "Data Sources", font_size=16, bold=True, color=AZURE_DARK)

    sources = [
        "Azure Resource Graph — full resource inventory enumeration",
        "Azure Advisor — retirement and deprecation recommendations (HighAvailability category)",
        "Microsoft Service Retirement Announcements — official retirement dates",
    ]
    y = 5.1
    for src in sources:
        add_textbox(slide, Inches(1.0), Inches(y), Inches(11), Inches(0.3),
                    f"  {src}", font_size=11, color=MID_GRAY)
        y += 0.35


def _count_by_urgency(retirements):
    """Count retirements and resources per urgency bucket."""
    buckets = {"Overdue": {"ret": 0, "res": 0}, "Critical": {"ret": 0, "res": 0},
               "Upcoming": {"ret": 0, "res": 0}, "Future": {"ret": 0, "res": 0}}
    for r in retirements:
        u = r.get('urgency', 'Future')
        if u not in buckets:
            u = 'Future'
        buckets[u]["ret"] += 1
        buckets[u]["res"] += len(r['affected_resources'])
    return buckets


def build_executive_summary_slide(prs, summary, retirements):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_full_bg(slide, WHITE)

    buckets = _count_by_urgency(retirements)
    overdue_ret = buckets["Overdue"]["ret"]
    overdue_res = buckets["Overdue"]["res"]
    critical_ret = buckets["Critical"]["ret"]
    critical_res = buckets["Critical"]["res"]
    upcoming_ret = buckets["Upcoming"]["ret"] + buckets["Future"]["ret"]
    upcoming_res = buckets["Upcoming"]["res"] + buckets["Future"]["res"]
    action_ret = overdue_ret + critical_ret
    action_res = overdue_res + critical_res

    # ── Title ──
    add_textbox(slide, Inches(0.5), Inches(0.3), Inches(10), Inches(0.6),
                "Executive Summary", font_size=32, bold=True, color=AZURE_DARK)

    # ── Headline ──
    if action_ret > 0:
        headline = f"{action_ret} service retirement(s) require immediate action — {action_res} resources affected."
        hl_color = COLOR_OVERDUE
    else:
        headline = f"{summary['total_retirements']} upcoming retirements found — plan your migrations."
        hl_color = COLOR_UPCOMING
    add_textbox(slide, Inches(0.5), Inches(0.95), Inches(12), Inches(0.4),
                headline, font_size=14, bold=True, color=hl_color)

    # Subtitle
    add_textbox(slide, Inches(0.5), Inches(1.35), Inches(12), Inches(0.35),
                "Azure periodically retires services and features. Resources running on retired services lose support, "
                "security updates, and may stop functioning without notice.",
                font_size=10, color=MID_GRAY)

    # ── Two large summary cards ──
    card_y = Inches(1.9)
    card_h = Inches(1.35)
    half_w = Inches(5.9)
    card_gap = Inches(0.4)

    # Left card: Action Required (red)
    light_red = RGBColor(0xFD, 0xED, 0xED)
    add_rect(slide, Inches(0.5), card_y, half_w, card_h, light_red, COLOR_OVERDUE)
    add_rect(slide, Inches(0.5), card_y, half_w, Inches(0.06), COLOR_OVERDUE)
    add_textbox(slide, Inches(0.5), card_y + Inches(0.12), half_w, Inches(0.6),
                str(action_ret), font_size=36, bold=True, color=COLOR_OVERDUE,
                alignment=PP_ALIGN.CENTER)
    add_textbox(slide, Inches(0.5), card_y + Inches(0.65), half_w, Inches(0.3),
                "Action Required", font_size=13, bold=True, color=DARK_GRAY,
                alignment=PP_ALIGN.CENTER)
    add_textbox(slide, Inches(0.5), card_y + Inches(0.95), half_w, Inches(0.3),
                f"{action_res} resources on critical/overdue services — action required now.",
                font_size=10, color=MID_GRAY, alignment=PP_ALIGN.CENTER)

    # Right card: Upcoming (blue)
    light_blue = RGBColor(0xE8, 0xEF, 0xF7)
    right_x = Inches(0.5) + half_w + card_gap
    add_rect(slide, right_x, card_y, half_w, card_h, light_blue, COLOR_UPCOMING)
    add_rect(slide, right_x, card_y, half_w, Inches(0.06), COLOR_UPCOMING)
    add_textbox(slide, right_x, card_y + Inches(0.12), half_w, Inches(0.6),
                str(upcoming_ret), font_size=36, bold=True, color=COLOR_UPCOMING,
                alignment=PP_ALIGN.CENTER)
    add_textbox(slide, right_x, card_y + Inches(0.65), half_w, Inches(0.3),
                "Upcoming", font_size=13, bold=True, color=DARK_GRAY,
                alignment=PP_ALIGN.CENTER)
    add_textbox(slide, right_x, card_y + Inches(0.95), half_w, Inches(0.3),
                f"{upcoming_res} resources across {upcoming_ret} retirements — plan ahead.",
                font_size=10, color=MID_GRAY, alignment=PP_ALIGN.CENTER)

    # ── Retirement Timeline: 4 cards in a row ──
    add_textbox(slide, Inches(0.5), Inches(3.5), Inches(6), Inches(0.4),
                "Retirement Timeline", font_size=18, bold=True, color=AZURE_DARK)

    tl_y = Inches(3.95)
    tl_h = Inches(1.45)
    tl_w = Inches(2.9)
    tl_gap = Inches(0.2)

    timeline_cards = [
        ("Overdue", buckets["Overdue"]["ret"], buckets["Overdue"]["res"],
         "Already past retirement date.", COLOR_OVERDUE,
         RGBColor(0xFD, 0xED, 0xED)),
        ("Critical (< 3 mo)", buckets["Critical"]["ret"], buckets["Critical"]["res"],
         "Retiring within 3 months.", COLOR_CRITICAL,
         RGBColor(0xFE, 0xF3, 0xEB)),
        ("Upcoming (3-12 mo)", buckets["Upcoming"]["ret"], buckets["Upcoming"]["res"],
         "Retiring in 3-12 months.", COLOR_UPCOMING,
         RGBColor(0xE8, 0xEF, 0xF7)),
        ("Future (> 12 mo)", buckets["Future"]["ret"], buckets["Future"]["res"],
         "Retiring beyond 12 months.", COLOR_FUTURE,
         RGBColor(0xEE, 0xF6, 0xEA)),
    ]

    for i, (label, ret_count, res_count, desc, border_color, bg_color) in enumerate(timeline_cards):
        x = Inches(0.5) + i * (tl_w + tl_gap)
        add_rect(slide, x, tl_y, tl_w, tl_h, bg_color, border_color)
        # Number
        add_textbox(slide, x, tl_y + Inches(0.08), tl_w, Inches(0.5),
                    str(ret_count), font_size=30, bold=True, color=border_color,
                    alignment=PP_ALIGN.CENTER)
        # Label
        add_textbox(slide, x, tl_y + Inches(0.55), tl_w, Inches(0.25),
                    label, font_size=11, bold=True, color=DARK_GRAY,
                    alignment=PP_ALIGN.CENTER)
        # Resource count + description
        add_textbox(slide, x, tl_y + Inches(0.85), tl_w, Inches(0.22),
                    f"{res_count} resources.", font_size=9, color=MID_GRAY,
                    alignment=PP_ALIGN.CENTER)
        add_textbox(slide, x, tl_y + Inches(1.05), tl_w, Inches(0.22),
                    desc, font_size=9, color=MID_GRAY,
                    alignment=PP_ALIGN.CENTER)

    # ── Recommendations box ──
    rec_y = Inches(5.65)
    rec_h = Inches(1.55)
    rec_bg = RGBColor(0xE8, 0xF0, 0xFA)
    add_rect(slide, Inches(0.5), rec_y, Inches(12.3), rec_h, rec_bg)
    # Left accent bar
    add_rect(slide, Inches(0.5), rec_y, Inches(0.06), rec_h, COLOR_UPCOMING)

    add_textbox(slide, Inches(0.8), rec_y + Inches(0.08), Inches(5), Inches(0.3),
                "Recommendations", font_size=13, bold=True, color=AZURE_DARK)

    recs = []
    if action_ret > 0:
        recs.append(f"Address {action_ret} critical/overdue retirement(s) immediately — these services may lose support")
    if critical_ret > 0:
        recs.append(f"Plan migrations for {critical_ret} critical retirement(s) due within 3 months")
    if upcoming_ret > 0:
        recs.append(f"Schedule {upcoming_ret} upcoming retirement(s) into your migration roadmap")
    recs.append("Review Azure Advisor recommendations regularly for new retirement notices")
    recs.append("Engage Microsoft Unified Support or Designated Engineering for complex migrations")

    rec_text_y = rec_y + Inches(0.38)
    for rec in recs[:5]:
        add_textbox(slide, Inches(0.9), rec_text_y, Inches(11.5), Inches(0.22),
                    f"\u2022  {rec}", font_size=9, color=DARK_GRAY)
        rec_text_y += Inches(0.22)

    # ── Footer ──
    add_textbox(slide, Inches(8), Inches(7.15), Inches(5), Inches(0.25),
                f"{summary.get('customer_name', '')}  \u2022  Executive Summary",
                font_size=8, color=RGBColor(0xAA, 0xAA, 0xAA), alignment=PP_ALIGN.RIGHT)


def build_attention_cards_slide(prs, retirements):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_full_bg(slide, WHITE)

    # Header
    add_rect(slide, Inches(0), Inches(0), SLIDE_WIDTH, Inches(1.1), AZURE_DARK)
    add_textbox(slide, Inches(0.8), Inches(0.25), Inches(10), Inches(0.6),
                "Services Requiring Attention", font_size=28, bold=True, color=WHITE)

    # Sort by urgency: Critical > Upcoming > Future
    urgency_order = {"Overdue": 0, "Critical": 1, "Upcoming": 2, "Future": 3}
    sorted_ret = sorted(retirements, key=lambda r: urgency_order.get(r['urgency'], 9))

    card_w = Inches(3.8)
    card_h = Inches(2.8)
    cols = 3
    start_x = Inches(0.8)
    start_y = Inches(1.5)
    gap_x = Inches(0.3)
    gap_y = Inches(0.3)

    for idx, ret in enumerate(sorted_ret):
        col = idx % cols
        row = idx // cols
        x = start_x + col * (card_w + gap_x)
        y = start_y + row * (card_h + gap_y)

        urg_color = URGENCY_COLORS.get(ret['urgency'], MID_GRAY)

        # Card background
        add_rect(slide, x, y, card_w, card_h, LIGHT_GRAY, BORDER_GRAY)
        # Top accent
        add_rect(slide, x, y, card_w, Inches(0.06), urg_color)

        # Service name
        add_textbox(slide, x + Inches(0.15), y + Inches(0.15), card_w - Inches(0.3), Inches(0.35),
                    ret['service'], font_size=14, bold=True, color=AZURE_DARK)

        # Feature
        add_textbox(slide, x + Inches(0.15), y + Inches(0.5), card_w - Inches(0.3), Inches(0.3),
                    ret['feature'], font_size=11, color=MID_GRAY)

        # Urgency badge
        badge_w = Inches(1.2)
        badge = add_rect(slide, x + Inches(0.15), y + Inches(0.9), badge_w, Inches(0.3), urg_color)
        add_textbox(slide, x + Inches(0.15), y + Inches(0.9), badge_w, Inches(0.3),
                    ret['urgency'], font_size=10, bold=True, color=WHITE,
                    alignment=PP_ALIGN.CENTER)

        # Date
        add_textbox(slide, x + Inches(1.5), y + Inches(0.9), Inches(2), Inches(0.3),
                    f"Retirement: {ret['retirement_date']}", font_size=10, color=DARK_GRAY)

        # Affected count
        count = len(ret['affected_resources'])
        add_textbox(slide, x + Inches(0.15), y + Inches(1.4), card_w - Inches(0.3), Inches(0.3),
                    f"{count} resource(s) affected", font_size=12, bold=True, color=COLOR_CRITICAL if count > 5 else DARK_GRAY)

        # Migration target
        add_textbox(slide, x + Inches(0.15), y + Inches(1.8), card_w - Inches(0.3), Inches(0.3),
                    f"Migrate to: {ret['migration_target']}", font_size=10, color=MID_GRAY)

        # Days remaining
        days = ret.get('days_remaining', days_until(ret['retirement_date']))
        days_text = f"{days} days remaining" if days > 0 else "PAST DUE"
        days_color = COLOR_CRITICAL if days < 90 else (COLOR_UPCOMING if days < 365 else COLOR_FUTURE)
        add_textbox(slide, x + Inches(0.15), y + Inches(2.2), card_w - Inches(0.3), Inches(0.3),
                    days_text, font_size=14, bold=True, color=days_color)


def build_timeline_slide(prs, retirements):
    """Generate a bubble-on-line timeline chart matching the reference template."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_full_bg(slide, WHITE)

    # Thin accent bar at very top (like the reference)
    add_rect(slide, Inches(0), Inches(0), SLIDE_WIDTH, Inches(0.06), AZURE_BLUE)

    # Title & subtitle
    add_textbox(slide, Inches(0.6), Inches(0.3), Inches(10), Inches(0.7),
                "Retirements Timeline", font_size=32, bold=True, color=BLACK)
    add_textbox(slide, Inches(0.6), Inches(0.95), Inches(10), Inches(0.4),
                "Visual overview of all retirement dates \u2014 sorted chronologically",
                font_size=14, color=MID_GRAY)

    # --- Build the bubble timeline with matplotlib ---
    fig, ax = plt.subplots(figsize=(14, 5.2))

    today = date.today()

    # Prepare data sorted by date
    items = []
    for ret in retirements:
        ret_date = datetime.strptime(ret['retirement_date'], "%Y-%m-%d").date()
        days = (ret_date - today).days
        if days < 0:
            urg = "Overdue"
        elif days < 90:
            urg = "Critical"
        elif days < 365:
            urg = "Upcoming"
        else:
            urg = "Future"
        items.append({
            'date': ret_date,
            'date_str': fmt_day_month_year(ret_date, '%b'),
            'service': ret['service'].replace('Azure ', ''),
            'feature': ret['feature'],
            'urgency': urg,
            'count': len(ret['affected_resources']),
        })

    items.sort(key=lambda x: x['date'])

    # Color maps
    urg_colors_mpl = {
        "Overdue":  "#8B0000",
        "Critical": "#ED7D31",
        "Upcoming": "#4472C4",
        "Future":   "#70AD47",
    }
    urg_text_colors = {
        "Overdue":  "#8B0000",
        "Critical": "#ED7D31",
        "Upcoming": "#4472C4",
        "Future":   "#70AD47",
    }

    # Timeline range: pad 60 days on each side
    if items:
        min_date = min(today, items[0]['date']) - __import__('datetime').timedelta(days=60)
        max_date = items[-1]['date'] + __import__('datetime').timedelta(days=60)
    else:
        min_date = today - __import__('datetime').timedelta(days=60)
        max_date = today + __import__('datetime').timedelta(days=365)

    ax.set_xlim(mdates.date2num(min_date), mdates.date2num(max_date))
    ax.set_ylim(-4.5, 4.5)

    # Draw the horizontal timeline line
    line_y = 0
    ax.plot([mdates.date2num(min_date), mdates.date2num(max_date)],
            [line_y, line_y], color='#CCCCCC', linewidth=3, solid_capstyle='round', zorder=1)

    # "Today" marker
    today_x = mdates.date2num(today)
    ax.plot([today_x, today_x], [-0.8, 0.8], color='#002B50', linewidth=3, zorder=5)
    ax.text(today_x, 1.0, 'Today', ha='center', va='bottom', fontsize=11,
            fontweight='bold', color='#002B50')

    # Stagger positions: alternate labels above and below the line
    # Use multiple tiers to avoid overlap: above tiers at y=1.5, 2.5, 3.5 and below at -1.5, -2.5, -3.5
    stagger_positions = [1.8, -1.8, 2.8, -2.8, 3.8, -3.8]

    for idx, item in enumerate(items):
        x = mdates.date2num(item['date'])
        clr = urg_colors_mpl.get(item['urgency'], '#666666')
        txt_clr = urg_text_colors.get(item['urgency'], '#333333')

        # Draw the bubble on the timeline
        bubble_size = 320 if item['count'] > 1 else 250
        ax.scatter(x, line_y, s=bubble_size, color=clr, zorder=10,
                   edgecolors='white', linewidths=2)

        # Number inside bubble if count > 1
        if item['count'] > 1:
            ax.text(x, line_y, str(item['count']), ha='center', va='center',
                    fontsize=10, fontweight='bold', color='white', zorder=11)

        # Stagger the label position
        label_y = stagger_positions[idx % len(stagger_positions)]
        direction = 1 if label_y > 0 else -1

        # Connector line from bubble to label
        connector_start = line_y + direction * 0.35
        connector_end = label_y - direction * 0.3
        ax.plot([x, x], [connector_start, connector_end],
                color='#CCCCCC', linewidth=1, linestyle='-', zorder=2)

        # Date label (bold, colored)
        date_y = label_y
        ax.text(x, date_y, item['date_str'], ha='center', va='center',
                fontsize=10, fontweight='bold', color=txt_clr)

        # Service name below/above the date
        svc_y = label_y - direction * 0.45
        svc_label = item['service']
        ax.text(x, svc_y, svc_label, ha='center', va='center',
                fontsize=9, color='#555555')

    # Remove all axes
    ax.axis('off')

    # Legend at bottom
    legend_y_pos = -4.2
    legend_items_mpl = [
        ("Overdue", "#8B0000"),
        ("Critical (< 3 mo)", "#ED7D31"),
        ("Upcoming (3-12 mo)", "#4472C4"),
        ("Future (> 12 mo)", "#70AD47"),
    ]
    total_legend_width = len(legend_items_mpl) * 0.2
    x_start = mdates.date2num(min_date) + (mdates.date2num(max_date) - mdates.date2num(min_date)) * 0.15

    for i, (leg_label, leg_color) in enumerate(legend_items_mpl):
        lx = x_start + i * (mdates.date2num(max_date) - mdates.date2num(min_date)) * 0.18
        ax.scatter(lx, legend_y_pos, s=120, color=leg_color, zorder=10,
                   edgecolors='white', linewidths=1.5)
        ax.text(lx + (mdates.date2num(max_date) - mdates.date2num(min_date)) * 0.015,
                legend_y_pos, leg_label, ha='left', va='center',
                fontsize=10, color='#555555')

    plt.tight_layout()

    # Save to buffer and add to slide
    buf = BytesIO()
    fig.savefig(buf, format='png', dpi=200, bbox_inches='tight',
                facecolor='white', edgecolor='none')
    plt.close(fig)
    buf.seek(0)

    slide.shapes.add_picture(buf, Inches(0.3), Inches(1.4), Inches(12.7), Inches(5.8))


def build_overview_table_slide(prs, retirements):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_full_bg(slide, WHITE)

    add_rect(slide, Inches(0), Inches(0), SLIDE_WIDTH, Inches(1.1), AZURE_DARK)
    add_textbox(slide, Inches(0.8), Inches(0.25), Inches(10), Inches(0.6),
                "Retirement Overview", font_size=28, bold=True, color=WHITE)

    # Table
    rows = 1 + len(retirements)
    cols = 6
    tbl_shape = slide.shapes.add_table(rows, cols, Inches(0.5), Inches(1.5),
                                       Inches(12.3), Inches(0.5 + len(retirements) * 0.6))
    table = tbl_shape.table

    # Column widths
    col_widths = [Inches(2.0), Inches(2.5), Inches(1.5), Inches(1.2), Inches(1.5), Inches(3.6)]
    for i, w in enumerate(col_widths):
        table.columns[i].width = w

    # Header row
    headers = ["Service", "Feature", "Retirement Date", "Urgency", "Affected", "Migration Target"]
    for i, hdr in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = hdr
        cell.fill.solid()
        cell.fill.fore_color.rgb = AZURE_DARK
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(11)
            p.font.bold = True
            p.font.color.rgb = WHITE
            p.font.name = "Segoe UI"

    # Data rows
    for row_idx, ret in enumerate(retirements):
        row = row_idx + 1
        values = [
            ret['service'],
            ret['feature'],
            ret['retirement_date'],
            ret['urgency'],
            str(len(ret['affected_resources'])),
            ret['migration_target'],
        ]
        for col_idx, val in enumerate(values):
            cell = table.cell(row, col_idx)
            cell.text = val
            bg = LIGHT_GRAY if row % 2 == 0 else WHITE
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(10)
                p.font.color.rgb = DARK_GRAY
                p.font.name = "Segoe UI"
                if col_idx == 3:  # urgency column
                    p.font.color.rgb = URGENCY_COLORS.get(val, DARK_GRAY)
                    p.font.bold = True


def build_section_divider(prs, title, subtitle=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_full_bg(slide, AZURE_BLUE)

    add_textbox(slide, Inches(0.8), Inches(2.5), Inches(11), Inches(1),
                title, font_size=36, bold=True, color=WHITE,
                alignment=PP_ALIGN.LEFT)

    if subtitle:
        add_textbox(slide, Inches(0.8), Inches(3.6), Inches(11), Inches(0.6),
                    subtitle, font_size=18, color=RGBColor(0xCC, 0xE5, 0xFF),
                    alignment=PP_ALIGN.LEFT)

    # Accent line
    add_rect(slide, Inches(0.8), Inches(4.4), Inches(3), Inches(0.04), WHITE)


def _add_rounded_pill(slide, left, top, width, height, fill_color, text,
                      font_size=11, font_color=WHITE):
    """Add a rounded-rectangle pill badge with centered text."""
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    # Set corner radius via adjustment
    if shape.adjustments:
        shape.adjustments[0] = 0.35
    tf = shape.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = True
    p.font.color.rgb = font_color
    p.font.name = "Segoe UI"
    p.alignment = PP_ALIGN.CENTER
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    return shape


def build_detail_slide(prs, ret):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_full_bg(slide, WHITE)

    urg_color = URGENCY_COLORS.get(ret['urgency'], MID_GRAY)
    days = ret.get('days_remaining', days_until(ret['retirement_date']))
    count = len(ret['affected_resources'])
    resources = ret['affected_resources']

    # ── Header bar ──
    add_rect(slide, Inches(0), Inches(0), SLIDE_WIDTH, Inches(0.9), AZURE_DARK)

    # Service name (large)
    add_textbox(slide, Inches(0.8), Inches(0.08), Inches(8), Inches(0.5),
                ret['service'], font_size=26, bold=True, color=WHITE)

    # Feature subtitle
    add_textbox(slide, Inches(0.8), Inches(0.52), Inches(8), Inches(0.35),
                ret['feature'], font_size=12, color=RGBColor(0xBB, 0xBB, 0xBB))

    # Urgency + Impact badges in header (right side)
    _add_rounded_pill(slide, Inches(9.8), Inches(0.22), Inches(1.5), Inches(0.42),
                      urg_color, ret['urgency'], font_size=12)
    _add_rounded_pill(slide, Inches(11.5), Inches(0.22), Inches(1.5), Inches(0.42),
                      COLOR_CRITICAL if ret['impact'] == 'High' else COLOR_UPCOMING,
                      f"Impact: {ret['impact']}", font_size=11)

    # ── Status pills row ──
    pill_y = Inches(1.1)
    if days > 0:
        days_text = f"  {days} days remaining"
    else:
        days_text = f"  Retired {abs(days)} days ago"
    days_pill_color = urg_color
    _add_rounded_pill(slide, Inches(0.5), pill_y, Inches(2.5), Inches(0.38),
                      days_pill_color, days_text, font_size=10)
    _add_rounded_pill(slide, Inches(3.2), pill_y, Inches(1.8), Inches(0.38),
                      AZURE_BLUE, f"  {count} resources", font_size=10)

    # ── Two card boxes: Impact Assessment (left) + Migration Guidance (right) ──
    card_top = Inches(1.75)
    card_h = Inches(2.15)
    left_w = Inches(5.8)
    right_w = Inches(5.8)
    gap = Inches(0.4)

    # Left card: Impact Assessment
    add_rect(slide, Inches(0.5), card_top, left_w, card_h, WHITE, BORDER_GRAY)
    add_textbox(slide, Inches(0.7), card_top + Inches(0.1), Inches(3), Inches(0.35),
                "Impact Assessment", font_size=16, bold=True, color=BLACK)

    # Key-value pairs with label:value alignment
    kv_pairs = [
        ("Retirement Date:", fmt_day_month_year(datetime.strptime(ret['retirement_date'], "%Y-%m-%d"), '%b')),
        ("Urgency:", ret['urgency']),
        ("Impact Level:", ret['impact']),
        ("Resources:", str(count)),
        ("Resource Type:", ret['resource_type'].lower()),
        ("Migration Target:", ret['migration_target']),
    ]
    kv_y = card_top + Inches(0.5)
    for label, value in kv_pairs:
        add_textbox(slide, Inches(0.8), kv_y, Inches(1.8), Inches(0.24),
                    label, font_size=10, bold=True, color=DARK_GRAY)
        add_textbox(slide, Inches(2.7), kv_y, Inches(3.3), Inches(0.24),
                    value, font_size=10, color=MID_GRAY)
        kv_y += Inches(0.26)

    # Right card: Migration Guidance
    right_x = Inches(0.5) + left_w + gap
    add_rect(slide, right_x, card_top, right_w, card_h, WHITE, BORDER_GRAY)
    add_textbox(slide, right_x + Inches(0.2), card_top + Inches(0.1), Inches(4), Inches(0.35),
                "Migration Guidance", font_size=16, bold=True, color=BLACK)

    step_y = card_top + Inches(0.5)
    for i, step in enumerate(ret.get('migration_steps', []), 1):
        add_textbox(slide, right_x + Inches(0.3), step_y, Inches(5.2), Inches(0.35),
                    f"{i}. {step}", font_size=10, color=MID_GRAY)
        step_y += Inches(0.35)

    # ── Top Impacted Resources table ──
    tbl_title_y = Inches(4.15)
    add_textbox(slide, Inches(0.5), tbl_title_y, Inches(5), Inches(0.35),
                f"Top Impacted Resources", font_size=16, bold=True, color=BLACK)

    tbl_top = Inches(4.55)
    max_rows = min(count, 6)
    row_h = Inches(0.28)
    header_h = Inches(0.32)
    tbl_h = header_h + max_rows * row_h

    tbl_shape = slide.shapes.add_table(1 + max_rows, 4, Inches(0.5), tbl_top,
                                       Inches(12.3), tbl_h)
    table = tbl_shape.table

    table.columns[0].width = Inches(3.0)
    table.columns[1].width = Inches(2.8)
    table.columns[2].width = Inches(3.0)
    table.columns[3].width = Inches(3.5)

    # Table header
    for i, hdr in enumerate(["Resource", "Subscription", "Resource Group", "Location"]):
        cell = table.cell(0, i)
        cell.text = hdr
        cell.fill.solid()
        cell.fill.fore_color.rgb = AZURE_BLUE
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(9)
            p.font.bold = True
            p.font.color.rgb = WHITE
            p.font.name = "Segoe UI"

    # Table rows
    for row_idx in range(max_rows):
        res = resources[row_idx]
        vals = [res['name'], res.get('subscription', 'N/A'),
                res['resource_group'], res['location']]
        for col_idx, val in enumerate(vals):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = val
            bg = WHITE if row_idx % 2 == 0 else LIGHT_GRAY
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(8)
                p.font.color.rgb = DARK_GRAY
                p.font.name = "Segoe UI"

    # Overflow note
    tbl_bottom = tbl_top + tbl_h + Inches(0.05)
    if count > max_rows:
        add_textbox(slide, Inches(0.5), tbl_bottom, Inches(5), Inches(0.22),
                    f"... and {count - max_rows} more resource(s)",
                    font_size=8, color=MID_GRAY)

    # Learn more link — pinned to bottom of slide with clear separation
    add_textbox(slide, Inches(0.5), Inches(7.1), Inches(12), Inches(0.25),
                f"Learn More: {ret.get('learn_more', 'N/A')}", font_size=9, color=AZURE_BLUE)


def build_next_steps_slide(prs, retirements):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_full_bg(slide, WHITE)

    # Header
    add_rect(slide, Inches(0), Inches(0), SLIDE_WIDTH, Inches(1.0), AZURE_DARK)
    add_textbox(slide, Inches(0.8), Inches(0.22), Inches(10), Inches(0.55),
                "Recommended Next Steps", font_size=28, bold=True, color=WHITE)

    # ── Priority Actions table ──
    add_textbox(slide, Inches(0.5), Inches(1.2), Inches(6), Inches(0.35),
                "Priority Actions", font_size=16, bold=True, color=AZURE_DARK)

    urgency_order = {"Overdue": 0, "Critical": 1, "Upcoming": 2, "Future": 3}
    sorted_ret = sorted(retirements, key=lambda r: urgency_order.get(r['urgency'], 9))

    steps = []
    for ret in sorted_ret:
        count = len(ret['affected_resources'])
        try:
            dt = datetime.strptime(ret['retirement_date'], '%Y-%m-%d')
            nice_date = fmt_day_month_year(dt, '%b')
        except Exception:
            nice_date = ret['retirement_date']
        steps.append({
            'priority': ret['urgency'],
            'service': ret['service'],
            'action': f"Migrate from {ret['feature']} to {ret['migration_target']}",
            'resources': str(count),
            'deadline': nice_date,
            'color': URGENCY_COLORS.get(ret['urgency'], MID_GRAY),
        })

    # Build table: Priority | Service | Action | Resources | Deadline
    num_rows = 1 + len(steps)
    tbl_shape = slide.shapes.add_table(num_rows, 5, Inches(0.5), Inches(1.6),
                                       Inches(12.3), Inches(0.38 + len(steps) * 0.45))
    table = tbl_shape.table

    table.columns[0].width = Inches(1.4)
    table.columns[1].width = Inches(2.0)
    table.columns[2].width = Inches(5.4)
    table.columns[3].width = Inches(1.3)
    table.columns[4].width = Inches(2.2)

    # Header row
    headers = ["Priority", "Service", "Migration Action", "Resources", "Deadline"]
    for i, hdr in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = hdr
        cell.fill.solid()
        cell.fill.fore_color.rgb = AZURE_DARK
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(10)
            p.font.bold = True
            p.font.color.rgb = WHITE
            p.font.name = "Segoe UI"
            p.alignment = PP_ALIGN.CENTER if i in (0, 3) else PP_ALIGN.LEFT

    # Data rows
    for row_idx, step in enumerate(steps):
        row = row_idx + 1
        bg = LIGHT_GRAY if row_idx % 2 == 0 else WHITE
        vals = [step['priority'], step['service'], step['action'],
                step['resources'], step['deadline']]
        for col_idx, val in enumerate(vals):
            cell = table.cell(row, col_idx)
            cell.text = val
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(10)
                p.font.name = "Segoe UI"
                p.font.color.rgb = DARK_GRAY
                p.alignment = PP_ALIGN.CENTER if col_idx in (0, 3) else PP_ALIGN.LEFT
                if col_idx == 0:
                    p.font.bold = True
                    p.font.color.rgb = step['color']
                if col_idx == 4:
                    p.font.bold = True
                    p.font.color.rgb = step['color']

    # ── General Recommendations box ──
    rec_y = Inches(3.8)
    rec_h = Inches(3.2)
    rec_bg = RGBColor(0xF7, 0xF9, 0xFC)
    add_rect(slide, Inches(0.5), rec_y, Inches(12.3), rec_h, rec_bg, BORDER_GRAY)
    # Left accent bar
    add_rect(slide, Inches(0.5), rec_y, Inches(0.06), rec_h, AZURE_BLUE)

    add_textbox(slide, Inches(0.85), rec_y + Inches(0.15), Inches(6), Inches(0.35),
                "General Recommendations", font_size=16, bold=True, color=AZURE_DARK)

    general = [
        ("Schedule regular assessments",
         "Run retirement assessments monthly or quarterly to stay ahead of upcoming deadlines."),
        ("Test before production",
         "Validate all migrations in non-production environments before applying changes to production workloads."),
        ("Update Infrastructure as Code",
         "Update ARM, Bicep, or Terraform templates to reference new resource types after each migration."),
        ("Monitor Azure Advisor",
         "Review Azure Advisor recommendations regularly — new retirement notices are added as dates are announced."),
        ("Enable Service Health alerts",
         "Configure Azure Service Health alerts to receive proactive notifications about service retirements."),
    ]

    item_y = rec_y + Inches(0.55)
    for title, desc in general:
        # Bullet icon
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.0), item_y + Inches(0.06),
                                     Inches(0.1), Inches(0.1))
        dot.fill.solid()
        dot.fill.fore_color.rgb = AZURE_BLUE
        dot.line.fill.background()
        # Title
        add_textbox(slide, Inches(1.2), item_y, Inches(10.5), Inches(0.24),
                    title, font_size=11, bold=True, color=DARK_GRAY)
        # Description
        add_textbox(slide, Inches(1.2), item_y + Inches(0.24), Inches(10.5), Inches(0.24),
                    desc, font_size=9, color=MID_GRAY)
        item_y += Inches(0.52)


def build_closing_slide(prs, meta):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_full_bg(slide, AZURE_DARK)

    add_rect(slide, Inches(0), Inches(0), SLIDE_WIDTH, Inches(0.08), AZURE_LIGHT_BLUE)

    add_textbox(slide, Inches(0.8), Inches(2.2), Inches(11), Inches(1),
                "Thank You", font_size=42, bold=True, color=WHITE,
                alignment=PP_ALIGN.CENTER)

    add_textbox(slide, Inches(0.8), Inches(3.5), Inches(11), Inches(0.6),
                f"Report generated on {meta['assessment_date']}",
                font_size=16, color=RGBColor(0xBB, 0xBB, 0xBB),
                alignment=PP_ALIGN.CENTER)

    add_textbox(slide, Inches(0.8), Inches(4.2), Inches(11), Inches(0.6),
                f"Generated by: {meta['generated_by']}",
                font_size=14, color=RGBColor(0x99, 0x99, 0x99),
                alignment=PP_ALIGN.CENTER)

    add_textbox(slide, Inches(0.8), Inches(5.5), Inches(11), Inches(0.5),
                "For questions or assistance with migrations, consult Azure documentation or contact your Microsoft account team.",
                font_size=11, color=RGBColor(0x88, 0x88, 0x88),
                alignment=PP_ALIGN.CENTER)

    add_rect(slide, Inches(0), Inches(7.3), SLIDE_WIDTH, Inches(0.2), AZURE_BLUE)


# ─── Main ───────────────────────────────────────────────────────

def generate_report(data_path, output_path):
    with open(data_path, 'r') as f:
        data = json.load(f)

    meta = data['report_metadata']
    summary = data['summary']
    retirements = data['retirements']

    # Recalculate days remaining
    for ret in retirements:
        ret['days_remaining'] = days_until(ret['retirement_date'])

    # Recalculate urgency based on current date
    for ret in retirements:
        days = ret['days_remaining']
        if days < 0:
            ret['urgency'] = "Overdue"
        elif days < 90:
            ret['urgency'] = "Critical"
        elif days < 365:
            ret['urgency'] = "Upcoming"
        else:
            ret['urgency'] = "Future"

    # Resolve learn_more URLs:
    #   Priority 1: AzureCharts (scraped once, maps deprecations to Azure Updates URLs)
    #   Priority 2: Azure Updates API (direct search)
    #   Priority 3: Existing learn_more from JSON (MS Learn fallback)
    print("Resolving reference URLs...")
    azurecharts_index = fetch_azurecharts_index()
    for ret in retirements:
        ret['learn_more'] = resolve_learn_more_url(ret, azurecharts_index)

    # Recalculate summary
    summary['total_retirements'] = len(retirements)
    summary['total_affected_resources'] = sum(len(r['affected_resources']) for r in retirements)
    summary['overdue_count'] = sum(1 for r in retirements if r['urgency'] == 'Overdue')
    summary['critical_count'] = sum(1 for r in retirements if r['urgency'] == 'Critical')
    summary['upcoming_count'] = sum(1 for r in retirements if r['urgency'] == 'Upcoming')
    summary['future_count'] = sum(1 for r in retirements if r['urgency'] == 'Future')

    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    # Build slides
    build_title_slide(prs, meta, summary, retirements)
    build_scope_slide(prs, meta, summary)
    build_executive_summary_slide(prs, summary, retirements)
    build_attention_cards_slide(prs, retirements)
    build_timeline_slide(prs, retirements)
    build_overview_table_slide(prs, retirements)

    # Section divider + detail slides
    build_section_divider(prs, "Detailed Findings",
                          "Per-service retirement analysis and affected resources")

    for ret in sorted(retirements, key=lambda r: r.get('days_remaining', 999)):
        build_detail_slide(prs, ret)

    build_next_steps_slide(prs, retirements)
    build_closing_slide(prs, meta)

    prs.save(output_path)
    print(f"Report saved to: {output_path}")
    print(f"Total slides: {len(prs.slides)}")
    print(f"Retirements covered: {len(retirements)}")
    print(f"Affected resources: {summary['total_affected_resources']}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python3 generate_report.py <data.json> <output.pptx>")
        sys.exit(1)

    generate_report(sys.argv[1], sys.argv[2])

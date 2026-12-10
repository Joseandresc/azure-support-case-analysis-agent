"""Build a PowerPoint support-case report from local snapshots.

Usage:
  python build_report.py --latest --metrics-only --metrics-out data/report-metrics.json
  python build_report.py --snapshot data/<run> --insights data/insights.json --out reports/case-report.pptx

All metrics are computed deterministically by case_metrics.py. Optional
narrative (findings, recommendations) comes from an insights JSON file that is
rendered strictly as text.
"""
from __future__ import annotations

import argparse
import json
import math
import os
import sys
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import case_metrics as cm  # noqa: E402

from pptx import Presentation  # noqa: E402
from pptx.chart.data import CategoryChartData  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from pptx.util import Emu, Inches, Pt  # noqa: E402

NAVY = RGBColor(0x1F, 0x2A, 0x44)
BLUE = RGBColor(0x00, 0x78, 0xD4)
TEAL = RGBColor(0x00, 0x9E, 0x9A)
ORANGE = RGBColor(0xF7, 0x63, 0x0C)
RED = RGBColor(0xD1, 0x34, 0x38)
GREEN = RGBColor(0x10, 0x7C, 0x10)
PURPLE = RGBColor(0x87, 0x64, 0xB8)
GOLD = RGBColor(0xC1, 0x9C, 0x00)
GREY = RGBColor(0x60, 0x5E, 0x5C)
LIGHT = RGBColor(0xF3, 0xF2, 0xF1)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
PALETTE = [BLUE, TEAL, ORANGE, PURPLE, GREEN, RED, GOLD, GREY, NAVY]
STATUS_COLORS = {"Open": ORANGE, "Closed": TEAL}
PATTERN_COLORS = {
    "Fixed / root cause provided": GREEN,
    "Mitigated / workaround": TEAL,
    "Redirected to another team": PURPLE,
    "Closed after no contact": GOLD,
    "Closed without documented engagement": RED,
    "Closed - outcome not documented": GREY,
    "Open - escalated": ORANGE,
    "Open - awaiting engagement": RED,
    "Open - in progress": BLUE,
}

SLIDE_W, SLIDE_H = Inches(13.333), Inches(7.5)
MARGIN = Inches(0.5)
BODY_TOP = Inches(1.25)
BODY_W = SLIDE_W - 2 * MARGIN
TABLE_ROWS_PER_SLIDE = 13


def clip(value, limit: int) -> str:
    text = "" if value is None else str(value)
    text = " ".join(text.split())
    return text if len(text) <= limit else text[: limit - 1] + "\u2026"


def fmt_hours(hours) -> str:
    if hours is None:
        return "n/a"
    return f"{hours:.1f} h" if hours < 48 else f"{hours / 24:.1f} d"


def pct(part: int, whole: int) -> str:
    return f"{(100 * part / whole):.0f}%" if whole else "0%"


def emu(*values):
    # Layout math yields floats; PowerPoint refuses to open files with fractional EMU sizes.
    return [Emu(int(round(v))) for v in values]


class Deck:
    def __init__(self, footer: str):
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = SLIDE_W, SLIDE_H
        self.blank = self.prs.slide_layouts[6]
        self.footer = footer
        self.page = 0

    # ---------- primitives ----------
    def text(self, slide, x, y, w, h, paragraphs, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT):
        """paragraphs: list of (text, size, bold, color) or plain strings."""
        box = slide.shapes.add_textbox(*emu(x, y, w, h))
        frame = box.text_frame
        frame.word_wrap = True
        frame.vertical_anchor = anchor
        frame.margin_left = frame.margin_right = Inches(0.05)
        for index, item in enumerate(paragraphs):
            text, size, bold, color = (item, 14, False, NAVY) if isinstance(item, str) else item
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.alignment = align
            run = paragraph.add_run()
            run.text = text
            run.font.size, run.font.bold, run.font.color.rgb = Pt(size), bold, color
            run.font.name = "Segoe UI"
        return box

    def rect(self, slide, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
        box = slide.shapes.add_shape(shape, *emu(x, y, w, h))
        box.fill.solid()
        box.fill.fore_color.rgb = color
        box.line.fill.background()
        box.shadow.inherit = False
        return box

    def slide(self, title: str, subtitle: str | None = None):
        slide = self.prs.slides.add_slide(self.blank)
        self.page += 1
        self.rect(slide, 0, 0, SLIDE_W, Inches(1.0), NAVY)
        self.rect(slide, 0, Inches(1.0), SLIDE_W, Inches(0.06), BLUE)
        self.text(slide, MARGIN, Inches(0.12), BODY_W, Inches(0.55), [(title, 26, True, WHITE)])
        if subtitle:
            self.text(slide, MARGIN, Inches(0.6), BODY_W, Inches(0.35), [(subtitle, 12, False, RGBColor(0xC8, 0xD3, 0xE6))])
        self.text(slide, MARGIN, SLIDE_H - Inches(0.4), BODY_W - Inches(0.8), Inches(0.3), [(self.footer, 9, False, GREY)])
        self.text(slide, SLIDE_W - MARGIN - Inches(0.8), SLIDE_H - Inches(0.4), Inches(0.8), Inches(0.3), [(str(self.page), 9, False, GREY)], align=PP_ALIGN.RIGHT)
        return slide

    def bullets(self, slide, x, y, w, h, items, size=15):
        paragraphs = []
        for item in items:
            paragraphs.append(("\u25A0  " + item, size, False, NAVY))
        box = self.text(slide, x, y, w, h, paragraphs)
        for paragraph in box.text_frame.paragraphs:
            paragraph.space_after = Pt(8)
        return box

    def kpi(self, slide, x, y, w, h, value, label, color):
        self.rect(slide, x, y, w, h, LIGHT)
        self.rect(slide, x, y, Inches(0.08), h, color)
        self.text(slide, x + Inches(0.15), y + Inches(0.08), w - Inches(0.2), Inches(0.65), [(str(value), 28, True, color)])
        self.text(slide, x + Inches(0.15), y + Inches(0.75), w - Inches(0.2), h - Inches(0.8), [(label, 11, False, GREY)])

    def empty(self, slide, x, y, w, h, message="No data in this snapshot"):
        self.rect(slide, x, y, w, h, LIGHT)
        self.text(slide, x, y, w, h, [(message, 14, False, GREY)], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)

    def bar_chart(self, slide, x, y, w, h, items, title=None, color=BLUE, horizontal=True, colors=None):
        if not items or not any(v for _, v in items):
            return self.empty(slide, x, y, w, h)
        ordered = list(reversed(items)) if horizontal else list(items)
        data = CategoryChartData()
        data.categories = [clip(k, 60) for k, _ in ordered]
        data.add_series(title or "Cases", [v for _, v in ordered])
        kind = XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
        chart = slide.shapes.add_chart(kind, *emu(x, y, w, h), data).chart
        self._style_chart(chart, title, legend=False)
        plot = chart.plots[0]
        plot.gap_width = 60
        plot.has_data_labels = True
        plot.data_labels.font.size = Pt(10)
        plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
        series = plot.series[0]
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = color
        if colors:
            for point, (key, _) in zip(series.points, ordered):
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = colors.get(key, color)
        chart.value_axis.visible = False
        chart.value_axis.has_major_gridlines = False
        return chart

    def stacked_columns(self, slide, x, y, w, h, categories, series: dict, title=None, colors=None):
        if not categories:
            return self.empty(slide, x, y, w, h)
        data = CategoryChartData()
        data.categories = categories
        for name, values in series.items():
            data.add_series(name, values)
        chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, *emu(x, y, w, h), data).chart
        self._style_chart(chart, title, legend=True)
        plot = chart.plots[0]
        plot.gap_width = 50
        plot.has_data_labels = True
        plot.data_labels.font.size = Pt(9)
        plot.data_labels.font.color.rgb = WHITE
        plot.data_labels.position = XL_LABEL_POSITION.CENTER
        plot.data_labels.number_format = "0;;;"
        plot.data_labels.number_format_is_linked = False
        for index, s in enumerate(plot.series):
            s.format.fill.solid()
            s.format.fill.fore_color.rgb = (colors or {}).get(s.name, PALETTE[index % len(PALETTE)])
        peak = max((sum(values) for values in zip(*series.values())), default=0)
        chart.value_axis.major_unit = max(1, math.ceil(peak / 6))
        chart.value_axis.tick_labels.number_format = "0"
        chart.value_axis.tick_labels.number_format_is_linked = False
        chart.value_axis.has_major_gridlines = True
        chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE1, 0xDF, 0xDD)
        chart.value_axis.tick_labels.font.size = Pt(10)
        return chart

    def doughnut(self, slide, x, y, w, h, items, title=None, colors=None):
        items = [(k, v) for k, v in items if v]
        if not items:
            return self.empty(slide, x, y, w, h)
        data = CategoryChartData()
        data.categories = [clip(k, 32) for k, _ in items]
        data.add_series(title or "Cases", [v for _, v in items])
        chart = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, *emu(x, y, w, h), data).chart
        self._style_chart(chart, title, legend=True)
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        plot = chart.plots[0]
        plot.has_data_labels = True
        labels = plot.data_labels
        labels.show_value, labels.show_category_name, labels.show_percentage = True, False, False
        labels.font.size, labels.font.bold = Pt(11), True
        labels.font.color.rgb = WHITE
        for index, (point, (key, _)) in enumerate(zip(plot.series[0].points, items)):
            point.format.fill.solid()
            point.format.fill.fore_color.rgb = (colors or {}).get(key, PALETTE[index % len(PALETTE)])
        return chart

    def _style_chart(self, chart, title, legend):
        chart.font.size = Pt(10)
        chart.font.name = "Segoe UI"
        chart.has_title = bool(title)
        if title:
            chart.chart_title.text_frame.text = title
            run = chart.chart_title.text_frame.paragraphs[0].runs[0]
            run.font.size, run.font.bold, run.font.color.rgb = Pt(13), True, NAVY
            run.font.name = "Segoe UI"
        chart.has_legend = legend
        if legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.size = Pt(10)

    def table(self, slide, x, y, w, headers, rows, widths, font=10, row_h=0.36):
        shape = slide.shapes.add_table(len(rows) + 1, len(headers), *emu(x, y, w, Inches(row_h * (len(rows) + 1))))
        table = shape.table
        total = sum(widths)
        for index, weight in enumerate(widths):
            table.columns[index].width = Emu(int(w * weight / total))
        for r in range(len(rows) + 1):
            table.rows[r].height = Inches(row_h)
            for c in range(len(headers)):
                cell = table.cell(r, c)
                value = headers[c] if r == 0 else rows[r - 1][c]
                cell.text = "" if value is None else str(value)
                cell.margin_left = cell.margin_right = Inches(0.06)
                cell.margin_top = cell.margin_bottom = Inches(0.03)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.fill.solid()
                cell.fill.fore_color.rgb = NAVY if r == 0 else (LIGHT if r % 2 == 0 else WHITE)
                for paragraph in cell.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(font)
                        run.font.name = "Segoe UI"
                        run.font.bold = r == 0
                        run.font.color.rgb = WHITE if r == 0 else NAVY
        return table

    def paged_table(self, title, subtitle, headers, rows, widths, font=10, per_page=TABLE_ROWS_PER_SLIDE, empty_message="Nothing to show"):
        pages = max(1, math.ceil(len(rows) / per_page))
        for page in range(pages):
            chunk = rows[page * per_page:(page + 1) * per_page]
            suffix = f" ({page + 1}/{pages})" if pages > 1 else ""
            slide = self.slide(title + suffix, subtitle)
            if chunk:
                self.table(slide, MARGIN, BODY_TOP + Inches(0.1), BODY_W, headers, chunk, widths, font=font)
            else:
                self.empty(slide, MARGIN, BODY_TOP + Inches(0.3), BODY_W, Inches(2), empty_message)


def load_insights(path: Path | None) -> dict:
    """Load optional narrative. Every field is coerced to bounded plain text."""
    if not path:
        return {}
    raw = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    if not isinstance(raw, dict):
        raise ValueError("Insights file must contain a JSON object.")

    def strings(value, limit=300, count=8):
        return [clip(v, limit) for v in (value or [])[:count] if isinstance(v, str)] if isinstance(value, list) else []

    def records(value, keys, count=10):
        if not isinstance(value, list):
            return []
        return [{k: clip(item.get(k, ""), 400) for k in keys} for item in value[:count] if isinstance(item, dict)]

    return {
        "title": clip(raw.get("title"), 90) if isinstance(raw.get("title"), str) else "",
        "summary": strings(raw.get("summary"), 260, 6),
        "findings": records(raw.get("findings"), ["title", "detail", "evidence"], 8),
        "recommendations": records(raw.get("recommendations"), ["priority", "action", "rationale", "owner"], 10),
    }


def metrics_payload(snapshots, cases, summary) -> dict:
    def counter(c):
        return dict(c.most_common())

    return {
        "generatedAt": datetime.now(timezone.utc).isoformat(),
        "snapshots": [{"name": s.name, "tenants": sorted(s.tenants), "complete": s.manifest.get("complete"), "createdSince": s.manifest.get("createdSince")} for s in snapshots],
        "totals": {k: summary[k] for k in ["total", "open", "closed", "escalated", "test_like", "bounced", "messages", "messages_incomplete", "no_human_engagement", "median_first_response_h", "responses_measured", "median_open_age_d"]},
        "trend": {m: dict(c) for m, c in summary["trend"].items()},
        "byStatus": counter(summary["status"]),
        "bySeverity": counter(summary["severity"]),
        "byService": counter(summary["service"]),
        "byClassification": counter(summary["classification"]),
        "byResolutionPattern": counter(summary["pattern"]),
        "byFirstResponse": counter(summary["first_response"]),
        "bySubscription": counter(summary["subscription"]),
        "resolutionSignals": counter(summary["signals"]),
        "patternDefinitions": cm.PATTERN_DEFINITIONS,
        "recurringClusters": [{"type": c["type"], "key": c["key"], "ticketIds": [x.ticket_id for x in c["cases"]]} for c in summary["clusters"]],
        "cases": [
            {
                "ticketId": c.ticket_id, "snapshot": c.snapshot, "ticketFile": c.ticket_file, "subscription": c.subscription_name,
                "title": c.title, "status": c.status, "severity": c.severity, "service": c.service, "classification": c.classification,
                "created": c.created.isoformat() if c.created else None, "pattern": c.pattern, "signals": sorted(c.signals),
                "escalated": c.escalated, "testLike": c.test_like, "messages": c.message_count, "humanMessages": c.human_messages,
                "messagesComplete": c.messages_complete, "firstResponseHours": c.first_response_hours, "openAgeDays": c.age_days,
            }
            for c in cases
        ],
    }


def auto_summary(summary, coverage_ok) -> list:
    total = summary["total"]
    lines = [f"{total} cases analyzed: {summary['open']} open ({pct(summary['open'], total)}), {summary['closed']} closed."]
    if summary["service"]:
        service, count = summary["service"].most_common(1)[0]
        lines.append(f"Top service: {service} ({count} cases, {pct(count, total)}).")
    if summary["pattern"]:
        pattern, count = summary["pattern"].most_common(1)[0]
        lines.append(f"Most common resolution pattern: {pattern} ({count}).")
    if summary["clusters"]:
        biggest = summary["clusters"][0]
        lines.append(f"{len(summary['clusters'])} recurring groups detected; largest: {clip(biggest['key'], 60)} ({len(biggest['cases'])} cases).")
    if summary["no_human_engagement"]:
        lines.append(f"{summary['no_human_engagement']} cases have only automated messages in the available Web history.")
    if summary["test_like"]:
        lines.append(f"{summary['test_like']} cases look like test tickets (keyword heuristic).")
    if not coverage_ok:
        lines.append("Collection was incomplete for at least one subscription; counts are lower bounds.")
    return lines[:6]


def build(snapshots, cases, summary, insights, out: Path, title: str) -> int:
    window = ", ".join(sorted({(s.manifest.get("createdSince") or "")[:10] for s in snapshots}))
    fetched = max((s.fetched_at for s in snapshots if s.fetched_at), default=None)
    footer = f"Snapshots: {', '.join(s.name for s in snapshots)} | Cases created since {window} | Fetched {fetched:%Y-%m-%d %H:%M} UTC" if fetched else "Local snapshot"
    deck = Deck(clip(footer, 180))
    coverage_ok = all(s.manifest.get("complete") for s in snapshots)
    total = summary["total"]

    # 1. Title
    slide = deck.prs.slides.add_slide(deck.blank)
    deck.page += 1
    deck.rect(slide, 0, 0, SLIDE_W, SLIDE_H, NAVY)
    deck.rect(slide, MARGIN, Inches(3.55), Inches(1.6), Inches(0.08), BLUE)
    deck.text(slide, MARGIN, Inches(2.0), BODY_W, Inches(1.4), [(insights.get("title") or title, 40, True, WHITE)])
    subs = sorted({c.subscription_name for c in cases} | {s.get("name", "") for snap in snapshots for s in snap.manifest.get("subscriptions", [])})
    deck.text(slide, MARGIN, Inches(3.8), BODY_W, Inches(1.6), [
        (f"{total} support cases | {len(subs)} subscription(s) | cases created since {window}", 18, False, RGBColor(0xC8, 0xD3, 0xE6)),
        (f"Generated {datetime.now(timezone.utc):%Y-%m-%d} from local read-only snapshots of the Azure Support API", 13, False, RGBColor(0x9F, 0xB1, 0xCF)),
    ])

    # 2. Executive summary
    slide = deck.slide("Executive summary", "Key numbers from the collected snapshot(s)")
    clusters = summary["clusters"]
    cards = [
        (total, "Cases in scope", BLUE),
        (summary["open"], f"Open ({pct(summary['open'], total)})", ORANGE),
        (summary["escalated"], "Escalated to engineering", RED),
        (fmt_hours(summary["median_first_response_h"]), f"Median first human reply ({summary['responses_measured']} measured)", TEAL),
        (summary["no_human_engagement"], "Only automated messages", GOLD),
        (len(clusters), "Recurring groups", PURPLE),
    ]
    card_w = (BODY_W - Inches(0.2) * 5) / 6
    for index, (value, label, color) in enumerate(cards):
        deck.kpi(slide, MARGIN + index * (card_w + Inches(0.2)), BODY_TOP + Inches(0.1), card_w, Inches(1.35), value, label, color)
    deck.text(slide, MARGIN, Inches(3.0), BODY_W, Inches(0.4), [("Highlights", 16, True, NAVY)])
    deck.bullets(slide, MARGIN, Inches(3.4), BODY_W, Inches(3.5), insights.get("summary") or auto_summary(summary, coverage_ok), size=14)

    # 3. Key findings (agent-authored, optional)
    if insights.get("findings"):
        rows = [[f.get("title"), f.get("detail"), f.get("evidence")] for f in insights["findings"]]
        deck.paged_table("Key findings", "Analyst findings grounded in the case evidence", ["Finding", "Detail", "Evidence"], rows, [2.2, 5.5, 2.6], font=10, per_page=6)

    # 4. Coverage
    subs_all = [(snap, sub) for snap in snapshots for sub in snap.manifest.get("subscriptions", [])]
    complete_subs = sum(1 for _, sub in subs_all if sub.get("complete"))
    rows = []
    for snap, sub in subs_all:
        errors = "; ".join(clip(e.get("message"), 60) for e in sub.get("errors", [])) or "None"
        rows.append([clip(sub.get("name"), 40), sub.get("tenantId", "")[:8] + "\u2026", "Yes" if sub.get("ticketListingComplete") else "No", sub.get("ticketCount", 0), "Yes" if sub.get("complete") else "No", errors])
    per_page = 9
    for page in range(max(1, math.ceil(len(rows) / per_page))):
        suffix = f" ({page + 1}/{math.ceil(len(rows) / per_page)})" if len(rows) > per_page else ""
        slide = deck.slide("Scope and data coverage" + suffix, "Failed or partial collection is not zero cases")
        coverage_cards = [
            (window or "n/a", "Cases created since", BLUE),
            (f"{fetched:%Y-%m-%d}" if fetched else "n/a", "Snapshot fetched (UTC)", TEAL),
            (f"{complete_subs}/{len(subs_all)}", "Subscriptions complete", GREEN if complete_subs == len(subs_all) else RED),
            (summary["messages"], "Web messages collected", PURPLE),
        ]
        card_w = (BODY_W - Inches(0.2) * 3) / 4
        for index, (value, label, color) in enumerate(coverage_cards):
            deck.kpi(slide, MARGIN + index * (card_w + Inches(0.2)), BODY_TOP + Inches(0.1), card_w, Inches(1.25), value, label, color)
        chunk = rows[page * per_page:(page + 1) * per_page]
        if chunk:
            deck.table(slide, MARGIN, BODY_TOP + Inches(1.6), BODY_W, ["Subscription", "Tenant", "Listed", "Cases", "Complete", "Errors"], chunk, [3, 1.3, 0.8, 0.8, 0.9, 4.5])

    # 5. Trend
    slide = deck.slide("Case volume trend", "Cases by creation month, split by current status")
    months = list(summary["trend"].keys())
    deck.stacked_columns(slide, MARGIN, BODY_TOP, Inches(8.6), Inches(5.6), months, {s: [summary["trend"][m][s] for m in months] for s in ["Closed", "Open"]}, colors=STATUS_COLORS)
    monthly = [sum(summary["trend"][m].values()) for m in months]
    side = []
    if months:
        peak = months[monthly.index(max(monthly))]
        active = sum(1 for v in monthly if v)
        side = [f"Months covered: {len(months)} ({active} with cases)", f"Peak month: {peak} ({max(monthly)} cases)", f"Average per month: {sum(monthly) / len(months):.1f}", f"Open share: {pct(summary['open'], total)}"]
    deck.text(slide, Inches(9.4), BODY_TOP + Inches(0.3), Inches(3.4), Inches(0.4), [("At a glance", 16, True, NAVY)])
    deck.bullets(slide, Inches(9.4), BODY_TOP + Inches(0.8), Inches(3.4), Inches(4), side, size=13)

    # 6. Services and problem types
    slide = deck.slide("Where the cases are", "Top services and problem classifications")
    half = (BODY_W - Inches(0.3)) / 2
    deck.bar_chart(slide, MARGIN, BODY_TOP, half, Inches(5.6), cm.top_n(summary["service"], 8), title="By service", color=BLUE)
    deck.bar_chart(slide, MARGIN + half + Inches(0.3), BODY_TOP, half, Inches(5.6), cm.top_n(summary["classification"], 8), title="By problem classification", color=TEAL)

    # 7. Severity, status, subscription (or affected resources when only one subscription)
    slide = deck.slide("Severity, status and concentration")
    third = (BODY_W - Inches(0.4)) / 3
    deck.doughnut(slide, MARGIN, BODY_TOP, third, Inches(5.4), summary["severity"].most_common(), title="Severity", colors={"Critical": RED, "Highestcriticalimpact": RED, "Moderate": ORANGE, "Minimal": TEAL})
    deck.doughnut(slide, MARGIN + third + Inches(0.2), BODY_TOP, third, Inches(5.4), summary["status"].most_common(), title="Status", colors=STATUS_COLORS)
    if len(summary["subscription"]) > 1:
        deck.bar_chart(slide, MARGIN + 2 * (third + Inches(0.2)), BODY_TOP, third, Inches(5.4), cm.top_n(summary["subscription"], 6), title="By subscription", color=PURPLE)
    else:
        resources = Counter(c.affected_resource.rsplit("/", 1)[-1] for c in cases if c.affected_resource)
        deck.bar_chart(slide, MARGIN + 2 * (third + Inches(0.2)), BODY_TOP, third, Inches(5.4), cm.top_n(resources, 6), title="Top affected resources", color=PURPLE)

    # 8. Resolution patterns
    slide = deck.slide("Resolution patterns", "Heuristic classification from available Web messages; not a confirmed root cause")
    patterns = summary["pattern"].most_common()
    deck.bar_chart(slide, MARGIN, BODY_TOP, Inches(6.3), Inches(5.6), patterns, color=GREY, colors=PATTERN_COLORS)
    rows = [[name, count, pct(count, total), cm.PATTERN_DEFINITIONS.get(name, "")] for name, count in patterns]
    deck.table(slide, Inches(7.0), BODY_TOP + Inches(0.1), Inches(5.83), ["Pattern", "#", "%", "Definition"], rows, [2.2, 0.5, 0.6, 3.6], font=9, row_h=0.5)

    # 9. Engagement
    slide = deck.slide("Engagement and responsiveness", "First human reply = first non-automated outbound message after creation")
    buckets = [(b, summary["first_response"].get(b, 0)) for b in cm.FIRST_RESPONSE_BUCKETS]
    deck.bar_chart(slide, MARGIN, BODY_TOP, Inches(7.4), Inches(5.6), buckets, title="Time to first human reply", color=TEAL, horizontal=False)
    avg_msgs = summary["messages"] / total if total else 0
    facts = [
        f"Messages collected: {summary['messages']} ({avg_msgs:.1f} per case)",
        f"Cases with a human reply: {summary['responses_measured']} of {total}",
        f"Median first human reply: {fmt_hours(summary['median_first_response_h'])}",
        f"Escalated to engineering: {summary['escalated']}",
        f"Undeliverable contact emails: {summary['bounced']} case(s)",
        f"Cases with incomplete message history: {summary['messages_incomplete']}",
    ]
    deck.text(slide, Inches(8.2), BODY_TOP + Inches(0.2), Inches(4.6), Inches(0.4), [("Engagement facts", 16, True, NAVY)])
    deck.bullets(slide, Inches(8.2), BODY_TOP + Inches(0.7), Inches(4.6), Inches(4.8), facts, size=13)

    # 10. Recurring issues (largest groups first; full list is in the metrics JSON)
    shown = clusters[:30]
    rows = [[c["type"], clip(c["key"], 70), len(c["cases"]), clip(", ".join(x.ticket_id for x in c["cases"]), 110)] for c in shown]
    note = f"Top {len(shown)} of {len(clusters)} groups. " if len(clusters) > len(shown) else ""
    deck.paged_table("Recurring issues", note + "Similar titles are a heuristic; shared symptoms do not prove a shared root cause", ["Grouping", "Key", "Cases", "Ticket IDs"], rows, [2.2, 4.2, 0.7, 5.2], per_page=10, empty_message="No recurring groups detected")

    # 11. Open cases and aging
    open_cases = sorted((c for c in cases if c.is_open), key=lambda c: -(c.age_days or 0))
    rows = [[c.ticket_id, f"{c.created:%Y-%m-%d}" if c.created else "", f"{c.age_days:.0f}" if c.age_days is not None else "", c.severity, clip(c.service, 28), c.pattern, clip(c.title, 55)] for c in open_cases]
    deck.paged_table("Open cases and aging", "Age = days from creation to snapshot fetch; not an SLA measure", ["Ticket", "Created", "Age (d)", "Severity", "Service", "Pattern", "Title"], rows, [1.7, 1.1, 0.8, 1.0, 2.0, 2.2, 3.7], font=9, empty_message="No open cases")

    # 12. Case details
    rows = [[c.ticket_id, f"{c.created:%Y-%m-%d}" if c.created else "", c.status, c.severity, clip(c.service, 26), clip(c.classification, 40), c.message_count, fmt_hours(c.first_response_hours), c.pattern + (" [test?]" if c.test_like else ""), clip(c.title, 45)] for c in cases]
    deck.paged_table("Case details", "All cases in scope", ["Ticket", "Created", "Status", "Severity", "Service", "Problem type", "Msgs", "1st reply", "Pattern", "Title"], rows, [1.6, 1.0, 0.8, 0.9, 1.7, 2.3, 0.5, 0.8, 2.0, 2.6], font=8)

    # 13. Recommendations (agent-authored, optional)
    if insights.get("recommendations"):
        rows = [[r.get("priority"), r.get("action"), r.get("rationale"), r.get("owner")] for r in insights["recommendations"]]
        deck.paged_table("Recommendations", "Proposed actions; none were executed", ["Priority", "Action", "Rationale", "Owner"], rows, [1.0, 4.3, 5.0, 1.6], font=10, per_page=7)

    # 14. Methodology
    slide = deck.slide("Methodology and limitations")
    deck.bullets(slide, MARGIN, BODY_TOP + Inches(0.1), BODY_W, Inches(5.8), [
        "Source: public Microsoft.Support REST API (2024-04-01), read-only, using the signed-in user's own access. Subscription-scoped tickets only.",
        "Messages: Web communications only; attachments, calls, and internal notes are not available. Message direction labels can be inconsistent for email replies.",
        "Window filters ticket creation date (API maximum 540 days); older cases that are still open are excluded.",
        "Resolution patterns and recurring groups are keyword/similarity heuristics; closed status does not prove resolution or root cause.",
        "Ages and response times use evidenced timestamps only; no SLA compliance is inferred. modifiedDate is never used as a resolution time.",
        f"Coverage: {'all subscriptions collected completely' if coverage_ok else 'INCOMPLETE - see coverage slide; counts are lower bounds'}.",
    ], size=14)

    out.parent.mkdir(parents=True, exist_ok=True)
    deck.prs.save(out)
    return deck.page


def case_analysis_home() -> Path:
    if os.environ.get("CASE_ANALYSIS_HOME"):
        return Path(os.environ["CASE_ANALYSIS_HOME"])
    toolkit = Path(__file__).resolve().parents[2]
    # Plugin installs live in a managed cache; keep case data out of it.
    if "installed-plugins" in toolkit.parts:
        return Path.home() / ".azure-case-analysis"
    return toolkit


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--snapshot", action="append", default=[], help="Snapshot directory (repeatable).")
    parser.add_argument("--latest", action="store_true", help="Use the newest snapshot under --data-root.")
    parser.add_argument("--data-root", default=str(case_analysis_home() / "data"))
    parser.add_argument("--insights", help="Optional insights JSON (summary, findings, recommendations).")
    parser.add_argument("--out", help="Output .pptx path (default reports/case-report-<timestamp>.pptx).")
    parser.add_argument("--title", default="Azure Support Case Analysis")
    parser.add_argument("--exclude-test-like", action="store_true", help="Drop cases whose title/description look like tests.")
    parser.add_argument("--allow-multi-tenant", action="store_true", help="Permit combining snapshots from different tenants.")
    parser.add_argument("--metrics-only", action="store_true", help="Write metrics JSON and skip the deck.")
    parser.add_argument("--metrics-out", help="Path for metrics JSON.")
    args = parser.parse_args(argv)

    paths = [Path(p) for p in args.snapshot]
    if args.latest:
        paths.append(cm.latest_snapshot(Path(args.data_root)))
    if not paths:
        parser.error("Provide --snapshot or --latest.")
    snapshots = [cm.load_snapshot(p) for p in dict.fromkeys(paths)]
    tenants = set().union(*(s.tenants for s in snapshots)) - {""}
    if len(tenants) > 1 and not args.allow_multi_tenant:
        parser.error(f"Snapshots span {len(tenants)} tenants; report tenants separately or pass --allow-multi-tenant with the data owner's approval.")
    cases = cm.merge_cases(snapshots)
    if args.exclude_test_like:
        cases = [c for c in cases if not c.test_like]
    summary = cm.summarize(cases)

    root = case_analysis_home()
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    if args.metrics_out or args.metrics_only:
        metrics_path = Path(args.metrics_out or root / "data" / f"report-metrics-{stamp}.json")
        metrics_path.parent.mkdir(parents=True, exist_ok=True)
        metrics_path.write_text(json.dumps(metrics_payload(snapshots, cases, summary), indent=2, default=str), encoding="utf-8")
        print(f"metrics={metrics_path}")
        if args.metrics_only:
            return 0
    out = Path(args.out or root / "reports" / f"case-report-{stamp}.pptx")
    pages = build(snapshots, cases, summary, load_insights(args.insights), out, args.title)
    print(f"report={out}")
    print(f"slides={pages} cases={summary['total']} open={summary['open']} clusters={len(summary['clusters'])}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

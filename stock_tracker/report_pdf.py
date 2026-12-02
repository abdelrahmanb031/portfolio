"""
report_pdf.py - PDF portfolio statement (needs:  py -m pip install reportlab).
No GUI code here, so it can be tested without a screen.
"""
from datetime import datetime

import tracker_core as core


def _fmt(v, mask=False):
    return "••••" if mask else f"{core.num(v):,.2f}"


def build_pdf(path, store, mask=False):
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.lib.units import mm
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    except Exception:
        raise RuntimeError("PDF export needs reportlab.\nOpen Command Prompt and run:\n"
                           "py -m pip install reportlab")

    cur = store.settings.get("currency", "EGP")
    styles = getSampleStyleSheet()
    doc = SimpleDocTemplate(path, pagesize=landscape(A4), leftMargin=14 * mm, rightMargin=14 * mm,
                            topMargin=14 * mm, bottomMargin=14 * mm, title="Portfolio statement")
    story = [Paragraph("Portfolio Statement", styles["Title"]),
             Paragraph(f"Generated {datetime.now():%Y-%m-%d %H:%M} · amounts in {cur}", styles["Normal"]),
             Spacer(1, 8)]

    def table(data, col_widths=None, align_right_from=1):
        t = Table(data, colWidths=col_widths, repeatRows=1)
        style = [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4F46E5")),
                 ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                 ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                 ("FONTSIZE", (0, 0), (-1, -1), 8),
                 ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F1F4F9")]),
                 ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#CBD5E1")),
                 ("ALIGN", (align_right_from, 0), (-1, -1), "RIGHT"),
                 ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]
        t.setStyle(TableStyle(style))
        return t

    # ── summary ──
    holds = store.hold_rows()
    mv, _cost, unreal, missing = core.market_summary(holds)
    s_in, s_rea, s_div, _ = core.sums(store.state)
    c_in, c_rea, c_div, _ = core.sums(store.cb_state)
    fees = core.total_fees(store.tx) + core.total_fees(store.cb)
    xr = store.xirr()
    summary = [["Item", "Value"],
               ["Broker cash", _fmt(store.broker_cash(), mask)],
               ["Market value of open positions", _fmt(mv, mask)],
               ["Unrealized P/L", _fmt(unreal, mask)],
               ["Realized P/L (Stocks + Cash Box)", _fmt(s_rea + c_rea, mask)],
               ["Cash dividends", _fmt(s_div + c_div, mask)],
               ["Total fees paid", _fmt(fees, mask)],
               ["XIRR (annualised)", "n/a" if xr is None else f"{xr:.2%}"]]
    story += [Paragraph("Summary", styles["Heading2"]), table(summary, [90 * mm, 50 * mm]), Spacer(1, 6)]
    if missing:
        story.append(Paragraph("No price entered for: " + ", ".join(missing) +
                               " (their market value is excluded).", styles["Italic"]))

    # ── yearly ──
    years = sorted(set(store.cf_years) | set(store.stock_years) | set(store.cb_years))
    if years:
        rows = [["Year", "Deposits", "Withdrawals", "Net deposited", "Stocks profit", "Cash Box profit",
                 "Total profit", "Fees"]]
        for y in years:
            cf = store.cf_years.get(y, {})
            sy, cy = store.stock_years.get(y, {}), store.cb_years.get(y, {})
            rows.append([str(y), _fmt(cf.get("total_deposits", 0), mask), _fmt(cf.get("total_withdrawals", 0), mask),
                         _fmt(cf.get("net", 0), mask), _fmt(sy.get("profit", 0), mask), _fmt(cy.get("profit", 0), mask),
                         _fmt(sy.get("profit", 0) + cy.get("profit", 0), mask),
                         _fmt(sy.get("fees", 0) + cy.get("fees", 0), mask)])
        story += [Paragraph("Yearly summary", styles["Heading2"]), table(rows)]

    # ── holdings ──
    open_rows = [h for h in holds if h["Open"]]
    if open_rows:
        rows = [["Source", "Stock", "Shares", "Avg cost", "Cost", "Last price", "Market value", "Unrealized", "Unreal %"]]
        for h in open_rows:
            rows.append([h["Source"], h["Stock"], core.fmt_qty(h["Shares"]), core.fmt_num(h["Avg"], 4),
                         _fmt(h["Cost"], mask), "—" if h["Price"] is None else core.fmt_num(h["Price"], 4),
                         "—" if h["Value"] is None else _fmt(h["Value"], mask),
                         "—" if h["Unreal"] is None else _fmt(h["Unreal"], mask),
                         "—" if h["UnrealPct"] is None else f"{h['UnrealPct']:.2%}"])
        story += [Spacer(1, 6), Paragraph("Open positions", styles["Heading2"]), table(rows, align_right_from=2)]

    # ── last 12 months ──
    months = {}
    for src in (store.stock_months, store.cb_months):
        for k, m in src.items():
            t = months.setdefault(k, {"buy": 0.0, "sell": 0.0, "profit": 0.0})
            for f in ("buy", "sell", "profit"):
                t[f] += m[f]
    if months:
        rows = [["Month", "Bought", "Sold", "Profit"]]
        for k in sorted(months)[-12:]:
            rows.append([k, _fmt(months[k]["buy"], mask), _fmt(months[k]["sell"], mask), _fmt(months[k]["profit"], mask)])
        story += [Spacer(1, 6), Paragraph("Last 12 months (Stocks + Cash Box)", styles["Heading2"]),
                  table(rows, [40 * mm, 45 * mm, 45 * mm, 45 * mm])]

    doc.build(story)
    return path

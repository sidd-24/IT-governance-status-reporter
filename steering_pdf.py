"""
One-page steering committee report (A4 PDF): KPI cards with RAG status,
trend charts, project table, top risks and commentary. Rendered with
matplotlib, so no extra PDF library is needed.
"""
import textwrap
from datetime import date
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

NAVY = "#1F3864"
GREY = "#595959"
RAG_COLORS = {"Green": "#2E7D32", "Amber": "#E8A317", "Red": "#C62828", "N/A": "#9E9E9E"}
RAG_BG = {"Green": "#E8F5E9", "Amber": "#FFF8E1", "Red": "#FFEBEE", "N/A": "#F5F5F5"}
PROJECT_COLORS = ["#4C72B0", "#DD8452", "#55A868", "#C44E52", "#8172B3"]


def overall_status(kpis: dict) -> str:
    states = [s for s in kpis["rag"].values() if s != "N/A"]
    return "Red" if "Red" in states else "Amber" if "Amber" in states else "Green"


def _fmt(value, suffix=""):
    return "–" if value is None else f"{value:.0f}{suffix}" if isinstance(value, float) else f"{value}{suffix}"


def _card(fig, x, y, w, h, title, value, target, rag, delta):
    ax = fig.add_axes([x, y, w, h])
    ax.axis("off")
    ax.add_patch(FancyBboxPatch((0, 0), 1, 1, boxstyle="round,pad=0.02,rounding_size=0.06",
                                facecolor=RAG_BG[rag], edgecolor=RAG_COLORS[rag], linewidth=1.5,
                                transform=ax.transAxes))
    ax.text(0.08, 0.80, title, fontsize=8.5, color=GREY, transform=ax.transAxes)
    ax.text(0.08, 0.38, value, fontsize=20, fontweight="bold", color=RAG_COLORS[rag], transform=ax.transAxes)
    ax.text(0.08, 0.12, f"target {target}   {delta}", fontsize=7, color=GREY, transform=ax.transAxes)


def _delta(history, metric, suffix=" pts"):
    values = [h[metric] for h in history if h.get(metric) is not None]
    if len(values) < 2:
        return ""
    diff = values[-1] - values[-2]
    arrow = "▲" if diff > 0 else "▼" if diff < 0 else "■"
    return f"{arrow} {abs(diff):.0f}{suffix} vs last"


def build_pdf(kpis: dict, cfg: dict, history: dict, commentary: list[str], path: str) -> str:
    k = cfg["kpis"]
    portfolio = history.get("ALL", [])
    fig = plt.figure(figsize=(8.27, 11.69))   # A4 portrait

    # ── Header
    header = fig.add_axes([0, 0.93, 1, 0.07])
    header.axis("off")
    header.add_patch(plt.Rectangle((0, 0), 1, 1, color=NAVY, transform=header.transAxes))
    header.text(0.04, 0.58, "IT Delivery — Steering Committee Report", color="white", fontsize=16, fontweight="bold",
                transform=header.transAxes)
    header.text(0.04, 0.2, f"Reporting period {kpis['period_from']:%d %b %Y} – {kpis['period_to']:%d %b %Y}   ·   "
                f"Projects: {', '.join(kpis['by_project'])}", color="white", fontsize=8.5, transform=header.transAxes)
    status = overall_status(kpis)
    header.text(0.96, 0.45, f"Overall: {status.upper()}", color="white", fontsize=11, fontweight="bold", ha="right",
                transform=header.transAxes,
                bbox=dict(boxstyle="round,pad=0.4", facecolor=RAG_COLORS[status], edgecolor="none"))

    # ── KPI cards
    cards = [
        ("On-time delivery", _fmt(kpis["on_time_delivery_rate"], "%"), f"{k['on_time_delivery_target']}%",
         kpis["rag"]["on_time_delivery_rate"], _delta(portfolio, "on_time_delivery_rate")),
        ("Resolved within SLA", _fmt(kpis["sla_met_rate"], "%"), f"{k['sla_resolution_target']}%",
         kpis["rag"]["sla_met_rate"], _delta(portfolio, "sla_met_rate")),
        ("Overdue open items", _fmt(kpis["overdue"]), "0", kpis["rag"]["overdue"], _delta(portfolio, "overdue", "")),
        ("Critical bugs open", _fmt(kpis["critical_bugs_open"]), str(k["critical_defects_target"]),
         kpis["rag"]["critical_bugs_open"], _delta(portfolio, "critical_bugs_open", "")),
    ]
    for n, card in enumerate(cards):
        _card(fig, 0.04 + n * 0.235, 0.815, 0.215, 0.095, *card)

    # ── Trend charts
    def trend(ax, series: dict, title, metric, target=None):
        for (label, snaps), color in zip(series.items(), PROJECT_COLORS):
            points = [(date.fromisoformat(s["report_date"]), s[metric]) for s in snaps if s.get(metric) is not None]
            if points:
                xs, ys = zip(*points)
                ax.plot(xs, ys, marker="o", markersize=3, linewidth=1.6 if label == "Portfolio" else 1.2,
                        color=NAVY if label == "Portfolio" else color, label=label)
        if target is not None:
            ax.axhline(target, color=RAG_COLORS["Red"], linestyle="--", linewidth=0.8, label=f"Target {target}%")
        ax.set_title(title, fontsize=9, color=NAVY, loc="left")
        ax.set_ylim(0, 105)
        ax.tick_params(labelsize=7)
        ax.xaxis.set_major_locator(matplotlib.dates.MonthLocator())
        ax.xaxis.set_major_formatter(matplotlib.dates.DateFormatter("%d %b"))
        ax.grid(alpha=0.25)
        ax.legend(fontsize=6.5, loc="lower left", ncol=2, frameon=False)
        for side in ("top", "right"):
            ax.spines[side].set_visible(False)

    projects = {p: s for p, s in history.items() if p != "ALL"}
    trend(fig.add_axes([0.07, 0.58, 0.40, 0.19]), {"Portfolio": portfolio, **projects},
          "On-time delivery % by report", "on_time_delivery_rate", k["on_time_delivery_target"])
    trend(fig.add_axes([0.56, 0.58, 0.40, 0.19]), {"Portfolio": portfolio},
          "SLA met % by report", "sla_met_rate", k["sla_resolution_target"])

    # ── Project table
    table_ax = fig.add_axes([0.04, 0.40, 0.92, 0.14])
    table_ax.axis("off")
    table_ax.set_title("Projects", fontsize=10, color=NAVY, loc="left")
    rows = []
    cell_colors = []
    for project, v in kpis["by_project"].items():
        on_rag = "Green" if (v["on_time_delivery_rate"] or 0) >= k["on_time_delivery_target"] else \
            "Amber" if (v["on_time_delivery_rate"] or 0) >= k["on_time_delivery_target"] * 0.9 else "Red"
        rows.append([project, v["delivered"], _fmt(v["on_time_delivery_rate"], "%"), _fmt(v["sla_met_rate"], "%"),
                     _fmt(v["avg_cycle_time_days"], " d"), v["open"], v["overdue"], on_rag])
        cell_colors.append(["white"] * 7 + [RAG_BG[on_rag]])
    table = table_ax.table(cellText=rows, colLabels=["Project", "Delivered", "On-time", "SLA met", "Avg cycle",
                                                     "Open", "Overdue", "Status"],
                           cellColours=cell_colors, loc="upper center", cellLoc="center")
    table.auto_set_font_size(False)
    table.set_fontsize(8)
    table.scale(1, 1.4)
    for (r, c), cell in table.get_celld().items():
        cell.set_edgecolor("#D0D0D0")
        if r == 0:
            cell.set_facecolor(NAVY)
            cell.get_text().set_color("white")

    # ── Top risks
    risk_ax = fig.add_axes([0.04, 0.22, 0.92, 0.16])
    risk_ax.axis("off")
    risk_ax.set_title("Top risks: overdue items", fontsize=10, color=NAVY, loc="left")
    overdue = sorted(kpis["overdue_issues"], key=lambda i: -kpis["days_overdue"][i["key"]])[:5]
    if overdue:
        y = 0.88
        for issue in overdue:
            f = issue["fields"]
            prio = (f.get("priority") or {}).get("name", "Medium")
            owner = (f.get("assignee") or {}).get("displayName", "Unassigned")
            risk_ax.text(0, y, f"{issue['key']}", fontsize=8, fontweight="bold", color=RAG_COLORS["Red"])
            risk_ax.text(0.12, y, textwrap.shorten(f["summary"], 60), fontsize=8)
            risk_ax.text(0.62, y, f"{prio}", fontsize=8, color=GREY)
            risk_ax.text(0.72, y, owner, fontsize=8, color=GREY)
            days = kpis["days_overdue"][issue["key"]]
            risk_ax.text(1.0, y, f"{days} day{'s' if days != 1 else ''} overdue", fontsize=8, ha="right",
                         color=RAG_COLORS["Red"])
            y -= 0.17
    else:
        risk_ax.text(0, 0.8, "No overdue items.", fontsize=8.5, color=RAG_COLORS["Green"])

    # ── Commentary
    com_ax = fig.add_axes([0.04, 0.03, 0.92, 0.18])
    com_ax.axis("off")
    com_ax.set_title("Commentary", fontsize=10, color=NAVY, loc="left")
    y = 0.9
    for line in commentary:
        wrapped = textwrap.wrap(line, 110)
        for j, part in enumerate(wrapped):
            com_ax.text(0.0 if j == 0 else 0.02, y, ("•  " if j == 0 else "") + part, fontsize=8.3, va="top")
            y -= 0.11
        y -= 0.03

    Path(path).parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(path, dpi=110)   # format from the extension (.pdf, or .png for previews)
    plt.close(fig)
    return path

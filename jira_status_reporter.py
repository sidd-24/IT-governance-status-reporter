"""
IT Governance — Jira Status Reporter
=====================================
Connects to Jira, pulls ticket data for configured projects, calculates
delivery KPIs, keeps a KPI history and writes:

  - an Excel status report (executive summary, trends, issue detail, overdue items)
  - optionally a one-page steering committee PDF

Usage:
    python jira_status_reporter.py --dry-run                       # demo data, no Jira needed
    python jira_status_reporter.py --dry-run --pdf                 # plus steering one-pager
    python jira_status_reporter.py --dry-run --backfill-demo 8     # demo history for 8 past periods
    python jira_status_reporter.py --pdf --ai-commentary           # live Jira, AI commentary (GROQ_API_KEY)
"""

import argparse
import os
import sys
from datetime import datetime, timedelta, date
from pathlib import Path

# ── Optional deps — install with: pip install -r requirements.txt ────────────
try:
    import yaml
    from openpyxl import Workbook
    from openpyxl.chart import LineChart, Reference
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError as e:
    print(f"Missing dependency: {e}")
    print("Run:  pip install -r requirements.txt")
    sys.exit(1)

import commentary
import history
from jira_client import JiraClient
from kpis import calculate_kpis, priority, rag
from mock_data import mock_issues


# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURATION LOADER
# ─────────────────────────────────────────────────────────────────────────────

def load_config(path="config.yaml") -> dict:
    """Load YAML config. Falls back to env vars for secrets."""
    with open(path) as f:
        cfg = yaml.safe_load(f)

    # Allow env-var overrides so secrets stay out of version control
    jira = cfg["jira"]
    jira["base_url"]   = os.getenv("JIRA_BASE_URL",   jira.get("base_url", ""))
    jira["email"]      = os.getenv("JIRA_EMAIL",      jira.get("email", ""))
    jira["api_token"]  = os.getenv("JIRA_API_TOKEN",  jira.get("api_token", ""))
    return cfg


def fetch_issues(cfg: dict, period_from: date) -> list:
    jira = cfg["jira"]
    client = JiraClient(jira["base_url"], jira["email"], jira["api_token"])
    print(f"Authenticated as {client.myself().get('displayName', '?')}")
    keys = ", ".join(f'"{p}"' for p in jira["projects"])
    space = jira.get("space")
    scope = f'project = "{space}" AND labels in ({keys})' if space else f"project in ({keys})"
    # Everything still open, plus anything updated in the period (for delivered tickets)
    jql = (f"{scope} AND (statusCategory != Done OR updated >= '{period_from.isoformat()}') "
           f"ORDER BY updated DESC")
    fields = ["summary", "status", "issuetype", "priority", "assignee", "project", "labels",
              cfg["kpis"].get("due_date_field", "duedate"), "resolutiondate", "statuscategorychangedate", "created"]
    issues = client.search_issues(jql, fields)
    for i in issues:
        f = i["fields"]
        # Workflows without a resolution step leave Done tickets "Unresolved"; use when they moved to Done
        if not f.get("resolutiondate") and (f.get("status") or {}).get("statusCategory", {}).get("key") == "done":
            f["resolutiondate"] = f.get("statuscategorychangedate")
    if space:
        # Report each ticket under its workstream label, as if the workstream were its own project
        for i in issues:
            label = next(l.upper() for l in i["fields"]["labels"] if l.upper() in jira["projects"])
            i["fields"]["project"] = {"key": label, "name": label}
    return issues


# ─────────────────────────────────────────────────────────────────────────────
# EXCEL REPORT WRITER
# ─────────────────────────────────────────────────────────────────────────────

NAVY  = "1F3864"
BLUE  = "2E75B6"
LBLUE = "D6E4F0"
WHITE = "FFFFFF"
GRAY  = "F2F2F2"
GREEN_BG  = "C6EFCE"
AMBER_BG  = "FFEB9C"
RED_BG    = "FFC7CE"
GREEN_FG  = "006100"
AMBER_FG  = "9C5700"
RED_FG    = "9C0006"

RAG_STYLE = {"Green": (GREEN_BG, GREEN_FG, "✔ On Track"), "Amber": (AMBER_BG, AMBER_FG, "⚠ At Risk"),
             "Red": (RED_BG, RED_FG, "✘ Off Track"), "N/A": (WHITE, "404040", "—")}

def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def _font(size=10, bold=False, color="404040"):
    return Font(name="Arial", size=size, bold=bold, color=color)

def _border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def _center():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

def _left():
    return Alignment(horizontal="left", vertical="center", wrap_text=True)

def _pct(value):
    return "—" if value is None else f"{value}%"

def _title(ws, text, span, color=NAVY, size=14):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 34
    c = ws.cell(row=1, column=1, value=text)
    c.font = Font(name="Arial", size=size, bold=True, color=WHITE)
    c.fill = _fill(color)
    c.alignment = _center()

def _header_row(ws, row, labels, color=NAVY):
    ws.row_dimensions[row].height = 20
    for c_idx, label in enumerate(labels, 1):
        cl = ws.cell(row=row, column=c_idx, value=label)
        cl.font = _font(bold=True, color=WHITE)
        cl.fill = _fill(color)
        cl.alignment = _center()
        cl.border = _border()

def _section(ws, row, text, span=8):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    c = ws.cell(row=row, column=1, value=text)
    c.font = _font(size=11, bold=True, color=WHITE)
    c.fill = _fill(BLUE)
    c.alignment = _center()
    ws.row_dimensions[row].height = 24


def write_executive_summary(wb, kpis, cfg, notes):
    ws = wb.active
    ws.title = "Executive Summary"
    ws.sheet_view.showGridLines = False
    _title(ws, "IT Governance — Project Status Report", 8, size=18)
    ws.row_dimensions[1].height = 40

    ws.merge_cells("A2:D2")
    ws.merge_cells("E2:H2")
    ws.cell(row=2, column=1, value=f"Reporting Period: {kpis['period_from']} to {kpis['period_to']}").font = _font(bold=True)
    ws.cell(row=2, column=5, value=f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}").font = _font()
    for c_idx in (1, 5):
        ws.cell(row=2, column=c_idx).fill = _fill(LBLUE)
        ws.cell(row=2, column=c_idx).alignment = _center()
    ws.row_dimensions[2].height = 22

    _section(ws, 4, "KEY PERFORMANCE INDICATORS")
    k = cfg["kpis"]
    rows = [
        ("On-Time Delivery Rate", _pct(kpis["on_time_delivery_rate"]), f"{k['on_time_delivery_target']}%", kpis["rag"]["on_time_delivery_rate"],
         "Resolved on or before the due date"),
        ("SLA Met Rate", _pct(kpis["sla_met_rate"]), f"{k['sla_resolution_target']}%", kpis["rag"]["sla_met_rate"],
         "Resolution time within the priority's SLA"),
        ("Critical Bugs Open", kpis["critical_bugs_open"], k["critical_defects_target"], kpis["rag"]["critical_bugs_open"], ""),
        ("Deliverables Overdue", kpis["overdue"], 0, kpis["rag"]["overdue"], "Open and past the due date"),
        ("Delivered This Period", kpis["delivered"], "", "N/A", ""),
        ("Average Cycle Time (days)", kpis["avg_cycle_time_days"] if kpis["avg_cycle_time_days"] is not None else "—", "", "N/A", "Created to resolved"),
        ("Open Backlog", kpis["open"], "", "N/A", ""),
        ("High Priority Open Items", kpis["high_priority_open"], "", "N/A", ""),
    ]
    _header_row(ws, 5, ["KPI Metric", "Actual", "Target", "Status", "Definition"])
    for i, (metric, actual, target, state, definition) in enumerate(rows):
        r = 6 + i
        ws.row_dimensions[r].height = 22
        bg_alt = GRAY if i % 2 else WHITE
        for c_idx, val in enumerate([metric, actual, target if target != "" else "—"], 1):
            cl = ws.cell(row=r, column=c_idx, value=val)
            cl.font, cl.fill, cl.border = _font(), _fill(bg_alt), _border()
            cl.alignment = _left() if c_idx == 1 else _center()
        bg, fg, label = RAG_STYLE[state]
        cl = ws.cell(row=r, column=4, value=label)
        cl.font, cl.fill, cl.alignment, cl.border = _font(bold=True, color=fg), _fill(bg if state != "N/A" else bg_alt), _center(), _border()
        cl = ws.cell(row=r, column=5, value=definition)
        cl.font, cl.fill, cl.alignment, cl.border = _font(size=9, color="595959"), _fill(bg_alt), _left(), _border()

    proj_start = 6 + len(rows) + 2
    _section(ws, proj_start, "PROJECT BREAKDOWN")
    _header_row(ws, proj_start + 1, ["Project", "In Scope", "Done", "In Progress", "Overdue", "% Complete", "On-Time", "SLA Met"])
    threshold = k.get("project_completion_rag_threshold", 70)
    for i, (proj, s) in enumerate(kpis["by_project"].items()):
        r = proj_start + 2 + i
        ws.row_dimensions[r].height = 22
        complete = round(s["done"] / s["total"] * 100, 1) if s["total"] else 0
        values = [proj, s["total"], s["done"], s["in_progress"], s["overdue"], f"{complete}%",
                  _pct(s["on_time_delivery_rate"]), _pct(s["sla_met_rate"])]
        rags = {6: rag(complete, threshold), 7: rag(s["on_time_delivery_rate"], k["on_time_delivery_target"]),
                8: rag(s["sla_met_rate"], k["sla_resolution_target"])}
        for c_idx, val in enumerate(values, 1):
            cl = ws.cell(row=r, column=c_idx, value=val)
            cl.font, cl.border = _font(), _border()
            cl.fill = _fill(RAG_STYLE[rags[c_idx]][0] if c_idx in rags and rags[c_idx] != "N/A" else (GRAY if i % 2 else WHITE))
            cl.alignment = _left() if c_idx == 1 else _center()

    notes_start = proj_start + 3 + len(kpis["by_project"])
    _section(ws, notes_start, "COMMENTARY")
    for i, line in enumerate(notes):
        r = notes_start + 1 + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        cl = ws.cell(row=r, column=1, value=f"•  {line}")
        cl.font, cl.alignment = _font(), _left()
        ws.row_dimensions[r].height = 30

    for col, w in zip("ABCDEFGH", [30, 12, 12, 15, 40, 14, 12, 12]):
        ws.column_dimensions[col].width = w


def write_trends(wb, hist: dict, cfg):
    """Trend table and line charts of past report runs (from the KPI history)."""
    ws = wb.create_sheet("Trends")
    ws.sheet_view.showGridLines = False
    _title(ws, "KPI Trends — previous reports", 9)
    portfolio = hist.get("ALL", [])
    if len(portfolio) < 2:
        ws.cell(row=3, column=1, value="Not enough history yet. Trends appear after two or more report runs "
                                       "(or run with --backfill-demo N in dry-run mode).").font = _font(color="595959")
        return

    projects = [p for p in hist if p != "ALL"]
    headers = ["Report Date", "On-Time %", "SLA Met %", "Overdue", "Open"] + [f"{p} On-Time %" for p in projects]
    _header_row(ws, 3, headers)
    by_date = {p: {s["report_date"]: s for s in snaps} for p, snaps in hist.items()}
    for i, snap in enumerate(portfolio):
        r = 4 + i
        values = [snap["report_date"], snap["on_time_delivery_rate"], snap["sla_met_rate"], snap["overdue"], snap["open"]]
        values += [by_date[p].get(snap["report_date"], {}).get("on_time_delivery_rate") for p in projects]
        for c_idx, val in enumerate(values, 1):
            cl = ws.cell(row=r, column=c_idx, value=val)
            cl.font, cl.border, cl.alignment = _font(), _border(), _center()
            cl.fill = _fill(GRAY if i % 2 else WHITE)
    last = 3 + len(portfolio)

    def chart(title, cols, anchor, y_title):
        lc = LineChart()
        lc.title, lc.y_axis.title, lc.height, lc.width = title, y_title, 7.5, 16
        for col in cols:
            lc.add_data(Reference(ws, min_col=col, min_row=3, max_row=last), titles_from_data=True)
        lc.set_categories(Reference(ws, min_col=1, min_row=4, max_row=last))
        ws.add_chart(lc, anchor)

    chart("On-time delivery and SLA (portfolio)", [2, 3], f"A{last + 3}", "%")
    if projects:
        chart("On-time delivery by project", list(range(6, 6 + len(projects))), f"A{last + 19}", "%")
    for col, w in zip("ABCDEFGHI", [14, 11, 11, 10, 10, 14, 14, 14, 14]):
        ws.column_dimensions[col].width = w


def write_issue_detail(wb, issues, cfg):
    ws = wb.create_sheet("Issue Detail")
    ws.sheet_view.showGridLines = False
    _title(ws, "IT Governance — Full Issue List", 8)
    _header_row(ws, 2, ["Issue Key", "Project", "Type", "Summary", "Status", "Priority", "Due Date", "Resolved"], BLUE)

    status_colors = {"done": (GREEN_BG, GREEN_FG), "closed": (GREEN_BG, GREEN_FG), "resolved": (GREEN_BG, GREEN_FG),
                     "in progress": (LBLUE, "1F497D"), "in review": (LBLUE, "1F497D"), "in testing": (LBLUE, "1F497D"),
                     "to do": (GRAY, "404040")}
    prio_colors = {"critical": (RED_BG, RED_FG), "highest": (RED_BG, RED_FG), "high": (AMBER_BG, AMBER_FG),
                   "medium": (WHITE, "404040"), "low": (GREEN_BG, GREEN_FG)}
    due_field = cfg["kpis"].get("due_date_field", "duedate")

    for i, iss in enumerate(issues):
        r = i + 3
        f = iss["fields"]
        status_str = (f.get("status") or {}).get("name", "")
        prio_str = priority(iss)   # tickets without a priority used to crash the report
        row_vals = [iss["key"], f["project"]["key"], (f.get("issuetype") or {}).get("name", ""), f.get("summary", ""),
                    status_str, prio_str, (f.get(due_field) or "")[:10], (f.get("resolutiondate") or "")[:10]]
        for c_idx, val in enumerate(row_vals, 1):
            cl = ws.cell(row=r, column=c_idx, value=val)
            cl.font, cl.border = _font(), _border()
            cl.fill = _fill(GRAY if i % 2 else WHITE)
            cl.alignment = _left() if c_idx == 4 else _center()
        s_bg, s_fg = status_colors.get(status_str.lower(), (WHITE, "404040"))
        ws.cell(row=r, column=5).fill, ws.cell(row=r, column=5).font = _fill(s_bg), _font(bold=True, color=s_fg)
        p_bg, p_fg = prio_colors.get(prio_str.lower(), (WHITE, "404040"))
        ws.cell(row=r, column=6).fill, ws.cell(row=r, column=6).font = _fill(p_bg), _font(bold=True, color=p_fg)

    for col, w in zip("ABCDEFGH", [14, 10, 10, 44, 14, 11, 12, 12]):
        ws.column_dimensions[col].width = w


def write_overdue(wb, kpis, cfg):
    ws = wb.create_sheet("Overdue Items")
    ws.sheet_view.showGridLines = False
    _title(ws, f"⚠  Overdue Items — {len(kpis['overdue_issues'])} item(s) require attention", 7, color="C00000", size=13)
    _header_row(ws, 2, ["Issue Key", "Project", "Summary", "Owner", "Due Date", "Days Overdue", "Priority"])
    due_field = cfg["kpis"].get("due_date_field", "duedate")
    for i, iss in enumerate(sorted(kpis["overdue_issues"], key=lambda x: -kpis["days_overdue"][x["key"]])):
        r = i + 3
        f = iss["fields"]
        owner = (f.get("assignee") or {}).get("displayName", "Unassigned")
        values = [iss["key"], f["project"]["key"], f.get("summary", ""), owner, (f.get(due_field) or "")[:10],
                  kpis["days_overdue"][iss["key"]], priority(iss)]
        for c_idx, val in enumerate(values, 1):
            cl = ws.cell(row=r, column=c_idx, value=val)
            cl.font, cl.border = _font(), _border()
            cl.fill = _fill(RED_BG if i % 2 == 0 else "FFD7CC")
            cl.alignment = _left() if c_idx == 3 else _center()
    for col, w in zip("ABCDEFG", [14, 10, 44, 22, 14, 14, 12]):
        ws.column_dimensions[col].width = w


def write_report(issues: list, kpis: dict, cfg: dict, hist: dict, notes: list, output_path: str) -> str:
    wb = Workbook()
    write_executive_summary(wb, kpis, cfg, notes)
    write_trends(wb, hist, cfg)
    write_issue_detail(wb, issues, cfg)
    write_overdue(wb, kpis, cfg)
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Report saved: {output_path}")
    return output_path


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def load_trend_history(cfg: dict) -> dict:
    path, points = cfg["reporting"]["history_db"], cfg["reporting"].get("trend_points", 12)
    return {p: history.load_history(path, p, points) for p in ["ALL"] + history.projects_in_history(path)}


def backfill_demo_history(cfg: dict, periods: int, today: date) -> None:
    """Stores KPI snapshots for `periods` past reporting periods using demo data."""
    period_days = cfg["reporting"]["period_days"]
    for n in range(periods, 0, -1):
        as_of = today - timedelta(days=n * period_days)
        snapshot = calculate_kpis(mock_issues(cfg["jira"]["projects"], as_of, anchor=today), cfg,
                                  as_of, as_of - timedelta(days=period_days))
        history.save_snapshot(cfg["reporting"]["history_db"], snapshot)
    print(f"Backfilled {periods} past demo periods into {cfg['reporting']['history_db']}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")   # box-drawing characters crash cp1252 Windows consoles
    parser = argparse.ArgumentParser(description="IT Governance Jira Status Reporter")
    parser.add_argument("--config",   default="config.yaml",   help="Path to config.yaml")
    parser.add_argument("--dry-run",  action="store_true",     help="Use demo data (no Jira connection)")
    parser.add_argument("--output",   default="",              help="Override Excel output path")
    parser.add_argument("--pdf",      action="store_true",     help="Also write the one-page steering committee PDF")
    parser.add_argument("--ai-commentary", action="store_true", help="LLM-written commentary (needs GROQ_API_KEY)")
    parser.add_argument("--backfill-demo", type=int, default=0, metavar="N",
                        help="Dry-run only: store demo KPI history for N past periods first")
    parser.add_argument("--no-history", action="store_true",  help="Do not save this run to the KPI history")
    args = parser.parse_args()

    cfg = load_config(args.config)
    today       = date.today()
    period_days = cfg["reporting"]["period_days"]
    period_from = today - timedelta(days=period_days)
    projects    = cfg["jira"]["projects"]

    if args.dry_run:
        print("Running in DRY-RUN mode — using demo Jira data.")
        if args.backfill_demo:
            backfill_demo_history(cfg, args.backfill_demo, today)
        issues = mock_issues(projects, today)
    else:
        if args.backfill_demo:
            parser.error("--backfill-demo only works with --dry-run")
        print(f"Connecting to Jira at {cfg['jira']['base_url']} ...")
        issues = fetch_issues(cfg, period_from)
        print(f"Found {len(issues)} issues.")
        if not issues:
            # An empty report would read as "all clear" and store a zero snapshot in the history
            sys.exit(f"No issues found in projects {', '.join(projects)}. Check the project keys in the config "
                     f"and that the tickets were imported.")

    kpis = calculate_kpis(issues, cfg, today, period_from)
    if not args.no_history:
        history.save_snapshot(cfg["reporting"]["history_db"], kpis)
    hist = load_trend_history(cfg)

    notes = commentary.rule_based(kpis, cfg, hist)
    if args.ai_commentary:
        notes = commentary.ai_commentary(kpis, cfg, hist, notes)

    print("\n── KPI Summary ──────────────────────────────────────────────")
    print(f"  Tickets in scope       : {kpis['total']}")
    print(f"  Delivered this period  : {kpis['delivered']}")
    print(f"  Open / Overdue         : {kpis['open']} / {kpis['overdue']}")
    print(f"  On-Time Delivery Rate  : {_pct(kpis['on_time_delivery_rate'])}  ({kpis['rag']['on_time_delivery_rate']})")
    print(f"  SLA Met Rate           : {_pct(kpis['sla_met_rate'])}  ({kpis['rag']['sla_met_rate']})")
    print(f"  Critical Bugs Open     : {kpis['critical_bugs_open']}")
    print("─────────────────────────────────────────────────────────────")
    for line in notes:
        print(f"  • {line}")
    print()

    output_dir  = cfg["reporting"]["output_dir"]
    output_file = args.output or os.path.join(output_dir, f"governance_status_report_{today.isoformat()}.xlsx")
    write_report(issues, kpis, cfg, hist, notes, output_file)

    if args.pdf:
        from steering_pdf import build_pdf
        pdf_path = os.path.join(output_dir, f"steering_report_{today.isoformat()}.pdf")
        build_pdf(kpis, cfg, hist, notes, pdf_path)
        print(f"Steering one-pager saved: {pdf_path}")


if __name__ == "__main__":
    main()

"""
IT Governance — Jira Status Reporter
=====================================
Connects to Jira, pulls ticket data for configured projects,
calculates KPI summaries, and writes a formatted Excel status report.

Usage:
    python jira_status_reporter.py
    python jira_status_reporter.py --config path/to/config.yaml
    python jira_status_reporter.py --dry-run   # Uses mock data (no Jira needed)
"""

import argparse
import os
import sys
from datetime import datetime, timedelta, date
from pathlib import Path

# ── Optional deps — install with: pip install requests openpyxl pyyaml ──────
try:
    import requests
    import yaml
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError as e:
    print(f"Missing dependency: {e}")
    print("Run:  pip install requests openpyxl pyyaml")
    sys.exit(1)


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


# ─────────────────────────────────────────────────────────────────────────────
# JIRA CLIENT
# ─────────────────────────────────────────────────────────────────────────────

class JiraClient:
    """Thin wrapper around the Jira REST API v3."""

    def __init__(self, base_url: str, email: str, token: str):
        self.base = base_url.rstrip("/")
        self.auth = (email, token)
        self.headers = {"Accept": "application/json"}

    def _get(self, endpoint: str, params: dict = None) -> dict:
        url = f"{self.base}/rest/api/3/{endpoint}"
        resp = requests.get(url, auth=self.auth, headers=self.headers, params=params)
        resp.raise_for_status()
        return resp.json()

    def search_issues(self, jql: str, fields: list, max_results: int = 200) -> list:
        """Run a JQL query and return all matching issues."""
        all_issues = []
        start = 0
        while True:
            data = self._get("search", params={
                "jql": jql,
                "fields": ",".join(fields),
                "maxResults": max_results,
                "startAt": start,
            })
            all_issues.extend(data["issues"])
            start += len(data["issues"])
            if start >= data["total"]:
                break
        return all_issues

    def get_project_summary(self, project_key: str) -> dict:
        return self._get(f"project/{project_key}")


# ─────────────────────────────────────────────────────────────────────────────
# MOCK DATA (used with --dry-run)
# ─────────────────────────────────────────────────────────────────────────────

def mock_issues(projects: list, period_days: int) -> list:
    """Returns realistic fake Jira issues for testing without a real Jira."""
    today = date.today()
    issues = []
    templates = [
        ("Cloud infra design review",        "CLOUD", "Story",    "Done",       "High",     -5,  -2),
        ("Vendor RFP documentation",          "CLOUD", "Task",     "In Progress","Medium",   -10,  3),
        ("CI/CD pipeline setup",              "CLOUD", "Task",     "In Progress","High",     -8,   5),
        ("Payment API integration",           "PAY",   "Story",    "Done",       "Critical", -12, -1),
        ("PCI-DSS gap assessment",            "PAY",   "Task",     "In Review",  "High",     -7,   2),
        ("Microservice containerisation",     "PAY",   "Story",    "In Progress","Medium",   -6,   8),
        ("ERP data migration design",         "ERP",   "Task",     "To Do",      "High",     -3,  14),
        ("ERP UAT test scripts",              "ERP",   "Task",     "To Do",      "Medium",   -2,  20),
        ("Security pen-test findings",        "CLOUD", "Bug",      "Done",       "Critical", -14, -3),
        ("Load testing environment setup",    "PAY",   "Task",     "Done",       "Medium",   -9,  -4),
        ("GDPR data mapping update",          "ERP",   "Task",     "In Progress","High",     -4,   6),
        ("Runbook for cloud failover",        "CLOUD", "Task",     "Done",       "Low",      -6,  -1),
        ("API gateway configuration",         "PAY",   "Story",    "Done",       "High",     -11, -2),
        ("ERP cutover plan draft",            "ERP",   "Task",     "To Do",      "Medium",   -1,  30),
        ("Stakeholder comms pack",            "CLOUD", "Task",     "Done",       "Low",      -13, -5),
    ]
    for i, (summary, proj, itype, status, priority, start_offset, due_offset) in enumerate(templates):
        if proj not in projects:
            continue
        due = today + timedelta(days=due_offset)
        planned_end = today + timedelta(days=due_offset)
        resolved = (today + timedelta(days=due_offset - 1)).isoformat() if status == "Done" else None
        is_overdue = (status != "Done") and (planned_end < today)
        issues.append({
            "id": f"10{i:03d}",
            "key": f"{proj}-{100 + i}",
            "fields": {
                "summary": summary,
                "issuetype": {"name": itype},
                "status": {"name": status},
                "priority": {"name": priority},
                "assignee": {"displayName": f"Engineer {i % 4 + 1}"},
                "project": {"key": proj, "name": proj},
                "duedate": due.isoformat(),
                "resolutiondate": resolved,
                "created": (today + timedelta(days=start_offset)).isoformat(),
                "_overdue": is_overdue,
            }
        })
    return issues


# ─────────────────────────────────────────────────────────────────────────────
# KPI CALCULATIONS
# ─────────────────────────────────────────────────────────────────────────────

def calculate_kpis(issues: list, cfg: dict) -> dict:
    """Derive all KPI values from raw Jira issues."""
    kpi_cfg       = cfg["kpis"]
    done_statuses = {s.lower() for s in kpi_cfg["done_statuses"]}
    ip_statuses   = {s.lower() for s in kpi_cfg["in_progress_statuses"]}
    high_prio     = {p.lower() for p in kpi_cfg["high_priority_labels"]}
    today         = date.today()

    total          = len(issues)
    done           = [i for i in issues if i["fields"]["status"]["name"].lower() in done_statuses]
    in_progress    = [i for i in issues if i["fields"]["status"]["name"].lower() in ip_statuses]
    to_do          = [i for i in issues if i["fields"]["status"]["name"].lower() not in done_statuses | ip_statuses]

    def is_overdue(issue):
        # Support both real Jira data and mock data
        if issue["fields"].get("_overdue"):
            return True
        due_str = issue["fields"].get(kpi_cfg.get("due_date_field", "duedate"))
        if not due_str:
            return False
        try:
            due = date.fromisoformat(due_str[:10])
            return due < today and issue["fields"]["status"]["name"].lower() not in done_statuses
        except ValueError:
            return False

    overdue = [i for i in issues if is_overdue(i)]

    on_time_done = [
        i for i in done
        if not is_overdue(i)
    ]
    on_time_rate = round(len(on_time_done) / len(done) * 100, 1) if done else 0

    # SLA: treat "Done" issues as resolved-within-SLA (real impl would check resolution time)
    sla_rate = round(len(done) / total * 100, 1) if total else 0

    # Defects / bugs
    critical_bugs = [
        i for i in issues
        if i["fields"]["issuetype"]["name"].lower() in ("bug", "defect")
        and i["fields"]["priority"]["name"].lower() in high_prio
        and i["fields"]["status"]["name"].lower() not in done_statuses
    ]

    # High-priority open items
    high_open = [
        i for i in issues
        if i["fields"]["priority"]["name"].lower() in high_prio
        and i["fields"]["status"]["name"].lower() not in done_statuses
    ]

    # By project
    by_project = {}
    for iss in issues:
        pk = iss["fields"]["project"]["key"]
        if pk not in by_project:
            by_project[pk] = {"total": 0, "done": 0, "overdue": 0, "in_progress": 0}
        by_project[pk]["total"] += 1
        if iss["fields"]["status"]["name"].lower() in done_statuses:
            by_project[pk]["done"] += 1
        if iss["fields"]["status"]["name"].lower() in ip_statuses:
            by_project[pk]["in_progress"] += 1
        if is_overdue(iss):
            by_project[pk]["overdue"] += 1

    return {
        "total_issues":          total,
        "done_count":            len(done),
        "in_progress_count":     len(in_progress),
        "todo_count":            len(to_do),
        "overdue_count":         len(overdue),
        "on_time_delivery_rate": on_time_rate,
        "sla_resolution_rate":   sla_rate,
        "critical_bugs_open":    len(critical_bugs),
        "high_priority_open":    len(high_open),
        "by_project":            by_project,
        "overdue_issues":        overdue,
        "critical_bug_list":     critical_bugs,
    }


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

def _rag(value, target, higher_is_better=True):
    """Return (bg, fg) fill/font colors based on RAG logic."""
    try:
        v = float(str(value).replace("%", ""))
        t = float(str(target).replace("%", ""))
    except (ValueError, TypeError):
        return WHITE, "404040"
    if higher_is_better:
        if v >= t:           return GREEN_BG, GREEN_FG
        elif v >= t * 0.9:   return AMBER_BG, AMBER_FG
        else:                return RED_BG,   RED_FG
    else:
        if v <= t:           return GREEN_BG, GREEN_FG
        elif v <= t * 1.1:   return AMBER_BG, AMBER_FG
        else:                return RED_BG,   RED_FG

def write_report(issues: list, kpis: dict, cfg: dict, output_path: str):
    """Build and save the Excel status report."""
    wb = Workbook()
    period_days = cfg["reporting"]["period_days"]
    today       = date.today()
    period_from = today - timedelta(days=period_days)

    # ── Sheet 1: Executive Summary ─────────────────────────────────────────
    ws = wb.active
    ws.title = "Executive Summary"
    ws.sheet_view.showGridLines = False

    def cell(r, c, value="", bold=False, size=10, color="404040",
             bg=WHITE, align="left", border=True):
        cl = ws.cell(row=r, column=c, value=value)
        cl.font = _font(size=size, bold=bold, color=color)
        cl.fill = _fill(bg)
        cl.alignment = _center() if align == "center" else _left()
        if border:
            cl.border = _border()
        return cl

    # Title
    ws.row_dimensions[1].height = 40
    ws.merge_cells("A1:H1")
    c = ws.cell(row=1, column=1, value="IT Governance — Project Status Report")
    c.font = Font(name="Arial", size=18, bold=True, color=WHITE)
    c.fill = _fill(NAVY)
    c.alignment = _center()

    # Meta
    ws.merge_cells("A2:D2")
    ws.merge_cells("E2:H2")
    ws.cell(row=2, column=1, value=f"Reporting Period: {period_from} to {today}").font = _font(size=10, bold=True)
    ws.cell(row=2, column=5, value=f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}").font = _font(size=10)
    for c_idx in [1, 5]:
        ws.cell(row=2, column=c_idx).fill = _fill(LBLUE)
        ws.cell(row=2, column=c_idx).alignment = _center()
    ws.row_dimensions[2].height = 22

    # KPI cards header
    ws.row_dimensions[4].height = 24
    ws.merge_cells("A4:H4")
    ch = ws.cell(row=4, column=1, value="KEY PERFORMANCE INDICATORS")
    ch.font = _font(size=11, bold=True, color=WHITE)
    ch.fill = _fill(BLUE)
    ch.alignment = _center()

    kpi_targets = cfg["kpis"]
    kpi_rows = [
        ("On-Time Delivery Rate",      f"{kpis['on_time_delivery_rate']}%",
         f"{kpi_targets['on_time_delivery_target']}%",     True),
        ("SLA Resolution Rate",        f"{kpis['sla_resolution_rate']}%",
         f"{kpi_targets['sla_resolution_target']}%",       True),
        ("Critical Bugs Open",         kpis["critical_bugs_open"],
         kpi_targets["critical_defects_target"],           False),
        ("Deliverables Overdue",       kpis["overdue_count"],      0,     False),
        ("Total Tickets in Scope",     kpis["total_issues"],        "",    None),
        ("Tickets Done This Period",   kpis["done_count"],          "",    None),
        ("Tickets In Progress",        kpis["in_progress_count"],   "",    None),
        ("High Priority Open Items",   kpis["high_priority_open"],  "",    None),
    ]

    header_row_idx = 5
    ws.row_dimensions[header_row_idx].height = 20
    for c_idx, label in enumerate(["KPI Metric", "Actual", "Target", "Status"], 1):
        cl = ws.cell(row=header_row_idx, column=c_idx, value=label)
        cl.font = _font(bold=True, color=WHITE)
        cl.fill = _fill(NAVY)
        cl.alignment = _center()
        cl.border = _border()

    for i, (metric, actual, target, higher_is_better) in enumerate(kpi_rows):
        r = header_row_idx + 1 + i
        ws.row_dimensions[r].height = 22
        alt_bg = GRAY if i % 2 else WHITE

        cell(r, 1, metric, bg=alt_bg)
        cell(r, 2, actual, bg=alt_bg, align="center")
        cell(r, 3, target if target != "" else "—", bg=alt_bg, align="center")

        # RAG cell
        if higher_is_better is not None and target != "":
            bg, fg = _rag(actual, target, higher_is_better)
            rag_label = "✔ On Track" if bg == GREEN_BG else ("⚠ At Risk" if bg == AMBER_BG else "✘ Off Track")
        else:
            bg, fg, rag_label = alt_bg, "404040", "—"

        cl = ws.cell(row=r, column=4, value=rag_label)
        cl.font = _font(bold=True, color=fg)
        cl.fill = _fill(bg)
        cl.alignment = _center()
        cl.border = _border()

    # Per-project breakdown
    proj_start = header_row_idx + len(kpi_rows) + 3
    ws.merge_cells(start_row=proj_start, start_column=1, end_row=proj_start, end_column=8)
    ph = ws.cell(row=proj_start, column=1, value="PROJECT BREAKDOWN")
    ph.font = _font(size=11, bold=True, color=WHITE)
    ph.fill = _fill(BLUE)
    ph.alignment = _center()
    ws.row_dimensions[proj_start].height = 24

    proj_hdr = proj_start + 1
    ws.row_dimensions[proj_hdr].height = 20
    for c_idx, label in enumerate(["Project", "Total", "Done", "In Progress", "Overdue", "% Complete"], 1):
        cl = ws.cell(row=proj_hdr, column=c_idx, value=label)
        cl.font = _font(bold=True, color=WHITE)
        cl.fill = _fill(NAVY)
        cl.alignment = _center()
        cl.border = _border()

    for i, (proj, stats) in enumerate(kpis["by_project"].items()):
        r = proj_hdr + 1 + i
        ws.row_dimensions[r].height = 22
        pct = round(stats["done"] / stats["total"] * 100, 1) if stats["total"] else 0
        rag_bg, _ = _rag(pct, 70, higher_is_better=True)

        alt_bg = GRAY if i % 2 else WHITE
        for c_idx, val in enumerate([proj, stats["total"], stats["done"],
                                     stats["in_progress"], stats["overdue"], f"{pct}%"], 1):
            cl = ws.cell(row=r, column=c_idx, value=val)
            cl.font = _font()
            cl.fill = _fill(alt_bg if c_idx != 6 else rag_bg)
            cl.alignment = _center() if c_idx != 1 else _left()
            cl.border = _border()

    # Column widths
    for col, w in zip("ABCDEFGH", [35, 12, 12, 15, 12, 14, 14, 14]):
        ws.column_dimensions[col].width = w

    # ── Sheet 2: Issue Detail ──────────────────────────────────────────────
    ws2 = wb.create_sheet("Issue Detail")
    ws2.sheet_view.showGridLines = False

    ws2.merge_cells("A1:G1")
    ws2.row_dimensions[1].height = 34
    c = ws2.cell(row=1, column=1, value="IT Governance — Full Issue List")
    c.font = Font(name="Arial", size=14, bold=True, color=WHITE)
    c.fill = _fill(NAVY)
    c.alignment = _center()

    detail_headers = ["Issue Key", "Project", "Type", "Summary", "Status", "Priority", "Due Date"]
    ws2.row_dimensions[2].height = 20
    for c_idx, label in enumerate(detail_headers, 1):
        cl = ws2.cell(row=2, column=c_idx, value=label)
        cl.font = _font(bold=True, color=WHITE)
        cl.fill = _fill(BLUE)
        cl.alignment = _center()
        cl.border = _border()

    done_set = {s.lower() for s in cfg["kpis"]["done_statuses"]}
    status_colors = {
        "done": (GREEN_BG, GREEN_FG), "closed": (GREEN_BG, GREEN_FG),
        "resolved": (GREEN_BG, GREEN_FG),
        "in progress": (LBLUE, "1F497D"), "in review": (LBLUE, "1F497D"),
        "in testing": (LBLUE, "1F497D"),
        "to do": (GRAY, "404040"),
    }
    prio_colors = {
        "critical": (RED_BG, RED_FG), "high": (AMBER_BG, AMBER_FG),
        "medium": (WHITE, "404040"), "low": (GREEN_BG, GREEN_FG),
    }

    for i, iss in enumerate(issues):
        r = i + 3
        ws2.row_dimensions[r].height = 20
        f = iss["fields"]
        status_str = f["status"]["name"]
        prio_str   = f.get("priority", {}).get("name", "Medium")
        due_str    = f.get(cfg["kpis"].get("due_date_field", "duedate"), "")

        row_vals = [
            iss["key"],
            f["project"]["key"],
            f["issuetype"]["name"],
            f["summary"],
            status_str,
            prio_str,
            due_str or "",
        ]
        for c_idx, val in enumerate(row_vals, 1):
            cl = ws2.cell(row=r, column=c_idx, value=val)
            cl.font = _font()
            cl.fill = _fill(GRAY if i % 2 else WHITE)
            cl.alignment = _left() if c_idx == 4 else _center()
            cl.border = _border()

        # Status colour
        s_bg, s_fg = status_colors.get(status_str.lower(), (WHITE, "404040"))
        ws2.cell(row=r, column=5).fill = _fill(s_bg)
        ws2.cell(row=r, column=5).font = _font(bold=True, color=s_fg)

        # Priority colour
        p_bg, p_fg = prio_colors.get(prio_str.lower(), (WHITE, "404040"))
        ws2.cell(row=r, column=6).fill = _fill(p_bg)
        ws2.cell(row=r, column=6).font = _font(bold=True, color=p_fg)

    for col, w in zip("ABCDEFG", [14, 10, 14, 48, 16, 12, 14]):
        ws2.column_dimensions[col].width = w

    # ── Sheet 3: Overdue Items ─────────────────────────────────────────────
    ws3 = wb.create_sheet("Overdue Items")
    ws3.sheet_view.showGridLines = False

    ws3.merge_cells("A1:G1")
    ws3.row_dimensions[1].height = 34
    c = ws3.cell(row=1, column=1, value=f"⚠  Overdue Items — {len(kpis['overdue_issues'])} item(s) require attention")
    c.font = Font(name="Arial", size=13, bold=True, color=WHITE)
    c.fill = _fill("C00000")
    c.alignment = _center()

    ov_headers = ["Issue Key", "Project", "Summary", "Owner", "Due Date", "Days Overdue", "Priority"]
    ws3.row_dimensions[2].height = 20
    for c_idx, label in enumerate(ov_headers, 1):
        cl = ws3.cell(row=2, column=c_idx, value=label)
        cl.font = _font(bold=True, color=WHITE)
        cl.fill = _fill(NAVY)
        cl.alignment = _center()
        cl.border = _border()

    for i, iss in enumerate(kpis["overdue_issues"]):
        r = i + 3
        ws3.row_dimensions[r].height = 22
        f = iss["fields"]
        due_str    = f.get(cfg["kpis"].get("due_date_field", "duedate"), "")
        try:
            days_over = (today - date.fromisoformat(due_str[:10])).days if due_str else "—"
        except ValueError:
            days_over = "—"

        owner = f.get("assignee", {})
        owner = owner.get("displayName", "Unassigned") if owner else "Unassigned"

        for c_idx, val in enumerate([
            iss["key"], f["project"]["key"], f["summary"],
            owner, due_str or "—", days_over,
            f.get("priority", {}).get("name", "—")
        ], 1):
            cl = ws3.cell(row=r, column=c_idx, value=val)
            cl.font = _font()
            cl.fill = _fill(RED_BG if i % 2 == 0 else "FFD7CC")
            cl.alignment = _left() if c_idx == 3 else _center()
            cl.border = _border()

    for col, w in zip("ABCDEFG", [14, 10, 44, 22, 14, 14, 12]):
        ws3.column_dimensions[col].width = w

    # ── Save ──────────────────────────────────────────────────────────────
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Report saved: {output_path}")
    return output_path


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="IT Governance Jira Status Reporter")
    parser.add_argument("--config",   default="config.yaml",   help="Path to config.yaml")
    parser.add_argument("--dry-run",  action="store_true",     help="Use mock data (no Jira connection)")
    parser.add_argument("--output",   default="",              help="Override output file path")
    args = parser.parse_args()

    cfg = load_config(args.config)

    today       = date.today()
    period_days = cfg["reporting"]["period_days"]
    period_from = today - timedelta(days=period_days)
    projects    = cfg["jira"]["projects"]

    if args.dry_run:
        print("Running in DRY-RUN mode — using mock Jira data.")
        issues = mock_issues(projects, period_days)
    else:
        print(f"Connecting to Jira at {cfg['jira']['base_url']} ...")
        client = JiraClient(
            cfg["jira"]["base_url"],
            cfg["jira"]["email"],
            cfg["jira"]["api_token"],
        )

        project_filter = " OR ".join(f'project = "{p}"' for p in projects)
        jql = (
            f"({project_filter}) "
            f"AND updated >= '{period_from.isoformat()}' "
            f"ORDER BY updated DESC"
        )

        fields = [
            "summary", "status", "issuetype", "priority",
            "assignee", "project", cfg["kpis"].get("due_date_field", "duedate"),
            "resolutiondate", "created"
        ]

        print(f"Fetching issues for: {', '.join(projects)} ...")
        issues = client.search_issues(jql, fields)
        print(f"Found {len(issues)} issues.")

    kpis = calculate_kpis(issues, cfg)

    print("\n── KPI Summary ──────────────────────────────────────────────")
    print(f"  Total issues in scope  : {kpis['total_issues']}")
    print(f"  Done                   : {kpis['done_count']}")
    print(f"  In Progress            : {kpis['in_progress_count']}")
    print(f"  Overdue                : {kpis['overdue_count']}")
    print(f"  On-Time Delivery Rate  : {kpis['on_time_delivery_rate']}%")
    print(f"  SLA Resolution Rate    : {kpis['sla_resolution_rate']}%")
    print(f"  Critical Bugs Open     : {kpis['critical_bugs_open']}")
    print("─────────────────────────────────────────────────────────────\n")

    output_dir  = cfg["reporting"]["output_dir"]
    output_file = args.output or os.path.join(
        output_dir,
        f"governance_status_report_{today.isoformat()}.xlsx"
    )

    write_report(issues, kpis, cfg, output_file)


if __name__ == "__main__":
    main()

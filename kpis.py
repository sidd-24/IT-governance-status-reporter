"""
KPI calculations for the status report. Works on Jira issue dicts
({"key": ..., "fields": {...}}) as returned by the Jira REST API.

On-time delivery   share of tickets resolved in the period that were resolved
                   on or before their due date (tickets with a due date only)
SLA met            share of tickets resolved in the period whose resolution time
                   (created -> resolved) was within the target for their priority
Overdue            open tickets whose due date has passed
"""
from datetime import date, datetime

DEFAULT_PRIORITY = "Medium"


def _parse_date(value) -> date | None:
    if not value:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return date.fromisoformat(str(value)[:10])


def _parse_datetime(value) -> datetime | None:
    if not value:
        return None
    text = str(value).replace("Z", "+00:00")
    # Jira sends offsets like +0200; Python wants +02:00
    if len(text) > 5 and text[-5] in "+-" and text[-4:].isdigit():
        text = text[:-2] + ":" + text[-2:]
    parsed = datetime.fromisoformat(text)
    return parsed.replace(tzinfo=None)


def field_name(issue: dict, field: str, default=None):
    """Name of a Jira object field such as status or priority; default if missing or null."""
    value = issue["fields"].get(field)
    return value.get("name", default) if isinstance(value, dict) else default


def priority(issue: dict) -> str:
    return field_name(issue, "priority", DEFAULT_PRIORITY) or DEFAULT_PRIORITY


def sla_days_for(issue: dict, sla_days: dict) -> float:
    return float(sla_days.get(priority(issue), sla_days.get(DEFAULT_PRIORITY, 14)))


def rag(value, target, higher_is_better=True, amber_band=0.1) -> str:
    """Green / Amber / Red against a target; Amber within amber_band (10%) of it."""
    if value is None or target is None:
        return "N/A"
    if higher_is_better:
        return "Green" if value >= target else "Amber" if value >= target * (1 - amber_band) else "Red"
    return "Green" if value <= target else "Amber" if value <= target * (1 + amber_band) or value <= target + 1 else "Red"


def calculate_kpis(issues: list, cfg: dict, today: date, period_from: date) -> dict:
    """KPIs over the reporting period [period_from, today], overall and per project."""
    k = cfg["kpis"]
    done_statuses = {s.lower() for s in k["done_statuses"]}
    ip_statuses = {s.lower() for s in k["in_progress_statuses"]}
    high_prio = {p.lower() for p in k["high_priority_labels"]}
    due_field = k.get("due_date_field", "duedate")
    sla_days = k["sla_days_by_priority"]

    def status(i):
        return (field_name(i, "status", "") or "").lower()

    def is_done(i):
        return status(i) in done_statuses

    def due(i):
        return _parse_date(i["fields"].get(due_field))

    def resolved(i):
        return _parse_datetime(i["fields"].get("resolutiondate"))

    def is_overdue(i):
        return not is_done(i) and due(i) is not None and due(i) < today

    def resolved_in_period(i):
        r = resolved(i)
        return is_done(i) and r is not None and period_from <= r.date() <= today

    def summarise(items):
        delivered = [i for i in items if resolved_in_period(i)]
        with_due = [i for i in delivered if due(i)]
        on_time = [i for i in with_due if resolved(i).date() <= due(i)]
        within_sla = [i for i in delivered
                      if (resolved(i) - _parse_datetime(i["fields"]["created"])).total_seconds() / 86400
                      <= sla_days_for(i, sla_days)]
        open_items = [i for i in items if not is_done(i)]
        cycle = [(resolved(i) - _parse_datetime(i["fields"]["created"])).total_seconds() / 86400 for i in delivered]
        return {
            "total": len(items),
            "done": sum(1 for i in items if is_done(i)),
            "delivered": len(delivered),
            "in_progress": sum(1 for i in items if status(i) in ip_statuses),
            "open": len(open_items),
            "overdue": sum(1 for i in items if is_overdue(i)),
            "on_time_delivery_rate": round(100 * len(on_time) / len(with_due), 1) if with_due else None,
            "sla_met_rate": round(100 * len(within_sla) / len(delivered), 1) if delivered else None,
            "avg_cycle_time_days": round(sum(cycle) / len(cycle), 1) if cycle else None,
            "critical_bugs_open": sum(1 for i in open_items
                                      if (field_name(i, "issuetype", "") or "").lower() in ("bug", "defect")
                                      and priority(i).lower() in high_prio),
            "high_priority_open": sum(1 for i in open_items if priority(i).lower() in high_prio),
            "missing_priority": sum(1 for i in items if not i["fields"].get("priority")),
        }

    overall = summarise(issues)
    projects = sorted({i["fields"]["project"]["key"] for i in issues})
    by_project = {p: summarise([i for i in issues if i["fields"]["project"]["key"] == p]) for p in projects}

    overdue = sorted([i for i in issues if is_overdue(i)], key=due)
    return {
        **overall,
        "period_from": period_from,
        "period_to": today,
        "by_project": by_project,
        "overdue_issues": overdue,
        "days_overdue": {i["key"]: (today - due(i)).days for i in overdue},
        "rag": {
            "on_time_delivery_rate": rag(overall["on_time_delivery_rate"], k["on_time_delivery_target"]),
            "sla_met_rate": rag(overall["sla_met_rate"], k["sla_resolution_target"]),
            "critical_bugs_open": rag(overall["critical_bugs_open"], k["critical_defects_target"], higher_is_better=False),
            "overdue": rag(overall["overdue"], 0, higher_is_better=False),
        },
    }

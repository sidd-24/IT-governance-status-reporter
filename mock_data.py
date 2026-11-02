"""
Realistic demo tickets for --dry-run, generated for any "as of" date.

Delivery performance drifts over time (PAY slips, CLOUD improves), so
reports built for successive dates show a trend. The same seed, anchor and
date always give the same tickets.
"""
import random
from datetime import date, datetime, time, timedelta

SUMMARIES = {
    "CLOUD": ["Cloud infra design review", "CI/CD pipeline hardening", "Kubernetes upgrade", "Runbook for cloud failover",
              "Cost optimisation of compute", "Terraform module refactor", "Observability dashboards", "Security pen-test findings"],
    "PAY": ["Payment API integration", "PCI-DSS gap assessment", "Refund flow defect", "3-D Secure 2 rollout",
            "Microservice containerisation", "Load testing environment", "Fraud rules tuning", "API gateway configuration"],
    "ERP": ["ERP data migration design", "ERP UAT test scripts", "GDPR data mapping update", "ERP cutover plan",
            "Finance month-end job fix", "Authorization role redesign", "Master data cleansing", "Interface monitoring"],
}
PRIORITIES = ["Critical", "High", "Medium", "Low"]
TYPES = ["Story", "Task", "Bug"]
TARGET_DAYS = {"Critical": 2, "High": 5, "Medium": 10, "Low": 20}

# Extra days each project needs, depending on how many weeks before the anchor
# date a ticket was created. PAY gets worse over time, CLOUD gets better.
def _lateness(project: str, created: date, anchor: date) -> float:
    weeks_ago = (anchor - created).days / 7
    return {"CLOUD": min(8.0, 0.7 * weeks_ago), "PAY": max(0.0, 8 - 0.7 * weeks_ago), "ERP": 3.0}.get(project, 2.0)


def mock_issues(projects: list, as_of: date, days_back: int = 90, seed: int = 11, anchor: date | None = None) -> list:
    """
    Tickets as they looked on `as_of`. All tickets are generated relative to
    `anchor` (default: today), so reports for earlier dates see the same
    tickets at an earlier stage, which is what makes history backfills consistent.
    """
    anchor = anchor or date.today()
    issues = []
    for project in projects:
        rng = random.Random(f"{seed}-{project}")
        for n in range(150):
            created = anchor - timedelta(days=rng.randint(0, 160))
            if created > as_of or created < as_of - timedelta(days=days_back):
                continue
            prio = rng.choices(PRIORITIES, weights=(1, 3, 5, 2))[0] if rng.random() > 0.05 else None
            target = TARGET_DAYS[prio or "Medium"]
            due = created + timedelta(days=target + rng.randint(0, 3)) if rng.random() > 0.1 else None
            duration = max(0.3, rng.gauss(target * 0.7 + _lateness(project, created, anchor), target * 0.3))
            resolved_at = datetime.combine(created, time(9)) + timedelta(days=duration)
            done = resolved_at.date() <= as_of
            status = "Done" if done else rng.choice(["To Do", "In Progress", "In Review"])
            issues.append({
                "key": f"{project}-{100 + n}",
                "fields": {
                    "summary": rng.choice(SUMMARIES.get(project, ["Work item"])),
                    "issuetype": {"name": rng.choices(TYPES, weights=(3, 4, 3))[0]},
                    "status": {"name": status},
                    "priority": {"name": prio} if prio else None,
                    "assignee": {"displayName": f"Engineer {rng.randint(1, 6)}"},
                    "project": {"key": project, "name": project},
                    "duedate": due.isoformat() if due else None,
                    "resolutiondate": resolved_at.isoformat(timespec="seconds") if done else None,
                    "created": datetime.combine(created, time(9)).isoformat(timespec="seconds"),
                },
            })
    return issues

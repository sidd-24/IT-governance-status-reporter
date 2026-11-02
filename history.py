"""
KPI history: every report run stores one snapshot per project (and an
"ALL" row for the portfolio) in SQLite, so the next report can show how
delivery is trending instead of a single point in time.
"""
import sqlite3
from pathlib import Path

METRICS = ["on_time_delivery_rate", "sla_met_rate", "overdue", "open", "delivered",
           "critical_bugs_open", "high_priority_open", "avg_cycle_time_days"]


def _connect(path: str) -> sqlite3.Connection:
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(path)
    connection.execute(f"""
        CREATE TABLE IF NOT EXISTS kpi_snapshots (
            report_date TEXT NOT NULL,
            project     TEXT NOT NULL,
            period_from TEXT NOT NULL,
            {", ".join(f"{m} REAL" for m in METRICS)},
            PRIMARY KEY (report_date, project)
        )""")
    return connection


def save_snapshot(path: str, kpis: dict) -> None:
    """Stores (or replaces) today's snapshot, so re-running a report on the same day does not duplicate it."""
    rows = [("ALL", kpis)] + list(kpis["by_project"].items())
    with _connect(path) as connection:
        connection.executemany(
            f"INSERT OR REPLACE INTO kpi_snapshots VALUES (?, ?, ?, {', '.join('?' for _ in METRICS)})",
            [(kpis["period_to"].isoformat(), project, kpis["period_from"].isoformat(), *[values.get(m) for m in METRICS])
             for project, values in rows],
        )


def load_history(path: str, project: str = "ALL", limit: int = 12) -> list[dict]:
    """The most recent `limit` snapshots for a project, oldest first."""
    if not Path(path).exists():
        return []
    with _connect(path) as connection:
        connection.row_factory = sqlite3.Row
        rows = connection.execute(
            "SELECT * FROM kpi_snapshots WHERE project = ? ORDER BY report_date DESC LIMIT ?", [project, limit]
        ).fetchall()
    return [dict(r) for r in reversed(rows)]


def projects_in_history(path: str) -> list[str]:
    if not Path(path).exists():
        return []
    with _connect(path) as connection:
        return [r[0] for r in connection.execute("SELECT DISTINCT project FROM kpi_snapshots WHERE project != 'ALL' ORDER BY project")]


def change(history: list[dict], metric: str):
    """(latest, previous) values of a metric, or None where unavailable."""
    values = [h[metric] for h in history if h.get(metric) is not None]
    latest = values[-1] if values else None
    previous = values[-2] if len(values) > 1 else None
    return latest, previous

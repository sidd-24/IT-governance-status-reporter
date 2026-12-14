"""Tests with handcrafted issues and demo data. No Jira or network access needed."""
from datetime import date, timedelta

import pytest
import requests

import commentary
import history
import jira_status_reporter as reporter
from jira_client import JiraClient
from kpis import calculate_kpis, rag
from mock_data import mock_issues
from steering_pdf import build_pdf

TODAY = date(2026, 6, 15)
PERIOD_FROM = TODAY - timedelta(days=14)


@pytest.fixture
def cfg(tmp_path):
    cfg = reporter.load_config("config.yaml")
    cfg["reporting"]["history_db"] = str(tmp_path / "history.sqlite")
    cfg["reporting"]["output_dir"] = str(tmp_path)
    return cfg


def issue(key, status="Done", priority="Medium", created=-10, resolved=-2, due=0, project="CLOUD", itype="Task"):
    def day(offset):
        return None if offset is None else (TODAY + timedelta(days=offset)).isoformat()
    return {"key": key, "fields": {
        "summary": f"Work {key}", "status": {"name": status}, "issuetype": {"name": itype},
        "priority": {"name": priority} if priority else None, "assignee": None,
        "project": {"key": project}, "created": day(created) + "T09:00:00.000+0200",
        "resolutiondate": (day(resolved) + "T10:00:00.000+0200") if status == "Done" and resolved is not None else None,
        "duedate": day(due),
    }}


# ─── KPIs ──────────────────────────────────────────────────────────────────────

def test_late_delivery_counts_against_on_time(cfg):
    issues = [issue("A", resolved=-5, due=-3),     # on time
              issue("B", resolved=-1, due=-4)]     # resolved 3 days after the due date
    k = calculate_kpis(issues, cfg, TODAY, PERIOD_FROM)
    assert k["on_time_delivery_rate"] == 50.0      # the old formula reported 100% for any Done ticket


def test_sla_uses_priority_targets(cfg):
    issues = [issue("A", priority="Critical", created=-5, resolved=-1),   # 4 days > 2-day SLA
              issue("B", priority="Low", created=-15, resolved=-1)]       # 14 days < 20-day SLA
    k = calculate_kpis(issues, cfg, TODAY, PERIOD_FROM)
    assert k["sla_met_rate"] == 50.0                                      # old "SLA" was simply done/total


def test_missing_priority_is_treated_as_medium_not_a_crash(cfg):
    k = calculate_kpis([issue("A", priority=None, created=-9, resolved=-1)], cfg, TODAY, PERIOD_FROM)
    assert k["missing_priority"] == 1 and k["sla_met_rate"] == 100.0      # 8 days <= Medium 10


def test_overdue_and_scope(cfg):
    issues = [issue("A", status="In Progress", due=-3), issue("B", status="To Do", due=5),
              issue("C", resolved=-40, created=-50, due=-35)]            # resolved before the period
    k = calculate_kpis(issues, cfg, TODAY, PERIOD_FROM)
    assert k["overdue"] == 1 and k["days_overdue"] == {"A": 3}
    assert k["delivered"] == 0 and k["on_time_delivery_rate"] is None
    assert k["rag"]["overdue"] == "Amber"          # 1 overdue vs target 0; 2+ is Red


def test_critical_bug_and_per_project(cfg):
    issues = [issue("A", status="To Do", priority="Critical", itype="Bug", project="PAY"), issue("B", project="ERP")]
    k = calculate_kpis(issues, cfg, TODAY, PERIOD_FROM)
    assert k["critical_bugs_open"] == 1
    assert set(k["by_project"]) == {"PAY", "ERP"} and k["by_project"]["ERP"]["done"] == 1


@pytest.mark.parametrize("value, target, higher, expected", [
    (90, 85, True, "Green"), (80, 85, True, "Amber"), (60, 85, True, "Red"),
    (0, 0, False, "Green"), (1, 0, False, "Amber"), (5, 0, False, "Red"), (None, 85, True, "N/A"),
])
def test_rag(value, target, higher, expected):
    assert rag(value, target, higher) == expected


# ─── Jira client ───────────────────────────────────────────────────────────────

class FakeResponse:
    def __init__(self, status, payload, headers=None):
        self.status_code, self._payload, self.headers = status, payload, headers or {}

    def json(self):
        return self._payload

    def raise_for_status(self):
        if self.status_code >= 400:
            raise requests.HTTPError(str(self.status_code))


class FakeSession(requests.Session):
    def __init__(self, responses):
        super().__init__()
        self.responses, self.calls = list(responses), []

    def get(self, url, params=None, timeout=None):
        self.calls.append((url, dict(params)))
        return self.responses.pop(0)


def test_jira_uses_search_jql_with_next_page_token(monkeypatch):
    monkeypatch.setattr("time.sleep", lambda s: None)
    session = FakeSession([
        FakeResponse(429, {}, {"Retry-After": "0"}),                                   # rate limited once
        FakeResponse(200, {"issues": [{"key": "A-1"}], "nextPageToken": "t2", "isLast": False}),
        FakeResponse(200, {"issues": [{"key": "A-2"}], "isLast": True}),
    ])
    client = JiraClient("https://x.atlassian.net", "me", "token", session=session)
    issues = client.search_issues("project = A", ["summary"])
    assert [i["key"] for i in issues] == ["A-1", "A-2"]
    assert all(url.endswith("/rest/api/3/search/jql") for url, _ in session.calls)   # not the removed /search
    assert session.calls[-1][1]["nextPageToken"] == "t2"


# ─── History and commentary ────────────────────────────────────────────────────

def test_history_replaces_same_day_and_keeps_order(cfg):
    path = cfg["reporting"]["history_db"]
    for offset, issues in [(-14, [issue("A", resolved=-16, due=-20)]), (0, [issue("A")]), (0, [issue("A"), issue("B")])]:
        day = TODAY + timedelta(days=offset)
        k = calculate_kpis(issues, cfg, day, day - timedelta(days=14))
        history.save_snapshot(path, k)
    snaps = history.load_history(path, "ALL")
    assert [s["report_date"] for s in snaps] == [(TODAY - timedelta(days=14)).isoformat(), TODAY.isoformat()]
    assert snaps[-1]["delivered"] == 2                     # second run on the same day replaced the first
    assert history.projects_in_history(path) == ["CLOUD"]


def test_commentary_flags_projects_slipping_below_target(cfg):
    hist = {
        "ALL": [{"on_time_delivery_rate": 80}, {"on_time_delivery_rate": 60}],
        "PAY": [{"on_time_delivery_rate": 90}, {"on_time_delivery_rate": 50}],
        "CLOUD": [{"on_time_delivery_rate": 100}, {"on_time_delivery_rate": 88}],   # dropped but still above 85
    }
    k = calculate_kpis([issue("A", resolved=-1, due=-3), issue("B", status="To Do", due=-6)], cfg, TODAY, PERIOD_FROM)
    text = " ".join(commentary.rule_based(k, cfg, hist))
    assert "PAY 50% (from 90%)" in text and "CLOUD" not in text
    assert "down 20 pts" in text and "B (6 days overdue)" in text


def test_ai_commentary_falls_back_without_key(cfg, monkeypatch):
    monkeypatch.delenv("GROQ_API_KEY", raising=False)
    k = calculate_kpis([issue("A")], cfg, TODAY, PERIOD_FROM)
    assert commentary.ai_commentary(k, cfg, {}, ["fallback"]) == ["fallback"]


# ─── Demo data and outputs ─────────────────────────────────────────────────────

def test_demo_data_is_deterministic_and_trends():
    a = mock_issues(["PAY"], TODAY, anchor=TODAY)
    assert a == mock_issues(["PAY"], TODAY, anchor=TODAY)
    earlier = mock_issues(["PAY"], TODAY - timedelta(days=28), anchor=TODAY)
    assert {i["key"] for i in earlier} != {i["key"] for i in a}


def test_excel_and_pdf_outputs(cfg, tmp_path):
    issues = mock_issues(cfg["jira"]["projects"], TODAY, anchor=TODAY) + [issue("X", priority=None, status="To Do", due=-2)]
    reporter.backfill_demo_history(cfg, 3, TODAY)
    k = calculate_kpis(issues, cfg, TODAY, PERIOD_FROM)
    history.save_snapshot(cfg["reporting"]["history_db"], k)
    hist = reporter.load_trend_history(cfg)
    notes = commentary.rule_based(k, cfg, hist)

    xlsx = reporter.write_report(issues, k, cfg, hist, notes, str(tmp_path / "report.xlsx"))
    from openpyxl import load_workbook
    wb = load_workbook(xlsx)
    assert wb.sheetnames == ["Executive Summary", "Trends", "Issue Detail", "Overdue Items"]
    assert len(wb["Trends"]._charts) == 2

    pdf = build_pdf(k, cfg, hist, notes, str(tmp_path / "steering.pdf"))
    with open(pdf, "rb") as f:
        assert f.read(4) == b"%PDF"


def test_live_run_with_no_issues_stops_before_writing_reports(monkeypatch, tmp_path):
    monkeypatch.setattr(reporter, "fetch_issues", lambda cfg, since: [])
    monkeypatch.setattr(reporter, "write_report", lambda *a: pytest.fail("report written for zero issues"))
    monkeypatch.setattr("sys.argv", ["reporter", "--pdf", "--no-history"])
    with pytest.raises(SystemExit, match="No issues found"):
        reporter.main()



class FakeJira:
    """Stands in for JiraClient in fetch_issues; records the JQL and returns canned issues."""
    issues, jql = [], None

    def __init__(self, *args):
        pass

    def myself(self):
        return {"displayName": "Tester"}

    def search_issues(self, jql, fields):
        FakeJira.jql = jql
        return FakeJira.issues


def test_one_space_reports_per_workstream_label(cfg, monkeypatch):
    monkeypatch.setattr(reporter, "JiraClient", FakeJira)
    FakeJira.issues = [{"key": "ITG-1", "fields": {"project": {"key": "ITG"}, "labels": ["pay", "urgent"]}}]
    cfg["jira"]["space"] = "ITG"
    issues = reporter.fetch_issues(cfg, PERIOD_FROM)
    assert FakeJira.jql.startswith('project = "ITG" AND labels in ("CLOUD", "PAY", "ERP")')
    assert issues[0]["fields"]["project"]["key"] == "PAY"


def test_done_ticket_without_resolution_uses_the_date_it_moved_to_done(cfg, monkeypatch):
    monkeypatch.setattr(reporter, "JiraClient", FakeJira)
    moved = "2026-06-14T10:00:00.000+0200"
    FakeJira.issues = [
        {"key": "A", "fields": {"status": {"statusCategory": {"key": "done"}}, "resolutiondate": None,
                                "statuscategorychangedate": moved}},
        {"key": "B", "fields": {"status": {"statusCategory": {"key": "indeterminate"}}, "resolutiondate": None,
                                "statuscategorychangedate": moved}},
    ]
    done, in_progress = reporter.fetch_issues(cfg, PERIOD_FROM)
    assert done["fields"]["resolutiondate"] == moved
    assert in_progress["fields"]["resolutiondate"] is None

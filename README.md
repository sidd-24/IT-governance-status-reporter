# IT Governance Status Reporter

![tests](https://github.com/sidd-24/IT-governance-status-reporter/actions/workflows/tests.yml/badge.svg)

Turns Jira tickets into the reports an IT PMO prepares for leadership every sprint:

- **Excel status report:** executive summary with KPI scorecard and RAG status, project breakdown, KPI trends with charts, full issue list and overdue items.
- **One-page steering committee PDF:** KPI cards, trend charts, a project table, top risks and a written commentary on what changed.
- **KPI history:** every run is stored, so reports show whether delivery is getting better or worse, not just a snapshot.

It works against Jira Cloud, or fully offline with realistic demo data.

![Steering committee one-pager](docs/steering_report_example.png)

## KPIs

| KPI | Definition |
|---|---|
| On-time delivery | Share of tickets resolved in the period that were resolved **on or before their due date** (tickets with a due date only) |
| SLA met | Share of tickets resolved in the period whose resolution time (created → resolved) was **within the target for their priority** |
| Overdue | Open tickets whose due date has passed, with days overdue |
| Critical bugs open | Open bugs with a critical/high priority |
| Average cycle time | Mean days from created to resolved |
| % complete (per project) | Done tickets / tickets in scope |

Each KPI is rated **Green / Amber / Red** against the targets in `config.yaml`. Amber means within 10% of the target.

## Steering one-pager and commentary

`--pdf` writes `reports/steering_report_<date>.pdf`, a single A4 page (example above). The commentary is generated from the data by default, so it's deterministic and needs no external service. For example:

> - On-time delivery is 50% (down 13 pts from 63%) and is below the 85% target.
> - Slipping below target: ERP 33% (from 64%), PAY 29% (from 46%). Recommend a delivery review with the ERP and PAY leads.
> - 2 open item(s) are past their due date; the oldest is PAY-120 (2 days overdue).

With `--ai-commentary` and a `GROQ_API_KEY`, the same facts go to an LLM for a more natural summary, limited to the numbers in the report. If the call fails, the report falls back to the rule-based text.

## Trend history

Each run stores one KPI snapshot per project, plus a portfolio row, in `reports/kpi_history.sqlite`. Re-running on the same day replaces that day's snapshot. The Excel "Trends" sheet and the PDF charts show the last 12 runs (`trend_points` in the config).

The demo data drifts over time: PAY slips and CLOUD recovers. To see trends immediately, backfill past periods:

```bash
python jira_status_reporter.py --dry-run --backfill-demo 8 --pdf
```

## Getting started

```bash
pip install -r requirements.txt

# Demo data, no Jira needed
python jira_status_reporter.py --dry-run --backfill-demo 8 --pdf

# Real Jira Cloud
export JIRA_BASE_URL=https://your-org.atlassian.net
export JIRA_EMAIL=you@company.com
export JIRA_API_TOKEN=...          # id.atlassian.com/manage-profile/security/api-tokens
python jira_status_reporter.py --pdf

pytest -v                          # 21 tests, no Jira or network needed
```

| Option | Effect |
|---|---|
| `--dry-run` | Use demo data instead of Jira |
| `--pdf` | Also write the steering one-pager |
| `--ai-commentary` | LLM-written commentary (needs `GROQ_API_KEY`) |
| `--backfill-demo N` | Dry-run only: store demo history for N past periods |
| `--no-history` | Do not save this run to the history |
| `--config`, `--output` | Custom config file / Excel output path |

## Configuration (`config.yaml`)

- **Jira:** site, account and projects. Secrets can come from the `JIRA_*` environment variables instead. To keep everything in one Jira space, set `space` to its key and tag each ticket with a workstream label (CLOUD, PAY, ERP); the report stays per workstream.
- **Reporting:** period length, output folder, history database and number of trend points.
- **KPI targets:** on-time and SLA targets, the critical-defect target, and the per-project completion threshold.
- **`sla_days_by_priority`:** the resolution-time SLA for each Jira priority. Tickets without a priority count as Medium.
- **Status names:** which Jira statuses count as done and in progress.
- **High-risk priorities:** which priority labels count as high risk.
- **Due date field:** a custom due-date field id, if your Jira uses one.

## Project structure

```
├── jira_status_reporter.py   # CLI and Excel report
├── kpis.py                   # KPI definitions and RAG rating
├── jira_client.py            # Jira Cloud client (/rest/api/3/search/jql, paging, retries)
├── history.py                # KPI snapshots in SQLite
├── commentary.py             # Rule-based and optional AI commentary
├── steering_pdf.py           # One-page steering committee PDF (matplotlib)
├── mock_data.py              # Deterministic demo tickets with a trend
├── IT_Governance_Toolkit.xlsx  # Templates: decision log, meeting minutes, deliverable tracker, KPI dashboard
├── reports/                  # Example outputs
└── tests/
```

## Fixes in this version

- **On-time delivery was always 100%** because every Done ticket counted as on time. It now compares the resolution date with the due date.
- **"SLA resolution rate" was simply done/total.** It is now resolution time measured against a per-priority SLA.
- **The Jira search endpoint used (`/rest/api/3/search`) has been removed by Atlassian.** The client now uses `/rest/api/3/search/jql` with `nextPageToken` paging, request timeouts, and retries on 429/5xx.
- **Tickets without a priority crashed the report.** They are now treated as Medium and counted as a data-quality note.
- **The project RAG threshold was hardcoded.** It is now read from the config. The unused `capacity_utilisation_target` setting was removed.
- **The demo data could never show a late delivery.** It now does, and it also produces trends.

## License

MIT, see [LICENSE](LICENSE).

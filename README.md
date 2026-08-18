# IT Governance Docs Status Report

This project is a Jira-driven IT governance reporting tool that pulls project issues, calculates key delivery metrics, and generates a formatted Excel status report for leadership or governance reviews.

It is designed for teams that want a quick, repeatable way to track delivery health across multiple Jira projects using a single report.

## Overview

The script connects to Jira, gathers issues for configured projects, applies governance KPI logic, and exports a polished Excel workbook with:

- Executive summary dashboard
- KPI scorecard with RAG status
- Project-level breakdown
- Full issue detail sheet
- Overdue items sheet

This makes it suitable for recurring status reporting on delivery progress, risk, SLA performance, and overdue work.

## Key Features

- Connects to Jira REST API v3
- Supports multiple Jira project keys in one report
- Calculates delivery and governance KPIs such as:
  - On-time delivery rate
  - SLA resolution rate
  - Critical bugs open
  - Overdue items
  - High-priority open work
- Generates an Excel report with summary and detail sheets
- Includes dry-run mode with mock data for testing without a live Jira connection
- Uses YAML-based configuration for Jira settings and reporting targets

## Project Structure

- `jira_status_reporter.py` — main script for connecting to Jira, calculating KPIs, and writing the Excel report
- `config.yaml` — Jira configuration and KPI targets
- `reports/` — generated Excel status reports
- `governance_status_report_demo.xlsx` — example workbook output
- `IT_Governance_Toolkit.xlsx` — supporting template/workbook

## Prerequisites

Install the required Python packages:

```bash
pip install requests openpyxl pyyaml
```

You will also need:

- A Jira Cloud instance
- A Jira user email address
- An API token for Jira
- The project keys you want to include in the report

## Configuration

Update the values in `config.yaml` before running the report:

```yaml
jira:
  base_url: "https://your-org.atlassian.net"
  email: "your.email@company.com"
  api_token: "YOUR_JIRA_API_TOKEN"
  projects:
    - "CLOUD"
    - "PAY"
    - "ERP"

reporting:
  period_days: 14
  output_dir: "./reports"

kpis:
  on_time_delivery_target: 85
  sla_resolution_target: 90
  critical_defects_target: 0
```

### Notes

- Use the Jira project keys exactly as they appear in Jira.
- The `due_date_field` can be changed if your Jira instance uses a custom due-date field.
- For security, sensitive values can also be supplied with environment variables if needed.

## Run the Report

### Default mode (requires Jira access)

```bash
python jira_status_reporter.py
```

### Dry run mode (uses mock data)

```bash
python jira_status_reporter.py --dry-run
```

### Custom config path

```bash
python jira_status_reporter.py --config path/to/config.yaml
```

### Custom output path

```bash
python jira_status_reporter.py --output ./reports/custom_report.xlsx
```

## Output

The script creates an Excel file named like:

```text
reports/governance_status_report_YYYY-MM-DD.xlsx
```

The workbook includes:

1. Executive Summary
2. Issue Detail
3. Overdue Items

## Example Use Case

This tool is useful for:

- Monthly IT governance reviews
- Portfolio health dashboards
- Delivery risk monitoring
- Steering committee reporting
- Tracking overdue and high-priority work across multiple teams

## License

This project is intended for internal operational reporting and may be adapted to your organization’s governance requirements.



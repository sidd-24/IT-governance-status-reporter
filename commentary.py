"""
Management commentary for the steering report: a few sentences on what
changed and where attention is needed.

Rule-based by default (deterministic, no external calls). With
--ai-commentary the same facts are sent to an LLM (Groq) for a more natural
summary; if that fails, the rule-based text is used.
"""
import json
import os

import requests

from history import change


def _pts(latest, previous):
    if latest is None or previous is None:
        return ""
    diff = latest - previous
    if abs(diff) < 0.5:
        return " (unchanged since the last report)"
    return f" ({'up' if diff > 0 else 'down'} {abs(diff):.0f} pts from {previous:.0f}%)"


def rule_based(kpis: dict, cfg: dict, history: dict) -> list[str]:
    """history: {"ALL": [...snapshots], "PAY": [...], ...} oldest first, including the current run."""
    k = cfg["kpis"]
    lines = []

    on_time = kpis["on_time_delivery_rate"]
    if on_time is not None:
        latest, previous = change(history.get("ALL", []), "on_time_delivery_rate")
        verdict = "meets" if on_time >= k["on_time_delivery_target"] else "is below"
        lines.append(f"On-time delivery is {on_time:.0f}%{_pts(latest, previous)} and {verdict} "
                     f"the {k['on_time_delivery_target']}% target.")

    # Biggest movers among projects
    movers = []
    for project, snaps in history.items():
        if project == "ALL":
            continue
        latest, previous = change(snaps, "on_time_delivery_rate")
        if latest is not None and previous is not None:
            movers.append((latest - previous, project, latest, previous))
    target = k["on_time_delivery_target"]
    # A drop only needs attention when it takes the project below target
    slipping = sorted(m for m in movers if m[0] <= -10 and m[2] < target)
    recovering = sorted((m for m in movers if m[0] >= 10), reverse=True)
    if slipping:
        details = ", ".join(f"{p} {latest:.0f}% (from {prev:.0f}%)" for _, p, latest, prev in slipping)
        names = [p for _, p, _, _ in slipping]
        who = names[0] if len(names) == 1 else ", ".join(names[:-1]) + " and " + names[-1]
        lines.append(f"Slipping below target: {details}. Recommend a delivery review with the {who} "
                     f"lead{'s' if len(names) > 1 else ''}.")
    if recovering:
        details = ", ".join(f"{p} {latest:.0f}% (from {prev:.0f}%)" for _, p, latest, prev in recovering)
        lines.append(f"Recovering: {details}.")

    sla = kpis["sla_met_rate"]
    if sla is not None and sla < k["sla_resolution_target"]:
        lines.append(f"Only {sla:.0f}% of tickets were resolved within their priority SLA "
                     f"(target {k['sla_resolution_target']}%).")

    overdue = kpis["overdue_issues"]
    if overdue:
        oldest = max(overdue, key=lambda i: kpis["days_overdue"][i["key"]])
        days = kpis["days_overdue"][oldest["key"]]
        lines.append(f"{len(overdue)} open item(s) are past their due date; the oldest is {oldest['key']} "
                     f"({days} day{'s' if days != 1 else ''} overdue).")
    else:
        lines.append("No open items are past their due date.")

    if kpis["critical_bugs_open"] > k["critical_defects_target"]:
        lines.append(f"{kpis['critical_bugs_open']} critical/high-priority bug(s) remain open.")
    if kpis["missing_priority"]:
        lines.append(f"Data quality: {kpis['missing_priority']} ticket(s) have no priority and were treated as Medium.")
    return lines


def ai_commentary(kpis: dict, cfg: dict, history: dict, fallback: list[str]) -> list[str]:
    """3-5 bullet points written by an LLM from the same facts. Falls back to the rule-based text."""
    api_key = os.getenv("GROQ_API_KEY")
    if not api_key:
        print("GROQ_API_KEY not set; using rule-based commentary.")
        return fallback
    facts = {
        "period": f"{kpis['period_from']} to {kpis['period_to']}",
        "targets": {"on_time_pct": cfg["kpis"]["on_time_delivery_target"], "sla_pct": cfg["kpis"]["sla_resolution_target"]},
        "portfolio": {m: kpis[m] for m in ("on_time_delivery_rate", "sla_met_rate", "overdue", "open", "critical_bugs_open")},
        "projects": {p: {m: v[m] for m in ("on_time_delivery_rate", "sla_met_rate", "overdue", "open")}
                     for p, v in kpis["by_project"].items()},
        "trend_on_time_pct": {p: [s["on_time_delivery_rate"] for s in snaps] for p, snaps in history.items()},
        "overdue_items": [{"key": i["key"], "days_overdue": kpis["days_overdue"][i["key"]]} for i in kpis["overdue_issues"][:5]],
    }
    prompt = ("You write the commentary for an IT delivery steering committee report. Using ONLY these facts, "
              "write 3 to 5 short bullet points: overall status, notable changes, risks and one recommended action. "
              "Do not invent numbers. Return one bullet per line without bullet characters.\n\n" + json.dumps(facts, default=str))
    try:
        response = requests.post(
            "https://api.groq.com/openai/v1/chat/completions",
            headers={"Authorization": f"Bearer {api_key}"},
            json={"model": cfg.get("steering", {}).get("groq_model", "openai/gpt-oss-120b"),
                  "messages": [{"role": "user", "content": prompt}], "temperature": 0.2},
            timeout=60,
        )
        response.raise_for_status()
        text = response.json()["choices"][0]["message"]["content"]
        lines = [line.strip(" -•*\t") for line in text.splitlines() if line.strip(" -•*\t")]
        return lines[:5] or fallback
    except Exception as exc:
        print(f"AI commentary failed ({exc}); using rule-based commentary.")
        return fallback

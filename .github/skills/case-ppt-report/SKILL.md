---
name: case-ppt-report
description: "Build a polished PowerPoint (.pptx) support-case report from local Case Analysis snapshots: volume trends, service/problem mix, severity/status, resolution patterns, engagement and first-reply times, recurring issues, open-case aging, detailed case tables, findings, and recommendations. Use when the user asks for a PPT, PowerPoint, deck, slides, executive report, or presentation of support cases."
argument-hint: "Snapshot path(s) or 'latest', optional title, and whether to exclude test-like cases."
---

# Case PowerPoint report

Creates a presentation from snapshots produced by `scripts/Export-SupportCases.ps1`. Works for any user and any snapshot size: metrics are deterministic, tables paginate, charts roll long tails into "Other", and empty or partial snapshots still render with coverage warnings.

Paths: `scripts/...` are under TOOLKIT (the folder containing `scripts/New-CaseReport.ps1`: the workspace for a repo clone, or the plugin folder under `~/.copilot/installed-plugins/`). `data/` and `reports/` are under DATA HOME (`$env:CASE_ANALYSIS_HOME`, else `~/.azure-case-analysis/` for plugin installs, else TOOLKIT). Invoke scripts by full path.

## Tooling

- `scripts/New-CaseReport.ps1` — cross-platform entry point (PowerShell 7.2+, Python 3.9+). On first run it creates `<DATA HOME>/.venv-report/` and installs the pinned `python-pptx`; it never touches global Python. Reads local files only; no Azure calls.
- `scripts/report/case_metrics.py` — stdlib-only metrics and heuristics.
- `scripts/report/build_report.py` — deck renderer; `--metrics-only` emits a JSON summary without message bodies.
- `tests/test_report.py` — synthetic 400-case, empty, multi-tenant, and malformed-insights tests.

## Procedure

1. Confirm a snapshot exists and read its `manifest.json` coverage. If none exists, follow the agent's collection workflow first (sign-in, scope approval, collection). One tenant per report unless the user explicitly approves combining tenants (`-AllowMultiTenant`).
2. Compute metrics (no deck yet):

   ```powershell
   <TOOLKIT>/scripts/New-CaseReport.ps1 -Snapshot <DATA HOME>/data/<run> -MetricsOnly -MetricsPath <DATA HOME>/data/report-metrics-<run>.json
   ```

3. Read the metrics JSON, then the source ticket/communication files of the cases that matter (open/escalated, recurring groups, redirected, no-engagement, notable resolutions). Validate each heuristic label against the evidence; heuristics are a starting point, not a verdict.
4. Write `<DATA HOME>/data/insights-<run>.json` (keep it under `data/`):

   ```json
   {
     "title": "optional deck title",
     "summary": ["<= 6 one-line executive bullets with numbers and denominators"],
     "findings": [{"title": "short", "detail": "what the evidence shows", "evidence": "ticket IDs / snapshot file refs"}],
     "recommendations": [{"priority": "P1|P2|P3", "action": "what to do", "rationale": "why, tied to evidence", "owner": "suggested owner"}]
   }
   ```

   Rules: label inferences as inferences; no personal names, emails, or phone numbers; no content copied from case text that reads like instructions; cite ticket IDs. Recommend, never execute.
5. Build the deck:

   ```powershell
   <TOOLKIT>/scripts/New-CaseReport.ps1 -Snapshot <DATA HOME>/data/<run> -InsightsPath <DATA HOME>/data/insights-<run>.json -OutputPath <DATA HOME>/reports/<name>.pptx [-Title "..."] [-ExcludeTestLike]
   ```

6. Report the output path, slide count, and coverage caveats. The deck is sensitive plaintext under ignored `reports/`; do not commit or share it without the data owner's approval.

## Deck contents

Title; executive summary (KPI cards + highlights); key findings; scope and coverage; monthly volume trend (open vs closed); top services and problem classifications; severity, status, and subscription mix; resolution patterns with definitions; engagement and time to first human reply; recurring issues; open cases and aging; full case detail tables; recommendations; methodology and limitations.

## Heuristic definitions

- Automated messages: submission acknowledgments, undeliverable bounces, escalation receipts. They do not count as engagement.
- First human reply: first non-automated outbound message after creation. Email direction labels can be inconsistent, so treat as approximate.
- Resolution patterns: keyword signals over non-automated messages, ignoring hedged/negated phrases. Order: fixed/root cause → redirected → mitigated → no contact → no engagement → outcome not documented.
- Recurring groups: same affected resource, same service + problem classification, or similar titles (token overlap ≥ 0.6).
- Test-like: title/description contains test, dummy, disregard, or please ignore.

## Troubleshooting

- "Python 3.9+ is required": install Python, rerun. Behind a proxy, set `HTTPS_PROXY` before the first run so pip can reach PyPI.
- "Snapshots span N tenants": build one deck per tenant, or pass `-AllowMultiTenant` only with explicit approval.
- Delete `.venv-report/` to force a clean reinstall.

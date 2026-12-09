"""Offline tests for the PowerPoint report pipeline using synthetic snapshots."""
import json
import random
import re
import shutil
import sys
import tempfile
import unittest
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts" / "report"))

import build_report  # noqa: E402
import case_metrics as cm  # noqa: E402
from pptx import Presentation  # noqa: E402

TENANT = "aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa"
SUBS = [f"{i}{i}{i}{i}{i}{i}{i}{i}-1111-1111-1111-111111111111" for i in range(1, 4)]
SERVICES = ["Web App (Linux)", "Virtual Machine running Windows", "Azure Kubernetes Service", "Storage Account", "Azure SQL Database"]
PROBLEMS = ["Connectivity / Cannot connect", "Performance / Slow", "Availability / Down", "Configuration / Setup"]


def message(name, when, direction, subject, body):
    return {"name": name, "properties": {"createdDate": when.isoformat().replace("+00:00", "Z"), "communicationDirection": direction, "subject": subject, "body": body}}


def make_snapshot(root: Path, count: int, complete=True, tenant=TENANT, seed=7) -> Path:
    rng = random.Random(seed)
    run = root / f"20261209T000000000Z-{seed:08x}"
    (run / "cases").mkdir(parents=True)
    now = datetime(2026, 12, 9, tzinfo=timezone.utc)
    index = []
    for i in range(count):
        sub = SUBS[i % len(SUBS)]
        created = now - timedelta(days=rng.randint(0, 520), hours=rng.randint(0, 23))
        status = "Open" if rng.random() < 0.25 else "Closed"
        resource = f"/subscriptions/{sub}/providers/Microsoft.Support/supportTickets/arm-{i}"
        affected = f"/subscriptions/{sub}/resourceGroups/rg/providers/Microsoft.Web/sites/app-{i % 17}"
        key = f"{i:064x}"[-64:]
        (run / "cases" / key).mkdir()
        title = rng.choice(["App returns 502 errors", "VM cannot connect over RDP", "Cluster nodes NotReady", "Storage latency high", "Test ticket please ignore"])
        ticket = {"id": resource, "name": f"arm-{i}", "properties": {
            "supportTicketId": str(2600000000000000 + i), "title": title, "description": "<p>Details &amp; impact</p>", "status": status,
            "severity": rng.choice(["minimal", "moderate", "critical"]), "serviceDisplayName": rng.choice(SERVICES),
            "problemClassificationDisplayName": rng.choice(PROBLEMS), "createdDate": created.isoformat().replace("+00:00", "Z"),
            "technicalTicketDetails": {"resourceId": affected}}}
        (run / "cases" / key / "ticket.json").write_text(json.dumps(ticket), encoding="utf-8")
        msgs = [message("ack", created + timedelta(seconds=10), "outbound", "Case submitted", "Your question was successfully submitted to Microsoft Support")]
        variant = i % 6
        if variant:
            msgs.append(message("r1", created + timedelta(hours=rng.choice([0.5, 2, 8, 30, 100])), "outbound", "Update", "Hello, I am the engineer on your case."))
        if variant == 2:
            msgs.append(message("r2", created + timedelta(days=2), "outbound", "Update", "The root cause was a platform update; the issue has been resolved."))
        if variant == 3:
            msgs.append(message("r2", created + timedelta(days=1), "outbound", "Update", "As a workaround please restart the app."))
        if variant == 4:
            msgs.append(message("r2", created + timedelta(days=1), "inbound", "Escalate to Engineering", "We have received your escalation to engineering."))
        if variant == 5:
            msgs.append(message("r2", created + timedelta(days=1), "outbound", "Update", "Please reach out to the networking team; this is out of scope."))
        (run / "cases" / key / "communications.json").write_text(json.dumps(msgs), encoding="utf-8")
        index.append({"resourceId": resource, "supportTicketId": ticket["properties"]["supportTicketId"], "subscriptionId": sub, "tenantId": tenant,
                      "ticketFile": f"cases/{key}/ticket.json", "communicationsFile": f"cases/{key}/communications.json", "communicationsComplete": True, "communicationCount": len(msgs)})
    subs = [{"subscriptionId": s, "name": f"Sub {n}", "tenantId": tenant, "ticketListingComplete": complete, "complete": complete, "ticketCount": sum(r["subscriptionId"] == s for r in index), "errors": [] if complete else [{"stage": "tickets", "message": "AccessDenied: synthetic"}]} for n, s in enumerate(SUBS)]
    manifest = {"schemaVersion": 1, "startedAt": now.isoformat(), "completedAt": now.isoformat(), "createdSince": (now - timedelta(days=539)).isoformat(), "complete": complete, "subscriptions": subs}
    (run / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")
    (run / "index.json").write_text(json.dumps(index), encoding="utf-8")
    return run


class ReportTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="case-report-test-"))

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_metrics_are_deterministic_and_classified(self):
        snap = cm.load_snapshot(make_snapshot(self.tmp, 60))
        summary = cm.summarize(cm.merge_cases([snap]))
        self.assertEqual(summary["total"], 60)
        self.assertEqual(summary["open"] + summary["closed"], 60)
        self.assertEqual(sum(summary["pattern"].values()), 60)
        self.assertGreater(summary["escalated"], 0)
        self.assertGreater(summary["test_like"], 0)
        self.assertTrue(summary["clusters"], "shared affected resources must form recurring groups")
        self.assertEqual(sum(summary["first_response"].values()), 60)

    def test_large_report_paginates_and_opens(self):
        run = make_snapshot(self.tmp, 400)
        insights = self.tmp / "insights.json"
        insights.write_text(json.dumps({"summary": ["Synthetic summary"], "findings": [{"title": "F", "detail": "D", "evidence": "E"}], "recommendations": [{"priority": "P1", "action": "A", "rationale": "R", "owner": "O"}]}), encoding="utf-8")
        out = self.tmp / "big.pptx"
        self.assertEqual(build_report.main(["--snapshot", str(run), "--insights", str(insights), "--out", str(out), "--metrics-out", str(self.tmp / "m.json")]), 0)
        deck = Presentation(str(out))
        self.assertGreater(len(deck.slides), 30, "400 cases must paginate detail tables")
        with zipfile.ZipFile(out) as archive:
            for name in archive.namelist():
                if name.endswith(".xml"):
                    self.assertIsNone(re.search(r'\b(x|y|cx|cy|w|h)="-?\d+\.\d', archive.read(name).decode("utf-8")), f"fractional EMU in {name} (PowerPoint will not open it)")
        metrics = json.loads((self.tmp / "m.json").read_text(encoding="utf-8"))
        self.assertEqual(len(metrics["cases"]), 400)
        self.assertNotIn("body", json.dumps(metrics), "metrics must not contain message bodies")

    def test_empty_and_incomplete_snapshot_still_builds(self):
        run = make_snapshot(self.tmp, 0, complete=False)
        out = self.tmp / "empty.pptx"
        self.assertEqual(build_report.main(["--snapshot", str(run), "--out", str(out)]), 0)
        self.assertGreater(len(Presentation(str(out)).slides), 5)

    def test_multi_tenant_requires_opt_in(self):
        first = make_snapshot(self.tmp, 5, seed=1)
        second = make_snapshot(self.tmp, 5, tenant="bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb", seed=2)
        with self.assertRaises(SystemExit):
            build_report.main(["--snapshot", str(first), "--snapshot", str(second), "--out", str(self.tmp / "x.pptx")])
        self.assertEqual(build_report.main(["--snapshot", str(first), "--snapshot", str(second), "--allow-multi-tenant", "--out", str(self.tmp / "y.pptx")]), 0)

    def test_insights_are_coerced_to_bounded_text(self):
        path = self.tmp / "bad.json"
        path.write_text(json.dumps({"summary": ["x" * 5000, 42], "findings": "not a list", "recommendations": [{"action": {"nested": 1}}]}), encoding="utf-8")
        loaded = build_report.load_insights(path)
        self.assertEqual(len(loaded["summary"]), 1)
        self.assertLessEqual(len(loaded["summary"][0]), 260)
        self.assertEqual(loaded["findings"], [])

    def test_exclude_test_like(self):
        run = make_snapshot(self.tmp, 50)
        out = self.tmp / "m.json"
        build_report.main(["--snapshot", str(run), "--exclude-test-like", "--metrics-only", "--metrics-out", str(out)])
        metrics = json.loads(out.read_text(encoding="utf-8"))
        self.assertFalse(any(c["testLike"] for c in metrics["cases"]))


if __name__ == "__main__":
    unittest.main(verbosity=2)

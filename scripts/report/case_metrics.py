"""Deterministic metrics over local support-case snapshots (stdlib only).

Every number in the report comes from here so results are reproducible for any
user, tenant, or snapshot size. Heuristic labels are named as such.
"""
from __future__ import annotations

import html
import json
import re
import statistics
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path

AUTO_ACK = re.compile(r"successfully submitted|your question was succe", re.I)
BOUNCE = re.compile(r"^\s*undeliverable", re.I)
ESCALATION = re.compile(r"escalat\w* to engineering|escalation to engineering", re.I)
ESCALATION_RECEIPT = re.compile(r"received your escalation", re.I)
TEST_LIKE = re.compile(r"\b(test(ing)?|dummy|disregard|please ignore|ignore this)\b", re.I)

# Keyword heuristics for resolution signals, evaluated over non-automated messages.
SIGNALS = {
    "root_cause": re.compile(r"root cause (was|is|has been) (identified|determined|found|confirmed)|the root cause (was|is)\b|was caused by|\bRCA\b (is|was|has been) (attached|provided|shared|published)", re.I),
    "fixed": re.compile(r"issue (is|has been|was) (now )?(resolved|fixed)|has been (resolved|fixed)|confirm(ed)? (that )?(the )?(issue|problem) (is )?(resolved|fixed)", re.I),
    "mitigation": re.compile(r"mitigat|workaround|work-around|restart(ed)? (the|your)|scal(ed|ing) (up|out)", re.I),
    "redirect": re.compile(r"reach out to (the )?[\w ]{0,30}team|open an internal|internal (support|ticket|request)|another team|out of (our )?scope|not supported by|team (is|are) responsible", re.I),
    "no_contact": re.compile(r"unable to (reach|connect with) you|not (yet )?received an update|no response from|lack of (recent )?contact", re.I),
    "closure": re.compile(r"archive the case|close (the|this) case|closing (the|this) case|proceeding to (archive|close)", re.I),
}
# A signal match preceded by these words is hedged or negated and is ignored.
HEDGE = re.compile(r"\b(assume|if|not|no|whether|unless|would|may|might|help narrow)\b[^.]{0,40}$", re.I)

CLOSED_PATTERNS = [
    ("Fixed / root cause provided", lambda c: {"root_cause", "fixed"} & c.signals),
    ("Redirected to another team", lambda c: "redirect" in c.signals),
    ("Mitigated / workaround", lambda c: "mitigation" in c.signals),
    ("Closed after no contact", lambda c: "no_contact" in c.signals),
    ("Closed without documented engagement", lambda c: c.human_messages == 0),
]

PATTERN_DEFINITIONS = {
    "Fixed / root cause provided": "Messages mention a root cause or confirm the issue was resolved/fixed.",
    "Mitigated / workaround": "Messages mention mitigation, workaround, restart, or scaling.",
    "Redirected to another team": "Messages redirect the requester to another team or internal channel.",
    "Closed after no contact": "Messages mention failed contact attempts or no response.",
    "Closed without documented engagement": "Only automated messages (acknowledgment, bounce, escalation receipt) are available.",
    "Closed - outcome not documented": "Human messages exist, but no resolution signal was detected.",
    "Open - escalated": "Open case with an escalation to engineering.",
    "Open - awaiting engagement": "Open case with only automated messages.",
    "Open - in progress": "Open case with human messages and no escalation.",
}

FIRST_RESPONSE_BUCKETS = ["< 1 h", "1-4 h", "4-24 h", "1-3 days", "> 3 days", "No human reply"]


def parse_time(value) -> datetime | None:
    if not value or not isinstance(value, str):
        return None
    text = value.strip().replace("Z", "+00:00")
    # Azure returns up to 7 fractional digits; datetime accepts at most 6.
    text = re.sub(r"(\.\d{6})\d+", r"\1", text)
    try:
        parsed = datetime.fromisoformat(text)
    except ValueError:
        return None
    return parsed if parsed.tzinfo else parsed.replace(tzinfo=timezone.utc)


def strip_html(value) -> str:
    if not isinstance(value, str):
        return ""
    text = re.sub(r"(?is)<(style|script).*?</\1>", " ", value)
    text = re.sub(r"<[^>]+>", " ", text)
    return re.sub(r"\s+", " ", html.unescape(text)).strip()


def read_json(path: Path):
    with path.open(encoding="utf-8-sig") as handle:
        return json.load(handle)


@dataclass
class Case:
    snapshot: str
    tenant_id: str
    subscription_id: str
    subscription_name: str
    resource_id: str
    ticket_id: str
    title: str
    status: str
    severity: str
    service: str
    classification: str
    created: datetime | None
    affected_resource: str
    support_plan: str
    ticket_file: str
    messages_complete: bool
    message_count: int = 0
    human_messages: int = 0
    automated_messages: int = 0
    bounced: bool = False
    escalated: bool = False
    first_response_hours: float | None = None
    signals: set = field(default_factory=set)
    test_like: bool = False
    pattern: str = ""
    age_days: float | None = None

    @property
    def is_open(self) -> bool:
        return self.status.lower() != "closed"


@dataclass
class Snapshot:
    path: Path
    manifest: dict
    cases: list

    @property
    def name(self) -> str:
        return self.path.name

    @property
    def tenants(self) -> set:
        return {s.get("tenantId", "") for s in self.manifest.get("subscriptions", [])}

    @property
    def fetched_at(self) -> datetime | None:
        return parse_time(self.manifest.get("completedAt")) or parse_time(self.manifest.get("startedAt"))


def _classify_messages(case: Case, messages: list) -> None:
    ordered = sorted(messages, key=lambda m: parse_time((m.get("properties") or {}).get("createdDate")) or datetime.max.replace(tzinfo=timezone.utc))
    texts = []
    for message in ordered:
        props = message.get("properties") or {}
        subject = props.get("subject") or ""
        body = strip_html(props.get("body"))
        when = parse_time(props.get("createdDate"))
        direction = (props.get("communicationDirection") or "").lower()
        if ESCALATION.search(subject) or ESCALATION_RECEIPT.search(body):
            case.escalated = True
        if BOUNCE.search(subject):
            case.bounced = True
        automated = bool(AUTO_ACK.search(subject) or AUTO_ACK.search(body[:300]) or BOUNCE.search(subject) or ESCALATION_RECEIPT.search(body))
        if automated:
            case.automated_messages += 1
            continue
        case.human_messages += 1
        texts.append(subject + " " + body)
        if direction == "outbound" and case.first_response_hours is None and when and case.created and when >= case.created:
            case.first_response_hours = (when - case.created).total_seconds() / 3600
    joined = " ".join(texts)
    case.signals = {name for name, pattern in SIGNALS.items() if _has_signal(pattern, joined)}
    if case.escalated:
        case.signals.add("escalation")


def _has_signal(pattern, text: str) -> bool:
    return any(not HEDGE.search(text[max(0, m.start() - 60):m.start()]) for m in pattern.finditer(text))


def _assign_pattern(case: Case) -> None:
    if case.is_open:
        if case.escalated:
            case.pattern = "Open - escalated"
        elif case.human_messages == 0:
            case.pattern = "Open - awaiting engagement"
        else:
            case.pattern = "Open - in progress"
        return
    for label, rule in CLOSED_PATTERNS:
        if rule(case):
            case.pattern = label
            return
    case.pattern = "Closed - outcome not documented"


def load_snapshot(path: Path) -> Snapshot:
    path = Path(path)
    manifest = read_json(path / "manifest.json")
    index_path = path / "index.json"
    index = read_json(index_path) if index_path.exists() else []
    if isinstance(index, dict):
        index = [index]
    subs = {s.get("subscriptionId"): s for s in manifest.get("subscriptions", [])}
    fetched = parse_time(manifest.get("completedAt")) or parse_time(manifest.get("startedAt")) or datetime.now(timezone.utc)
    cases = []
    for row in index or []:
        ticket_file = row.get("ticketFile") or ""
        ticket_path = (path / ticket_file).resolve()
        # Only read files inside the snapshot directory.
        if path.resolve() not in ticket_path.parents or not ticket_path.exists():
            continue
        props = (read_json(ticket_path) or {}).get("properties") or {}
        sub_id = row.get("subscriptionId") or ""
        case = Case(
            snapshot=path.name,
            tenant_id=row.get("tenantId") or subs.get(sub_id, {}).get("tenantId", ""),
            subscription_id=sub_id,
            subscription_name=subs.get(sub_id, {}).get("name", sub_id),
            resource_id=row.get("resourceId") or "",
            ticket_id=str(row.get("supportTicketId") or props.get("supportTicketId") or ""),
            title=strip_html(props.get("title") or row.get("title") or ""),
            status=str(props.get("status") or row.get("status") or "Unknown"),
            severity=str(props.get("severity") or row.get("severity") or "Unknown").title(),
            service=str(props.get("serviceDisplayName") or row.get("service") or "Unknown"),
            classification=str(props.get("problemClassificationDisplayName") or row.get("problemClassification") or "Unknown"),
            created=parse_time(props.get("createdDate") or row.get("createdDate")),
            affected_resource=str(((props.get("technicalTicketDetails") or {}).get("resourceId")) or ""),
            support_plan=str(props.get("supportPlanType") or props.get("supportPlanDisplayName") or ""),
            ticket_file=ticket_file,
            messages_complete=bool(row.get("communicationsComplete")),
        )
        description = strip_html(props.get("description"))[:600]
        case.test_like = bool(TEST_LIKE.search(case.title) or TEST_LIKE.search(description))
        comm_file = row.get("communicationsFile")
        if comm_file:
            comm_path = (path / comm_file).resolve()
            if path.resolve() in comm_path.parents and comm_path.exists():
                messages = read_json(comm_path) or []
                messages = messages if isinstance(messages, list) else [messages]
                case.message_count = len(messages)
                _classify_messages(case, messages)
        if case.is_open and case.created:
            case.age_days = (fetched - case.created).total_seconds() / 86400
        _assign_pattern(case)
        cases.append(case)
    return Snapshot(path=path, manifest=manifest, cases=cases)


def latest_snapshot(data_root: Path) -> Path:
    candidates = sorted((p for p in Path(data_root).iterdir() if (p / "manifest.json").exists()), key=lambda p: p.name)
    if not candidates:
        raise FileNotFoundError(f"No snapshots with manifest.json under {data_root}")
    return candidates[-1]


def merge_cases(snapshots: list) -> list:
    """Deduplicate by ARM resource ID, keeping the copy from the newest snapshot."""
    best = {}
    for snapshot in sorted(snapshots, key=lambda s: s.name):
        for case in snapshot.cases:
            best[case.resource_id or f"{snapshot.name}:{case.ticket_id}"] = case
    return sorted(best.values(), key=lambda c: c.created or datetime.min.replace(tzinfo=timezone.utc))


def _bucket(hours):
    if hours is None:
        return "No human reply"
    if hours < 1:
        return "< 1 h"
    if hours < 4:
        return "1-4 h"
    if hours < 24:
        return "4-24 h"
    if hours < 72:
        return "1-3 days"
    return "> 3 days"


def _tokens(text: str) -> set:
    return {t for t in re.findall(r"[a-z0-9]{3,}", text.lower()) if t not in {"the", "and", "for", "with", "issue", "azure"}}


def recurring_clusters(cases: list, title_threshold: float = 0.6) -> list:
    clusters = []
    by_resource = defaultdict(list)
    for case in cases:
        if case.affected_resource:
            by_resource[case.affected_resource.lower()].append(case)
    for resource, members in by_resource.items():
        if len(members) > 1:
            clusters.append({"type": "Same affected resource", "key": resource.rsplit("/", 1)[-1], "cases": members})
    by_problem = defaultdict(list)
    for case in cases:
        by_problem[(case.service, case.classification)].append(case)
    for (service, classification), members in by_problem.items():
        if len(members) > 1:
            clusters.append({"type": "Same service + problem type", "key": f"{service} / {classification}", "cases": members})
    seen = set()
    for i, first in enumerate(cases):
        if first.ticket_id in seen:
            continue
        group = [first]
        first_tokens = _tokens(first.title)
        for second in cases[i + 1:]:
            if second.ticket_id in seen or second.service != first.service:
                continue
            second_tokens = _tokens(second.title)
            union = first_tokens | second_tokens
            if union and len(first_tokens & second_tokens) / len(union) >= title_threshold:
                group.append(second)
        if len(group) > 1:
            seen.update(c.ticket_id for c in group)
            clusters.append({"type": "Similar titles (heuristic)", "key": first.title[:60], "cases": group})
    return sorted(clusters, key=lambda c: (-len(c["cases"]), c["type"]))


def top_n(counter: Counter, limit: int) -> list:
    items = counter.most_common()
    if len(items) <= limit:
        return items
    head = items[: limit - 1]
    return head + [("Other", sum(v for _, v in items[limit - 1:]))]


def _month_range(first: datetime, last: datetime) -> list:
    months, year, month = [], first.year, first.month
    while (year, month) <= (last.year, last.month):
        months.append(f"{year:04d}-{month:02d}")
        year, month = (year + 1, 1) if month == 12 else (year, month + 1)
    return months


def summarize(cases: list) -> dict:
    dated = [c.created for c in cases if c.created]
    months = _month_range(min(dated), max(dated)) if dated else []
    trend = {m: Counter() for m in months}
    for case in cases:
        if case.created:
            trend[case.created.strftime("%Y-%m")]["Open" if case.is_open else "Closed"] += 1
    responses = [c.first_response_hours for c in cases if c.first_response_hours is not None]
    ages = [c.age_days for c in cases if c.age_days is not None]
    return {
        "total": len(cases),
        "open": sum(c.is_open for c in cases),
        "closed": sum(not c.is_open for c in cases),
        "escalated": sum(c.escalated for c in cases),
        "test_like": sum(c.test_like for c in cases),
        "bounced": sum(c.bounced for c in cases),
        "messages": sum(c.message_count for c in cases),
        "messages_incomplete": sum(not c.messages_complete for c in cases),
        "no_human_engagement": sum(c.human_messages == 0 for c in cases),
        "median_first_response_h": statistics.median(responses) if responses else None,
        "responses_measured": len(responses),
        "median_open_age_d": statistics.median(ages) if ages else None,
        "trend": trend,
        "status": Counter(c.status for c in cases),
        "severity": Counter(c.severity for c in cases),
        "service": Counter(c.service for c in cases),
        "classification": Counter(c.classification for c in cases),
        "pattern": Counter(c.pattern for c in cases),
        "first_response": Counter(_bucket(c.first_response_hours) for c in cases),
        "subscription": Counter(c.subscription_name for c in cases),
        "signals": Counter(s for c in cases for s in c.signals),
        "clusters": recurring_clusters(cases),
    }

import csv, datetime as dt, json
import pytest
from leadwatch import monitor, rules

BASE = dict(severity=20, urgency=16, desire=17, capacity=7, outsourcing=9, access=5)


def test_domain_normalisation():
    assert {rules.norm_domain(u) for u in ("https://www.Acme.com/x?y", "acme.com", "http://acme.com.")} == {"acme.com"}


@pytest.mark.parametrize("change,total,label", [
    ({}, 74, "QUALIFIED"),
    ({"urgency": 14, "severity": 26}, 78, "MONITOR ONLY"),          # high total, failed gate
    ({"severity": 28, "urgency": 23, "desire": 19, "capacity": 9}, 93, "CALL IMMEDIATELY"),
    ({"severity": 8, "desire": 10}, 55, "EXCLUDE"),
])
def test_classification(change, total, label):
    assert rules.classify(BASE | change, rules.CALL_CHECKS) == (total, label)


def test_ninety_without_phone_is_not_call_now():
    s = BASE | {"severity": 28, "urgency": 23, "desire": 19, "capacity": 9}
    assert rules.classify(s, rules.CALL_CHECKS[1:])[1] == "HIGH PRIORITY"


def test_rules_keep_buyer_and_drop_sellers():
    buyer = "My name is Pat and I am the General Manager of a roofing company. Looking for an experienced consultant, we are losing leads."
    assert rules.score("Help needed", buyer)[0] >= 4
    assert rules.score("[For Hire] Make expert", buyer)[0] == 0
    assert rules.score("RFP for automation", buyer)[0] == 0


CFG = dict(max_age_days=14, min_rule_score=4, max_ai_items_per_run=5,
           discourse=[{"name": "ok", "base": "http://ok"}, {"name": "bad", "base": "http://bad"}],
           discourse_queries=["q"], news_queries=[], rss=[])


@pytest.fixture
def web(monkeypatch):
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    monkeypatch.delenv("LEADWATCH_WEBHOOK_URL", raising=False)
    monkeypatch.setattr(monitor.time, "sleep", lambda s: None)

    def fetch(url):
        if url.startswith("http://bad"):
            raise OSError("down")
        if "search.json" in url:
            return json.dumps({"topics": [{"id": 1, "created_at": "2026-12-28T00:00:00Z"}, {"id": 2, "created_at": "2025-01-01T00:00:00Z"}]}).encode()
        return json.dumps({"title": "=HYPERLINK() Help needed", "created_at": "2026-12-28T00:00:00Z", "post_stream": {"posts": [
            {"username": "pat", "name": None, "cooked": "<p>We are a plumbing company losing leads</p>"}]}}).encode()
    monkeypatch.setattr(monitor, "fetch", fetch)


def test_run_dedupes_isolates_failures_and_never_qualifies(web, tmp_path):
    con, day = monitor.db(tmp_path / "s.sqlite"), dt.date(2026, 12, 29)
    new, errors = monitor.run(CFG, con, tmp_path / "out", tmp_path / "none.csv", day)
    assert [r["url"] for r in new] == ["http://ok/t/1"]     # the 2025 topic is ignored
    assert len(errors) == 1 and errors[0].startswith("bad")
    rows = list(csv.DictReader(open(tmp_path / "out/review_queue.csv", encoding="utf-8-sig")))
    assert rows[0]["review_status"] == "NEEDS HUMAN REVIEW"
    assert rows[0]["title"].startswith("'=")                # no formula injection
    assert monitor.run(CFG, con, tmp_path / "out", tmp_path / "none.csv", day)[0] == []


def test_recheck_reports_change(web, tmp_path, monkeypatch):
    k = tmp_path / "k.csv"
    k.write_text("company,domain,source_url\nAcme,acme.com,http://acme.com/p\n")
    con, day = monitor.db(tmp_path / "s.sqlite"), dt.date(2026, 12, 29)
    monkeypatch.setattr(monitor, "fetch", lambda u, tries=3: b"help wanted")
    assert monitor.recheck(con, k, day) == []
    monkeypatch.setattr(monitor, "fetch", lambda u, tries=3: b"help wanted. Edit: solved")
    assert "possible resolution wording" in monitor.recheck(con, k, day)[0][2]


def test_workbook_and_exports(tmp_path, monkeypatch):
    import csv
    from openpyxl import load_workbook
    from leadwatch import build_workbook as bw
    monkeypatch.setattr(bw, "ROOT", tmp_path)
    lead = {"company": "=Example Co", "domain": "https://www.example.com/x", "scores": dict(BASE), "company_phone": "555-0100",
            "dm_first": "A", "dm_last": "B", "dm_email": "", "dm_title": "Owner", "city": "X", "state": "Y", "country": "US",
            "primary_signal": "s", "source_url": "https://example.com/post"}
    data = {"as_of": "2026-01-01", "leads": [lead], "review": [], "rejected": [], "sources": []}
    bw.build(data, tmp_path / "x.xlsx")
    bw.exports(data, tmp_path)
    wb = load_workbook(tmp_path / "x.xlsx")
    assert wb.sheetnames[0] == "CALL TODAY" and len(wb.sheetnames) == 15
    assert wb["MASTER DATABASE"]["A3"].data_type == "s"
    rows = list(csv.DictReader(open(tmp_path / "q1-2027-hubspot.csv", encoding="utf-8-sig")))
    assert rows[0]["Company Domain Name"] == "example.com" and rows[0]["Company Name"].startswith("'=")

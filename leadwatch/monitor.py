"""Daily buying-signal monitor.

  python -m leadwatch.monitor run       collect, screen, write review queue and digest
  python -m leadwatch.monitor recheck   flag changes on source pages of known leads
"""
import argparse, csv, datetime as dt, hashlib, html, json, os, re, sqlite3, sys, time
import email.utils, urllib.error, urllib.parse, urllib.request
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from . import assess, rules

ROOT = Path(__file__).resolve().parent.parent
UA = {"User-Agent": "Mozilla/5.0 (compatible; leadwatch/1.0)"}
QUEUE_COLS = ["first_seen", "published", "company_name", "company_website", "contact_name", "contact_role", "problem",
              "evidence_quote", "signals", "rule_score", "is_end_user_business", "wants_outside_help",
              "possible_contradictions", "what_to_verify", "recommendation", "title", "url", "source", "review_status"]


def fetch(url, tries=3):
    for i in range(tries):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=20) as r:
                return r.read()
        except urllib.error.HTTPError as e:
            if e.code in (401, 403, 404):  # refused or gone: do not hammer
                raise
            err = e
        except (urllib.error.URLError, TimeoutError) as e:
            err = e
        time.sleep(2 ** (i + 1))
    raise err


def strip(s):
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", s or ""))).strip()


def db(path):
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    c = sqlite3.connect(path)
    c.row_factory = sqlite3.Row
    c.executescript("""
      CREATE TABLE IF NOT EXISTS items(url TEXT PRIMARY KEY, source TEXT, title TEXT, published TEXT, text TEXT,
        first_seen TEXT, rule_score INT, signals TEXT, assessment TEXT, status TEXT);
      CREATE TABLE IF NOT EXISTS pages(url TEXT PRIMARY KEY, company TEXT, hash TEXT, checked TEXT, changed TEXT);""")
    return c


def from_discourse(cfg, since):
    for site in cfg["discourse"]:
        seen = set()
        for q in cfg["discourse_queries"]:
            q = urllib.parse.quote(f"{q} after:{since} order:latest")
            data = json.loads(fetch(f"{site['base']}/search.json?q={q}"))
            seen |= {t["id"] for t in data.get("topics", []) if t["created_at"][:10] >= since}
            time.sleep(1)
        for tid in sorted(seen):
            url = f"{site['base']}/t/{tid}"
            yield site["name"], url, lambda u=url: discourse_topic(u)


def discourse_topic(url):
    t = json.loads(fetch(url + ".json"))
    p = t["post_stream"]["posts"][0]
    time.sleep(0.5)
    return t["title"], t["created_at"][:10], f"{p.get('name') or p['username']}: {strip(p['cooked'])}"


def from_rss(name, url, since):
    for it in ET.fromstring(fetch(url)).iter("item"):
        when = email.utils.parsedate_to_datetime(it.findtext("pubDate")).date().isoformat() if it.findtext("pubDate") else ""
        if when and when < since:
            continue
        rec = (strip(it.findtext("title")), when, strip(it.findtext("description")))
        yield name, it.findtext("link"), lambda r=rec: r


def collect(cfg, since, errors, seen):
    """Load every unseen item. One thread per source, so each site still gets one polite request at a time."""
    jobs = [(s["name"], lambda s=s: from_discourse({**cfg, "discourse": [s]}, since)) for s in cfg["discourse"]]
    feeds = [("google_news", "https://news.google.com/rss/search?hl=en-US&gl=US&ceid=US:en&q=" + urllib.parse.quote(q))
             for q in cfg["news_queries"]] + [(r["name"], r["url"]) for r in cfg["rss"]]
    jobs += [(n, lambda n=n, u=u: from_rss(n, u, since)) for n, u in feeds]

    def work(job):
        name, start = job
        got, stop = [], time.monotonic() + cfg.get("max_seconds_per_source", 60)
        # One failing source must not stop the others; it is reported in the digest instead.
        try:
            for source, url, load in start():
                if url in seen:
                    continue
                if time.monotonic() > stop:
                    errors.append(f"{name}: time limit reached, remaining items left for the next run")
                    break
                got.append((source, url, *load()))
        except Exception as e:
            errors.append(f"{name}: {type(e).__name__}: {e}")
        return got

    with ThreadPoolExecutor(max_workers=8) as ex:
        for got in ex.map(work, jobs):
            yield from got


def known(path):
    if not Path(path).exists():
        return set(), []
    rows = list(csv.DictReader(open(path, newline="", encoding="utf-8")))
    return {rules.norm_domain(r.get("domain", "")) for r in rows} - {""}, rows


def run(cfg, con, out, known_csv, today):
    since = (today - dt.timedelta(days=cfg["max_age_days"])).isoformat()
    errors, fresh, ai_used = [], [], 0
    seen = {r["url"] for r in con.execute("SELECT url FROM items")}
    for source, url, title, published, text in collect(cfg, since, errors, seen):
        if url in seen:  # the same article can match two news queries
            continue
        seen.add(url)
        pts, hits = rules.score(title, text)
        item = dict(url=url, source=source, title=title, published=published, text=text, first_seen=today.isoformat(),
                    rule_score=pts, signals=",".join(hits), assessment="{}", status="dropped")
        if pts >= cfg["min_rule_score"]:
            item["status"] = "review"
            if assess.available() and ai_used < cfg["max_ai_items_per_run"]:
                ai_used += 1
                try:
                    a = assess.assess(item)
                    item["assessment"] = json.dumps(a)
                    if not a["is_end_user_business"]:
                        item["status"] = "dropped"
                except Exception as e:
                    errors.append(f"assessment {url}: {type(e).__name__}: {e}")
        con.execute("INSERT INTO items VALUES(:url,:source,:title,:published,:text,:first_seen,:rule_score,:signals,:assessment,:status)", item)
        con.commit()
        if item["status"] == "review":
            fresh.append(item)
    domains, _ = known(known_csv)
    rows = [queue_row(r, domains) for r in con.execute(
        "SELECT * FROM items WHERE status='review' ORDER BY published DESC, rule_score DESC")]
    write_csv(out / "review_queue.csv", rows)
    new = [queue_row(i, domains) for i in sorted(fresh, key=lambda i: -i["rule_score"])]
    write_digest(out / f"digest-{today}.md", today, new, errors)
    push(new, errors)
    return new, errors


def queue_row(i, domains):
    a = json.loads(i["assessment"])
    row = {k: a.get(k, "") for k in QUEUE_COLS} | {k: i[k] for k in
          ("first_seen", "published", "signals", "rule_score", "title", "url", "source")}
    dup = rules.norm_domain(a.get("company_website", "")) in domains
    return row | {"review_status": "DUPLICATE of known company" if dup else "NEEDS HUMAN REVIEW"}


def safe(v):
    """Scraped text must not run as a spreadsheet formula."""
    return "'" + v if isinstance(v, str) and v[:1] in "=+-@\t\r" else v


def write_csv(path, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, QUEUE_COLS)
        w.writeheader()
        w.writerows({k: safe(v) for k, v in r.items()} for r in rows)


def write_digest(path, today, rows, errors):
    L = [f"# Lead signals, {today}", "", f"{len(rows)} new item(s) for review. None are verified or qualified.", ""]
    for r in rows[:20]:
        L += [f"- **{r['company_name'] or 'Company not stated'}** ({r['published']}, {r['signals']}): [{r['title']}]({r['url']})"]
        L += [f"  {r['problem']}"] if r["problem"] else []
    L += ["", "## Source errors", *(f"- {e}" for e in errors)] if errors else []
    path.write_text("\n".join(L) + "\n", encoding="utf-8")


def push(rows, errors):
    hook = os.environ.get("LEADWATCH_WEBHOOK_URL")
    if not (hook and rows):
        return
    body = json.dumps({"rows": [{k: safe(v) for k, v in r.items()} for r in rows]}).encode()
    headers = {"Content-Type": "application/json", "X-Leadwatch-Token": os.environ.get("LEADWATCH_WEBHOOK_TOKEN", "")}
    try:
        urllib.request.urlopen(urllib.request.Request(hook, body, headers), timeout=30)
    except Exception as e:
        errors.append(f"webhook: {type(e).__name__}: {e}")
        print("Webhook delivery failed; rows are still in review_queue.csv", file=sys.stderr)


def recheck(con, known_csv, today):
    """Report changed or missing source pages. A change means look again, not that the problem is solved."""
    changes = []
    rows = [r for r in known(known_csv)[1] if r.get("source_url", "").startswith("http")]

    def page(r):
        try:
            return strip(re.sub(r"(?s)<(script|style).*?</\1>", " ", fetch(r["source_url"], tries=1).decode("utf-8", "replace"))), None
        except Exception as e:
            return None, e

    with ThreadPoolExecutor(6) as pool:
        pages = list(pool.map(page, rows))
    for r, (text, err) in zip(rows, pages):
        url = r["source_url"]
        if err:
            changes.append((r["company"], url, f"unreachable: {err}"))
            continue
        h = hashlib.sha256(text.encode()).hexdigest()
        old = con.execute("SELECT hash FROM pages WHERE url=?", (url,)).fetchone()
        if old and old["hash"] != h:
            words = re.findall(r"resolved|backlog (?:is )?cleared|back to normal|position filled|solved", text, re.I)
            changes.append((r["company"], url, "changed" + (f"; possible resolution wording: {sorted({str(w) for w in words})}" if words else "")))
        con.execute("INSERT OR REPLACE INTO pages VALUES(?,?,?,?,?)",
                    (url, r["company"], h, today.isoformat(), today.isoformat() if old and old["hash"] != h else ""))
        con.commit()
    return changes


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("cmd", choices=["run", "recheck"])
    p.add_argument("--config", default=ROOT / "leadwatch/config.json")
    p.add_argument("--known", default=ROOT / "data/known_companies.csv")
    p.add_argument("--state", default=ROOT / "state/leadwatch.sqlite")
    p.add_argument("--out", type=Path, default=ROOT / "out")
    a = p.parse_args()
    con, today = db(a.state), dt.datetime.now(dt.timezone.utc).date()
    if a.cmd == "recheck":
        for c in recheck(con, a.known, today):
            print(" | ".join(c))
        return
    cfg = json.load(open(a.config))
    new, errors = run(cfg, con, a.out, a.known, today)
    print(f"{len(new)} new for review; {len(errors)} source error(s); model assessment {'on' if assess.available() else 'off (rules only)'}")
    for e in errors:
        print("  error:", e, file=sys.stderr)
    n_sources = len(cfg["discourse"]) + len(cfg["news_queries"]) + len(cfg["rss"])
    sys.exit(1 if len(errors) >= n_sources else 0)


if __name__ == "__main__":
    main()

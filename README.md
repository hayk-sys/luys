# Leadwatch

Watches public sources for businesses that ask for help with an operational problem, and puts them in a queue for a person to review. It never contacts anyone and never marks a lead as qualified.

## Status

| Part | State |
|---|---|
| Collection, rule filter, deduplication, queue CSV, digest | Working. Run by hand against live sources on 2026-12-29 |
| Recheck of known companies | Working for pages that allow automated reading. regulations.gov, BBB and ZoomInfo pages return 403 and need a manual look |
| Workbook, CSV and HubSpot CSV export | Working |
| AI assessment | Written, **not tested live** (no API key was available) |
| n8n to Google Sheets | Written, **not imported or tested** |
| Daily schedule | **Off.** Nothing runs unless you start it |
| Direct HubSpot sync | Not built. Import the CSV instead |

## Run it

```
pip install -r requirements.txt
python -m leadwatch.monitor run        # new signals -> out/review_queue.csv and out/digest-DATE.md
python -m leadwatch.monitor recheck    # reports known pages that changed or cannot be read
python -m leadwatch.build_workbook     # data/leads.json -> Excel, CSV and HubSpot CSV in out/
python -m pytest -q
```

`data/`, `state/` and `out/` are not committed because they hold contact details and history. Keep your own copy of `data/leads.json`.

## Turn on the daily run

1. **Cron:** `17 6 * * * cd /path/to/luys && python -m leadwatch.monitor run`
2. **GitHub Actions:** run `.github/workflows/leadwatch.yml` by hand once and check the output, then remove the comment marks on `schedule`. Schedules only run from the default branch. `data/known_companies.csv` is not in the repository, so a run there cannot skip companies you already know.

Check the first scheduled run before relying on it.

## Credentials (all optional)

| Variable | Purpose |
|---|---|
| `ANTHROPIC_API_KEY` | AI assessment. Locally, set the key; without it the rules still run |
| `LEADWATCH_MODEL` | Use a different model. The default needs 30-day data retention on your account |
| `LEADWATCH_WEBHOOK_URL`, `LEADWATCH_WEBHOOK_TOKEN` | Send new items to n8n |

Store them as environment variables or GitHub Actions secrets, never in the repository.

## n8n and Google Sheets

1. Import `n8n/leadwatch-review-queue.json`.
2. On the webhook, create a Header Auth credential named `X-Leadwatch-Token` with a long random value. Use the same value for `LEADWATCH_WEBHOOK_TOKEN`.
3. On the Google Sheets node, connect your account and paste the spreadsheet ID. Confirm the header row is set to 2.
4. Test with one item, then activate the workflow and set `LEADWATCH_WEBHOOK_URL` to its production URL.

If delivery fails, the rows are still in `out/review_queue.csv`.

## Cost

- Rules only: no charge. GitHub Actions uses your plan's included minutes.
- AI assessment: at most 40 items a run. Assuming 1,500 tokens in and 1,000 out per item at $4 and $20 per million, that is about $1 for a full run. Most runs have far fewer items.
- n8n: free if you host it yourself; the cloud version is paid.

## Sources

Set in `leadwatch/config.json`: five public Discourse forums, five Google News searches and any RSS feeds you add. To add one:

- **Discourse forum:** add its name and base URL to `discourse`.
- **RSS or Atom feed:** add it to `rss`, for example a Google Alerts feed.
- **News search:** add the query to `news_queries`.

Check the site's terms first. Do not add sites that block automated reading.

## How items are checked

1. Drop items older than 14 days, using the publication date.
2. Score wording with the rules in `leadwatch/rules.py`; drop sellers, job seekers and tenders.
3. Skip anything seen before, by URL and content. Companies match on normalized domain.
4. Optionally add an AI assessment. A quote that does not appear in the post is removed.
5. Mark every item `NEEDS HUMAN REVIEW`.

Before moving a company to MASTER DATABASE, confirm who it is, that the problem is current, that it can pay, and that contact is allowed. Do not try to identify anonymous authors.

Scoring gates and the 90+ checks are in `leadwatch/rules.py` and match the spreadsheet formulas.

## Errors

A failed source is listed in the digest and does not stop the others. Each source has a 60-second limit; what is left waits for the next run.

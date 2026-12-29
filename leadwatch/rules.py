"""Deterministic first pass. Decides what is worth a model call or a human look."""
import re
from urllib.parse import urlparse

SIGNALS = {
    "seeking_help": (4, r"help needed|looking for (an? |some)?(experienced |reliable )?(consultant|developer|partner|expert|specialist|company|agency)|recommend (a|an|someone)|need (someone|a consultant|an expert)|willing to pay|want to hire"),
    "failed_implementation": (3, r"(developer|agency|vendor|consultant) (left|quit|disappeared|stopped|failed)|migration (failed|went wrong)|implementation (failed|problems)|completely broken|keeps breaking"),
    "backlog": (3, r"backlog|weeks behind|overwhelmed|can(no|')t keep up|manual(ly)? (data )?entry|by hand|buried in"),
    "losing_revenue": (3, r"los(ing|t) (leads|customers|orders|revenue|money)|missed calls|unpaid invoices|orders (are )?(delayed|stuck|not syncing)"),
    "deadline": (2, r"urgent|asap|deadline|before (january|february|march|tax season)|go[- ]live|end of (the )?(month|year)"),
    "business_identity": (2, r"\b(i am|i'm|my name is)\b.{0,60}\b(owner|founder|general manager|president|ceo|coo|director)\b|we are an? [^.]{3,60}(company|firm|practice|brokerage|contractor|manufacturer|distributor)"),
}
# Sellers, subcontract listings, public procurement and jobs are out of scope.
EXCLUDE = re.compile(
    r"\[?for hire\]?|\[hiring\]|i build|i offer|free diagnos|white[- ]label|my services|available for (work|hire)|"
    r"pro bono|volunteer|request for proposal|\brfp\b|\brfq\b|\btender\b|disclosure: i|full disclosure|"
    r"upwork|fiverr|freelancer\.com|city council|school district|university of", re.I)


def score(title: str, text: str):
    body = f"{title}\n{text}"
    if EXCLUDE.search(body):
        return 0, []
    hits = [k for k, (_, rx) in SIGNALS.items() if re.search(rx, body, re.I)]
    return sum(SIGNALS[k][0] for k in hits), hits


def norm_domain(url: str) -> str:
    """'https://www.Acme.co.uk/x' and 'acme.co.uk' both become 'acme.co.uk'."""
    if not url:
        return ""
    host = urlparse(url if "//" in url else "//" + url).hostname or ""
    return host.lower().removeprefix("www.").rstrip(".")


GATES = {"severity": 18, "urgency": 15, "desire": 10, "capacity": 5, "outsourcing": 3, "access": 2}
CALL_NOW = {"severity": 24, "urgency": 20, "desire": 16, "outsourcing": 7}


CALL_CHECKS = ("phone_verified", "named_dm", "still_unresolved", "quick_demo", "contact_allowed")


def classify(s: dict, checks=()):
    """Total and classification. `checks` lists the CALL_CHECKS a person has confirmed."""
    total = sum(s[k] for k in GATES)
    if total < 60:
        return total, "EXCLUDE"
    if total < 70 or any(s[k] < v for k, v in GATES.items()):
        return total, "MONITOR ONLY"
    if total >= 90 and set(CALL_CHECKS) <= set(checks) and all(s[k] >= v for k, v in CALL_NOW.items()):
        return total, "CALL IMMEDIATELY"
    return total, "HIGH PRIORITY" if total >= 80 else "QUALIFIED"

"""Closed-invoice check through the Oracle Fusion REST API (receivablesInvoices, receivablesCreditMemos).
TESTING only, read-only (GET).

Why: a number that is not in the Open Item Report is either not in Oracle at all (NF-) or already paid / closed
(Metro SB INV-, Walmart DUP-). The Open Item Report cannot tell the two apart; Oracle can.

8 search strategies on the same API, each a different query (q parameter). Only TransactionNumber can be searched
on this resource (tested 01-Nov-2026: BillToCustomerNumber / TransactionDate in q give HTTP 400):
    S01 exact, 12 digits with leading zero      TransactionNumber = '025533536318'
    S02 exact, without leading zeros            TransactionNumber = '25533536318'
    S03 exact, as printed                       TransactionNumber = '325682028691 D'
    S04 SB INV- already created                 TransactionNumber LIKE 'SB INV-25533536318%'
    S05 DUP- already created                    TransactionNumber LIKE 'DUP-%25533536318%'
    S06 any prefix (NF-, SB INV-, DUP-, ...)    TransactionNumber LIKE '%-25533536318%'
    S07 last 12 digits (13-digit Costco)        TransactionNumber LIKE '%251700135815'
    S08 contains the number                     TransactionNumber LIKE '%25533536318%'
Which 3 go first is decided by the number's shape (PLAN): 10-12 digits, 13+ digits, letters, or short.

How many numbers are checked (check_many) - parallel, in two rounds:
    Round 1  batches   the first 3 strategies of up to ORACLE_BATCH_SIZE numbers go into ONE call (joined with OR;
                       a batch is also cut when its query reaches ORACLE_MAX_QUERY_CHARS). The batches run in
                       parallel (ORACLE_PARALLEL_WORKERS at a time). Each returned transaction is matched back to its
                       number locally.
    Round 2  fallback  numbers not found in round 1 are searched with their other strategies; up to
                       ORACLE_PARALLEL_WORKERS numbers at the same time, strategies in order inside one number (cheap
                       exact searches before the slow 'contains' searches); the first hit wins.
A failed batch is not lost: its numbers go through round 2 with all their strategies. Timeouts and HTTP 429 / 5xx are
retried. Answers are cached (ORACLE_CACHE_FILE), so a number is asked only once; errors are not cached.

Credit memos (added 04-Nov-2026): numbers the invoice search does not settle (not found, or only a similar number)
are searched again in receivablesCreditMemos (ORACLE_CM_RESOURCE, balance ORACLE_CM_FIELD_BALANCE =
TransactionBalanceDue), same strategies, same two rounds; ORACLE_SEARCH_CREDIT_MEMOS=false switches it off. An exact
hit wins (invoice first). Our own credit lines (NF-, SB INV-, DUP-, OP / SP, NAC) are credit memos too.

What the engines do with the answer (closed_status):
    closed     found by an exact / prefix search (S01-S06), dated on or before the payment date, balance 0 today
               -> Metro SB INV-<invoice>, Walmart DUP-<invoice>, Costco NF + note (no team rule seen)
    open       found, but Oracle still shows a balance (other bill-to / business unit?) -> NF + Review note
    (closed / open on another customer's account, or for another amount than paid: same status, plus a 'Check' note)
    later      found, but created after the payment date -> NF (it did not exist when Metro / Walmart paid)
    fuzzy      only the 'last 12 digits' / 'contains' searches found something -> NF + Review note
    not found  not in Oracle -> NF (checked)
    error      Oracle could not be asked -> NF provisional, as without the API
Switched on by Parameters COMMON.CLOSED_INVOICE_API (Y) when TESTING/.env exists; the environment variable
CLOSED_INVOICE_API=0 switches it off (the tests do this).

Commands (from the TESTING folder):
    python automation/oracle_closed_invoices.py --describe                 save the resource description (fields)
    python automation/oracle_closed_invoices.py --check 025533536318       search one number, show every call
    python automation/oracle_closed_invoices.py --check-file numbers.txt   many numbers (one per line), parallel
"""
import argparse
import base64
import json
import os
import re
import ssl
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

TESTING = Path(__file__).resolve().parent.parent
ENV_FILE = TESTING / ".env"
REQUIRED_SETTINGS = ("ORACLE_BASE_URL", "ORACLE_USERNAME", "ORACLE_PASSWORD")


def settings_source():
    """Where the Oracle login comes from: the .env file (local runs) or the ORACLE_* environment variables (Vercel:
    Project > Settings > Environment Variables). None = no login, the check is skipped."""
    if ENV_FILE.exists():
        return ".env"
    if all(os.environ.get(k) for k in REQUIRED_SETTINGS):
        return "environment variables"
    return None


# ---------------------------------------------------------------------------------------------- settings
def load_env(path=ENV_FILE):
    """KEY=VALUE lines of the .env file (no extra package needed); without the file, the ORACLE_* environment
    variables."""
    if Path(path) == ENV_FILE and not ENV_FILE.exists():
        return {k: v for k, v in os.environ.items() if k.startswith("ORACLE_")}
    env = {}
    for line in Path(path).read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip().strip('"').strip("'")
    return env


class Settings:
    def __init__(self, env):
        self.base = env["ORACLE_BASE_URL"].rstrip("/")
        self.url = f"{self.base}/fscmRestApi/resources/{env.get('ORACLE_API_VERSION', 'latest')}/" \
                   f"{env.get('ORACLE_RESOURCE', 'receivablesInvoices')}"
        self.user, self.password = env["ORACLE_USERNAME"], env["ORACLE_PASSWORD"]
        self.framework = env.get("ORACLE_REST_FRAMEWORK_VERSION", "2")
        self.timeout = float(env.get("ORACLE_TIMEOUT_SECONDS", 30))
        self.retries = int(env.get("ORACLE_RETRIES", 2))
        self.verify_ssl = env.get("ORACLE_VERIFY_SSL", "true").lower() != "false"
        self.primary = int(env.get("ORACLE_PRIMARY_STRATEGIES", 3))
        self.combine = env.get("ORACLE_COMBINE_PRIMARY", "true").lower() == "true"
        self.max_calls = int(env.get("ORACLE_MAX_CALLS_PER_INVOICE", 10))
        self.workers = max(1, int(env.get("ORACLE_PARALLEL_WORKERS", 5)))
        self.batch_size = max(1, int(env.get("ORACLE_BATCH_SIZE", 20)))
        self.max_q = int(env.get("ORACLE_MAX_QUERY_CHARS", 3000))
        self.page_size = int(env.get("ORACLE_PAGE_SIZE", 500))
        self.max_pages = int(env.get("ORACLE_MAX_PAGES", 5))
        self.f_trx = env.get("ORACLE_FIELD_TRX_NUMBER", "TransactionNumber")
        self.f_date = env.get("ORACLE_FIELD_DATE", "TransactionDate")
        self.f_balance = env.get("ORACLE_FIELD_BALANCE", "")
        self.fields = env.get("ORACLE_FIELDS", "")
        cache = env.get("ORACLE_CACHE_FILE", "")
        # on Vercel only /tmp is writable: the cache lives there (kept while the function instance stays warm)
        cache_dir = Path(tempfile.gettempdir()) if os.environ.get("VERCEL") else TESTING
        self.cache_file = (cache_dir / (Path(cache).name if os.environ.get("VERCEL") else cache)) if cache else None
        # credit memos are a second resource with their own balance field (tested 03-Nov-2026: the 11 closed lines
        # the invoice search missed are all credit memos, CreditMemoStatus Complete, TransactionBalanceDue 0)
        self.search_cm = env.get("ORACLE_SEARCH_CREDIT_MEMOS", "true").lower() == "true"
        self.cm_url = f"{self.base}/fscmRestApi/resources/{env.get('ORACLE_API_VERSION', 'latest')}/" \
                      f"{env.get('ORACLE_CM_RESOURCE', 'receivablesCreditMemos')}"
        self.cm_fields = env.get("ORACLE_CM_FIELDS", "")
        self.cm_balance = env.get("ORACLE_CM_FIELD_BALANCE", "TransactionBalanceDue")
        # ship-to of the transaction (02-Dec-2026, shown in the Note / Ship-to column): asked for even when the .env
        # field list does not name it. Tested on DEV: invoices ShipToSite (= Ship To Loc of the open item report),
        # credit memos ShipToCustomerSite (ShipToSite gives HTTP 400 there)
        self.fields = _with_field(self.fields, SHIP_TO_FIELD[INVOICE])
        self.cm_fields = _with_field(self.cm_fields, SHIP_TO_FIELD[CREDIT_MEMO])
        # source -> (url, fields, balance field, cache-key prefix); invoice keys stay as before (old cache valid)
        self.sources = {INVOICE: (self.url, self.fields, self.f_balance, ""),
                        CREDIT_MEMO: (self.cm_url, self.cm_fields, self.cm_balance, "CM|")}


INVOICE, CREDIT_MEMO = "invoice", "credit memo"
SHIP_TO_FIELD = {INVOICE: "ShipToSite", CREDIT_MEMO: "ShipToCustomerSite"}


def _with_field(fields, name):
    """Field list + name (an empty list already means every field)."""
    names = [f.strip() for f in fields.split(",") if f.strip()]
    return ",".join(names + [name]) if names and name not in names else fields


# ---------------------------------------------------------------------------------------------- number shapes
def digits(s):
    return re.sub(r"\D", "", str(s))


def significant(s):
    return digits(s).lstrip("0") or "0"


def norm(number):
    return re.sub(r"\s+", " ", str(number).strip()).upper()


def shape(number):
    """'numeric' (10-12 digits), 'long' (13+ digits), 'short' (< 10 digits), 'letters' (CM0117, 325682028691 D)."""
    n = str(number).strip()
    if not n.isdigit():
        return "letters"
    sig = len(significant(n))
    return "long" if sig > 12 else ("short" if sig < 10 else "numeric")


# best 3 first for each shape, then the rest in this order
PLAN = {
    "numeric": ["S01", "S02", "S03", "S04", "S05", "S06", "S08", "S07"],
    "long": ["S07", "S03", "S08", "S06", "S05", "S04", "S01", "S02"],
    "letters": ["S03", "S08", "S06", "S05", "S04", "S01", "S02", "S07"],
    "short": ["S03", "S02", "S08", "S06", "S05", "S04", "S01", "S07"],
}
EXACT = {"S01", "S02", "S03", "S04", "S05", "S06"}          # may decide 'closed'; S07 / S08 only go to Review


def _lit(s):
    """Quoted literal for the q parameter (single quotes doubled)."""
    return "'" + str(s).replace("'", "''") + "'"


def strategies(cfg, number):
    """{id: (description, q, (pattern, is_like))} for one number; a strategy that does not apply is left out."""
    raw = norm(number)
    sig = significant(raw)
    out = {}

    def trx(sid, text, pattern, like):
        out[sid] = (text, f"{cfg.f_trx} {'LIKE' if like else '='} {_lit(pattern)}", (pattern, like))

    if raw.isdigit() and len(sig) <= 12:
        trx("S01", "exact, 12 digits", sig.zfill(12), False)
        trx("S02", "exact, no leading zeros", sig, False)
    trx("S03", "exact, as printed", raw, False)
    if digits(raw):
        trx("S04", "SB INV- already created", "SB INV-" + sig + "%", True)
        trx("S05", "DUP- already created", "DUP-%" + sig + "%", True)
        trx("S06", "any prefix", "%-" + sig + "%", True)
        trx("S08", "contains the number", "%" + sig + "%", True)
    if len(sig) > 12:
        trx("S07", "last 12 digits", "%" + sig[-12:], True)
    return out


def matches(pattern, value):
    """Local version of the q condition (= or LIKE) to tell which number a batched answer belongs to."""
    text, like = pattern
    value = norm(value)
    if not like:
        return value == text
    rx = "".join(".*" if ch == "%" else "." if ch == "_" else re.escape(ch) for ch in text)
    return re.fullmatch(rx, value) is not None


def plan_for(cfg, number):
    """(available strategies, first round ids, fallback ids) for one number."""
    avail = strategies(cfg, number)
    order = [s for s in PLAN[shape(norm(number))] if s in avail]
    return avail, order[:cfg.primary], order[cfg.primary:]


# ---------------------------------------------------------------------------------------------- client
class OracleInvoices:
    """Thin read-only REST client; safe to use from several threads (one request per call)."""

    def __init__(self, cfg):
        self.cfg = cfg
        token = base64.b64encode(f"{cfg.user}:{cfg.password}".encode()).decode()
        self.headers = {"Authorization": f"Basic {token}", "Accept": "application/json",
                        "REST-Framework-Version": cfg.framework}
        self.ctx = None if cfg.verify_ssl else ssl._create_unverified_context()  # noqa: S323 (dev only, opt-in)
        self.calls = 0
        self._lock = threading.Lock()

    def get(self, url, params=None):
        full = url + ("?" + urllib.parse.urlencode(params, quote_via=urllib.parse.quote) if params else "")
        for attempt in range(self.cfg.retries + 1):
            with self._lock:
                self.calls += 1
            try:
                req = urllib.request.Request(full, headers=self.headers, method="GET")
                with urllib.request.urlopen(req, timeout=self.cfg.timeout, context=self.ctx) as r:
                    return json.loads(r.read().decode("utf-8"))
            except urllib.error.HTTPError as e:
                if e.code in (429, 500, 502, 503, 504) and attempt < self.cfg.retries:
                    time.sleep(2 ** attempt)                  # Oracle busy or rate limit: wait and retry
                    continue
                body = e.read().decode("utf-8", "replace")[:300]
                raise RuntimeError(f"HTTP {e.code}: {body}") from None
            except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
                if attempt < self.cfg.retries:                # network hiccup or a slow answer: try again
                    time.sleep(2 ** attempt)
                    continue
                raise RuntimeError(f"Cannot reach {self.cfg.base}: {getattr(e, 'reason', e)}") from None

    def _tag(self, items, source):
        """Mark each answer with its source and its balance, so classify() reads invoices and credit memos alike."""
        balance = self.cfg.sources[source][2]
        for it in items:
            it["_kind"], it["_balance"] = source, it.get(balance) if balance else None
        return items

    def query(self, q, limit=5, source=INVOICE):
        """First page only: enough to know whether a number exists."""
        url, fields = self.cfg.sources[source][:2]
        params = {"q": q, "onlyData": "true", "limit": str(limit)}
        if fields:
            params["fields"] = fields
        return self._tag(self.get(url, params).get("items", []), source)

    def query_all(self, q, source=INVOICE):
        """All pages (up to ORACLE_MAX_PAGES) for a batched query: every returned transaction is needed."""
        url, fields = self.cfg.sources[source][:2]
        items, offset = [], 0
        for _ in range(self.cfg.max_pages):
            params = {"q": q, "onlyData": "true", "limit": str(self.cfg.page_size), "offset": str(offset)}
            if fields:
                params["fields"] = fields
            page = self.get(url, params)
            items += page.get("items", [])
            if not page.get("hasMore"):
                break
            offset += self.cfg.page_size
        else:
            # answer cut off after ORACLE_MAX_PAGES: treating it as complete would lose numbers (04-Nov-2026, 17 Feb:
            # 025955731069 was past row 2,500), so the batch counts as failed and round 2 searches its numbers again
            raise RuntimeError(f"answer cut off after {self.cfg.max_pages * self.cfg.page_size} rows")
        return self._tag(items, source)

    def describe(self):
        return self.get(self.cfg.url + "/describe")


# ---------------------------------------------------------------------------------------------- the check
class ClosedInvoiceChecker:
    """found -> the transaction exists in Oracle; closed_status() turns that into closed / open / later / ..."""

    def __init__(self, env_path=ENV_FILE):
        self.cfg = Settings(load_env(env_path))
        self.api = OracleInvoices(self.cfg)
        self.cache = {}
        self._lock = threading.Lock()
        self.cache = self._read_cache()

    def _read_cache(self):
        """Cached answers; an unreadable file (another run writing it) just means asking Oracle again."""
        if not (self.cfg.cache_file and self.cfg.cache_file.exists()):
            return {}
        try:
            return json.loads(self.cfg.cache_file.read_text(encoding="utf-8"))
        except (ValueError, OSError):
            return {}

    def save_cache(self):
        """Merge with what other runs saved meanwhile, then replace the file in one step (no half-written file)."""
        if not self.cfg.cache_file:
            return
        self.cfg.cache_file.parent.mkdir(parents=True, exist_ok=True)
        with self._lock:
            merged = {**self._read_cache(), **self.cache}
            text = json.dumps(merged, indent=1, default=str)
        tmp = self.cfg.cache_file.with_name(f"{self.cfg.cache_file.stem}.{os.getpid()}.tmp")
        tmp.write_text(text, encoding="utf-8")
        os.replace(tmp, self.cfg.cache_file)

    # ---- one number: strategies in order -----------------------------------------------------------------
    def _search(self, steps, result, trace=None, source=INVOICE):
        """Run the steps one after another until one finds the transaction (first hit wins)."""
        for sid, q in steps:
            if result["calls"] >= self.cfg.max_calls:
                break
            result["calls"] += 1
            try:
                items = self.api.query(q, source=source)
            except RuntimeError as e:
                result["errors"].append(f"{sid}: {e}")
                if trace:
                    trace(sid, q, None, str(e))
                continue
            if trace:
                trace(sid, q, len(items), "")
            if items:
                result.update(found=True, strategy=sid, matches=items)
                break
        return result

    def _cached(self, ckey, source):
        """A cached answer is used unless it found the transaction before the ship-to was asked for (02-Dec-2026):
        those are asked again once, so the ship-to can be shown."""
        entry = self.cache.get(ckey)
        if entry is None:
            return False
        return not entry.get("found") or all(SHIP_TO_FIELD[source] in m for m in entry.get("matches") or [])

    def _sources(self):
        return [INVOICE, CREDIT_MEMO] if self.cfg.search_cm else [INVOICE]

    def check(self, number, use_cache=True, trace=None):
        """One number, every call shown with trace (used by --check): invoices, then credit memos if needed."""
        key = norm(number)
        per_source = {}
        for source in self._sources():
            if source != INVOICE and settled(per_source[INVOICE]):
                break
            ckey = self.cfg.sources[source][3] + key
            if use_cache and self._cached(ckey, source):
                per_source[source] = {**self.cache[ckey], "from_cache": True}
                continue
            if trace:
                print(f"  -- {source}s --")
            avail, first, rest = plan_for(self.cfg, key)
            result = {"number": key, "found": False, "strategy": None, "matches": [], "calls": 0, "errors": [],
                      "source": source}
            steps = ([("+".join(first), " OR ".join(avail[s][1] for s in first))]
                     if self.cfg.combine and len(first) > 1 else [(s, avail[s][1]) for s in first])
            steps += [(s, avail[s][1]) for s in rest]
            self._search(steps, result, trace, source)
            if not result["errors"]:          # only definite answers are cached
                self.cache[ckey] = result
            per_source[source] = result
        return merge_sources(per_source)

    # ---- many numbers: round 1 batched + parallel, round 2 fallback in parallel ------------------------
    def _batches(self, todo):
        """Group the numbers' first-round conditions into batches of at most batch_size numbers and max_q chars."""
        batches, cur, size = [], [], 0
        for key, (avail, first, _) in todo.items():
            part = " OR ".join(avail[s][1] for s in first)
            if cur and (len(cur) >= self.cfg.batch_size or size + len(part) + 4 > self.cfg.max_q):
                batches.append(cur)
                cur, size = [], 0
            cur.append(key)
            size += len(part) + 4
        if cur:
            batches.append(cur)
        return batches

    def _run_batch(self, keys, todo, source=INVOICE):
        """One call for a batch; returns {key: (strategy, [items])} for the numbers found, or raises."""
        items = self.api.query_all(" OR ".join(todo[k][0][s][1] for k in keys for s in todo[k][1]), source)
        found = {}
        for k in keys:
            avail, first, _ = todo[k]
            for s in first:                                   # first strategy in the plan order wins
                hits = [it for it in items if matches(avail[s][2], it.get(self.cfg.f_trx, ""))]
                if hits:
                    found[k] = (s, hits)
                    break
        return found

    def check_many(self, numbers, progress=None):
        """numbers: iterable of transaction numbers -> {normalised number: result}. Invoices first; the numbers the
        invoice search did not settle (not found, or only a similar number) are then searched in the credit memos,
        with the same two parallel rounds. Saves the cache after each source."""
        keys = list(dict.fromkeys(norm(n) for n in numbers))
        per_source = {INVOICE: self._check_source(keys, INVOICE, progress)}
        if self.cfg.search_cm:
            need = [k for k in keys if not settled(per_source[INVOICE][k])]
            per_source[CREDIT_MEMO] = self._check_source(need, CREDIT_MEMO, progress) if need else {}
        return {k: merge_sources({s: r[k] for s, r in per_source.items() if k in r}) for k in keys}

    def _check_source(self, keys, source, progress=None):
        """The two parallel rounds on one resource (invoices or credit memos)."""
        prefix = self.cfg.sources[source][3]
        results, todo = {}, {}
        for key in keys:
            if self._cached(prefix + key, source):
                results[key] = {**self.cache[prefix + key], "from_cache": True}
                continue
            avail, first, rest = plan_for(self.cfg, key)
            # broad searches ('%...': any prefix, last 12 digits, contains) can return thousands of rows and push the
            # other numbers of a batch past the page limit: they run in round 2, one number at a time
            broad = [s for s in first if avail[s][2][1] and avail[s][2][0].startswith("%")]
            todo[key] = (avail, [s for s in first if s not in broad], broad + rest)
            results[key] = {"number": key, "found": False, "strategy": None, "matches": [], "calls": 0,
                            "errors": [], "source": source}
        if not todo:
            return results

        # round 1: batched first-round searches, batches in parallel
        batches = self._batches(todo)
        failed = set()
        with ThreadPoolExecutor(max_workers=self.cfg.workers) as pool:
            futures = {pool.submit(self._run_batch, b, todo, source): b for b in batches}
            for fut, keys in futures.items():
                try:
                    found = fut.result()
                except RuntimeError as e:
                    failed.update(keys)                       # round 2 tries these numbers with all strategies
                    for k in keys:
                        results[k]["errors"].append(f"batch: {e}")
                    continue
                for k in keys:
                    results[k]["calls"] += 1 / len(keys)     # one call shared by the batch
                for k, (sid, hits) in found.items():
                    results[k].update(found=True, strategy=sid, matches=hits)
        if progress:
            progress(f"  closed-invoice API ({source}s) round 1: {len(batches)} batch call(s), "
                     f"{sum(1 for k in todo if results[k]['found'])} of {len(todo)} found")

        # round 2: fallback strategies, numbers in parallel, strategies in order inside one number
        def fallback(k):
            avail, first, rest = todo[k]
            ids = (first + rest) if k in failed else rest
            return self._search([(s, avail[s][1]) for s in ids], results[k], source=source)

        pending = [k for k in todo if not results[k]["found"]]
        with ThreadPoolExecutor(max_workers=self.cfg.workers) as pool:
            list(pool.map(fallback, pending))
        if progress:
            progress(f"  closed-invoice API ({source}s) round 2: {len(pending)} number(s), "
                     f"{sum(1 for k in pending if results[k]['found'])} found")

        for k in todo:
            results[k]["calls"] = round(results[k]["calls"], 2)
            # a failed batch was repeated in round 2, so only round-2 errors make the answer uncertain
            if not any(not e.startswith("batch:") for e in results[k]["errors"]):
                results[k]["errors"] = []
                self.cache[prefix + k] = dict(results[k])
        self.save_cache()
        return results


def settled(result):
    """True when an exact search found the number (a 'similar number only' answer is not settled)."""
    return bool(result and result["found"] and set(str(result["strategy"]).split("+")) & EXACT)


def merge_sources(per_source):
    """One answer from the invoice and credit-memo answers: an exact hit wins (invoice first), then a similar
    number (invoice first); not found only when every source answered; an error otherwise."""
    rows = [per_source[s] for s in (INVOICE, CREDIT_MEMO) if per_source.get(s)]
    for test in (settled, lambda r: r["found"]):
        hit = next((r for r in rows if test(r)), None)
        if hit:
            return hit
    errors = [e for r in rows for e in r.get("errors", [])]
    base = dict(rows[0]) if rows else {"found": False, "strategy": None, "matches": [], "calls": 0}
    base["errors"] = errors
    return base


# ---------------------------------------------------------------------------------------------- engine hook
def api_checker(params):
    """ClosedInvoiceChecker when the API is switched on (Parameters COMMON.CLOSED_INVOICE_API, TESTING/.env present,
    environment variable CLOSED_INVOICE_API not '0'), otherwise None."""
    if os.environ.get("CLOSED_INVOICE_API", "") == "0" or not params["COMMON"].get("CLOSED_INVOICE_API"):
        return None
    if not settings_source():
        print("  Closed-invoice API: no Oracle login (.env next to automation/ or ORACLE_* environment variables), "
              "check skipped")
        return None
    return ClosedInvoiceChecker()


def classify(cfg, result, pay_date):
    """One check result -> {'status': closed | open | later | fuzzy | not found | error, 'trx', 'date', 'balance'}."""
    if not result or not result["found"]:
        return {"status": "error" if result and result["errors"] else "not found"}
    m = result["matches"]

    def facts(x):
        bal = x["_balance"] if "_balance" in x else (x.get(cfg.f_balance) if cfg.f_balance else None)
        return {"trx": x.get(cfg.f_trx), "date": x.get(cfg.f_date), "balance": bal,
                "kind": x.get("_kind", INVOICE), "type": x.get("TransactionType"),
                "bill_to": x.get("BillToCustomerNumber"), "amount": x.get("EnteredAmount"),
                "ship_to": x.get(SHIP_TO_FIELD[INVOICE]) or x.get(SHIP_TO_FIELD[CREDIT_MEMO])}

    if not set(str(result["strategy"]).split("+")) & EXACT:
        return {"status": "fuzzy", **facts(m[0])}
    day = pay_date.isoformat() if pay_date else "9999-12-31"
    # a reference with a prefix (SB INV- / DUP- / NF-...: S04-S06) dated on the payment date itself is that day's own
    # booking (on a replay of old payments Oracle already holds the team's upload), so it must be older than the day
    own_ref = set(str(result["strategy"]).split("+")) <= {"S04", "S05", "S06"}
    dated = [x for x in m if (str(x.get(cfg.f_date) or "") < day if own_ref else str(x.get(cfg.f_date) or "") <= day)]
    if not dated:
        return {"status": "later", **facts(m[0])}
    info = facts(dated[0])
    try:
        still_open = info["balance"] not in (None, "") and abs(float(info["balance"])) > 0.005
    except (TypeError, ValueError):
        still_open = False
    return {"status": "open" if still_open else "closed", **info}


def closed_status(checker, numbers, pay_date, own_billtos=None, paid=None):
    """{number as given: classify(...)} for the numbers; {} when the checker is off or Oracle cannot be asked.
    own_billtos: the customer's bill-to accounts; paid: {number: amount paid}. A closed / open answer on another
    account, or for another amount, keeps its status (the team books it the same way) but is flagged for review."""
    numbers = [n for n in dict.fromkeys(str(x) for x in numbers if str(x).strip())]
    if checker is None or not numbers:
        return {}
    try:
        res = checker.check_many(numbers, progress=print)
    except Exception as e:  # noqa: BLE001 - the run must go on without the API
        print(f"  Closed-invoice API not used: {e}")
        return {}
    own = {str(b).strip() for b in (own_billtos or [])}
    out = {}
    for n in numbers:
        info = classify(checker.cfg, res.get(norm(n)), pay_date)
        if info["status"] in ("closed", "open"):
            if own and info.get("bill_to") and str(info["bill_to"]).strip() not in own:
                info["other_account"] = True
            p = (paid or {}).get(n)
            try:
                if p is not None and info.get("amount") is not None \
                        and abs(abs(float(p)) - abs(float(info["amount"]))) > 0.005:
                    info["amount_differs"], info["paid"] = True, float(p)
            except (TypeError, ValueError):
                pass
        out[n] = info
    return out


def note_for(info):
    """Short text for the Note column."""
    if not info:
        return ""
    s = info["status"]
    what = f"{info.get('kind', INVOICE)} " if info.get("trx") else ""
    where = (f"{what}{info.get('trx')} dated {info.get('date')}, balance {info.get('balance')}"
             + (f", ship-to {info.get('ship_to')}" if info.get("ship_to") else "")
             if info.get("trx") else "")
    text = {"closed": f"Oracle (API): {where} -> closed. ",
            "open": f"Oracle (API): {where} -> still open in Oracle (other bill-to / business unit?): check. ",
            "later": f"Oracle (API): {where} -> created after the payment date. ",
            "fuzzy": f"Oracle (API): only a similar number found ({where}): check. ",
            "not found": "Oracle (API): not in Oracle. ",
            "error": "Oracle (API) could not be asked: provisional. "}.get(s, "")
    if info.get("other_account"):
        text += f"Check: it is on another customer's account ({info.get('bill_to')}). "
    if info.get("amount_differs"):
        text += f"Check: Oracle amount {info.get('amount')} vs paid {info.get('paid')}. "
    return text


def main():
    ap = argparse.ArgumentParser(description="Closed-invoice check through the Oracle REST API (TESTING)")
    ap.add_argument("--describe", action="store_true", help="save the receivablesInvoices description to Output/")
    ap.add_argument("--check", help="one transaction number to search (every call shown)")
    ap.add_argument("--check-file", help="text file with one transaction number per line (parallel check)")
    ap.add_argument("--no-cache", action="store_true")
    a = ap.parse_args()
    checker = ClosedInvoiceChecker()
    if a.no_cache:
        checker.cache = {}
    if a.describe:
        d = checker.api.describe()
        out = TESTING / "Output" / "receivablesInvoices_describe.json"
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(d, indent=1), encoding="utf-8")
        print(f"Saved: {out}")
    if a.check:
        def trace(sid, q, n, err):
            print(f"  {sid:12} {('ERROR ' + err) if err else f'{n} found'}\n               q = {q}")

        r = checker.check(a.check, use_cache=not a.no_cache, trace=trace)
        checker.save_cache()
        print(f"{r.get('number', norm(a.check))}: "
              f"{'FOUND by ' + r['strategy'] + ' (' + r.get('source', INVOICE) + 's)' if r['found'] else 'not found'} "
              f"({r['calls']} call(s){', from cache' if r.get('from_cache') else ''})")
        for m in r["matches"]:
            print("   ", m)
    if a.check_file:
        nums = [ln.strip() for ln in Path(a.check_file).read_text(encoding="utf-8").splitlines() if ln.strip()]
        started = time.perf_counter()
        res = checker.check_many(nums, progress=print)
        for k, r in res.items():
            print(f"  {k:24} {'FOUND by ' + str(r['strategy']) if r['found'] else 'not found':20}"
                  f"{' (cache)' if r.get('from_cache') else ''}"
                  f"{'  ERRORS: ' + '; '.join(r['errors']) if r['errors'] else ''}")
        print(f"{len(res)} number(s), {checker.api.calls} API call(s), {time.perf_counter() - started:.1f}s")
    if not (a.describe or a.check or a.check_file):
        ap.print_help()


if __name__ == "__main__":
    sys.exit(main())

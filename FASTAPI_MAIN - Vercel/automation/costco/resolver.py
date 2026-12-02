"""Costco variance resolution engine (rule ladder of 10-Nov-2026, tested on 40 sample payments).

Replaces the manual "mark red / sort / try +1, +2 / search ship-to and date / add rows until the variance is 0"
work. Every document it attaches is logged with the rule that justified it, and an open item is never used twice.

Search window (C-25, query sheet 24-Nov, answer 25-Nov-2026). Every line picks ONE window, the first step that has
open items left, and every rule below searches only that window (Costco pays the other items later):
  step 1  the paid invoice's ship-to, the paid invoice's date in Oracle
  step 2  only if step 1 has nothing: the same ship-to, up to REDUCE_DAYS_BACK days EARLIER
  step 3  only if steps 1 and 2 have nothing: the store's other ship-tos (same store number), the same date
          (SEARCH_STORE_SAME_DATE)
In step 2 the older items may reduce the variance but never close it exactly (query row 7 'No', confirmed 25-Nov):
the exact rules (R1, R2, R2b, R5, R8b) are skipped and R6 does not take an item that leaves exactly 0.
The engine runs two passes: pass 1 (resolve) for every paid line first, pass 2 (second_pass) afterwards only for lines
still above the write-off tolerance, so an item cannot be taken before its own line.

Pass 1 (resolve), stops as soon as the variance is 0:
  exact   R1  C-12  neighbour x+-n (n = 1..NEIGHBOUR_EXACT_RANGE, closest number first) that makes it exactly 0
          R2  C-13  by amount in the window: any open item / set that makes it exactly 0 (closest invoice numbers
                    first; no overshoot, P-02; any size, P-07)
  partial R2b C-22  smallest set of 2..SET_TO_WO_MAX items leaving a rest within tolerance -> write-off
          R4  C-12  x+-1/2 neighbour (NEIGHBOUR_OFFSETS) closest to 0, may go past 0; exact again (max 2 rounds)
          R5  C-14  one item that leaves a rest within tolerance
          R6  C-14  items by amount, one by one, closest to 0 first (P-06); past 0 allowed when the rest gets smaller
                    (REDUCE_PAST_ZERO); exact again after each; MAX_REDUCE_ITEMS (0 = no limit, query sheet 24-Nov)
Pass 2 (second_pass), only lines still above tolerance (would be SP / OP):
          R8a C-23  exact by amount up to CLOSE_DAYS_BACK days back; -1 = off (query sheet 24-Nov: an OP is not
                    closed with older-dated items)
          R8b C-24  one item of a same-date window that goes past 0 and leaves at most CLOSE_CROSS_PCT of the gap
What is left: 0 Resolved, within tolerance WO (C-15), otherwise SP / OP (C-16), decided by the engine.
"""
from datetime import timedelta
from itertools import combinations, permutations
from math import comb

# P-07: combinations of any size are tried (help doc: '2, 4 or more'); past 4 documents the search stops once it
# would try more than this many combinations, so a ship-to with many open items on one day cannot slow the run down
SEARCH_BUDGET = 50_000


def _greedy_order(var, combo, start):
    """One order for 5+ documents (trying every order would be too slow): each step attaches the document that
    leaves the gap closest to 0 while it stays within the starting gap; None if no such order is found."""
    v, left, order = var, list(combo), []
    while left:
        ok = [d for d in left if abs(round(v - d["due"], 2)) <= start]
        if not ok:
            return None
        d = min(ok, key=lambda x: abs(v - x["due"]))
        v = round(v - d["due"], 2)
        left.remove(d)
        order.append(d)
    return order


def fits(var, combo, eps):
    """True if the documents can be attached in some order without the gap ever getting bigger than at the
    start (P-02: the team does not close a 13.82 gap with +225.00 and -211.18 in pass 1)."""
    start = abs(var) + eps
    orders = permutations(combo) if len(combo) <= 4 else [_greedy_order(var, combo, start)]
    for order in orders:                               # up to 4 documents: every order (at most 24)
        if order is None:
            return False
        v, ok = var, True
        for d in order:
            v = round(v - d["due"], 2)
            if abs(v) > start:
                ok = False
                break
        if ok:
            return True
    return False


class Resolver:
    def __init__(self, oi, used, P):
        self.oi, self.used = oi, used
        pk = P["COSTCO"]
        self.eps = P["COMMON"]["AMOUNT_EPSILON"]
        self.tol, self.incl = pk["WO_TOLERANCE"], pk["WO_INCLUSIVE"]
        self.offsets = pk["NEIGHBOUR_OFFSETS"]
        self.exact_range = int(pk.get("NEIGHBOUR_EXACT_RANGE", 10))
        self.max_comb = int(pk["MAX_COMBINATION"])
        self.max_cand = pk["MAX_CANDIDATES"]
        self.days_back = int(pk["REDUCE_DAYS_BACK"])
        self.store_step = bool(pk.get("SEARCH_STORE_SAME_DATE", True))
        self.windows = {}                                  # key of the paid line -> its C-25 window
        self.max_reduce = int(pk["MAX_REDUCE_ITEMS"])
        self.set_wo_max = int(pk.get("SET_TO_WO_MAX", 3))
        self.past_zero = bool(pk.get("REDUCE_PAST_ZERO", True))
        self.close_days = int(pk.get("CLOSE_DAYS_BACK", 3))
        self.cross_pct = float(pk.get("CLOSE_CROSS_PCT", 0.01))

    def within_tol(self, amount):
        return abs(amount) <= self.tol + 1e-9 if self.incl else abs(amount) < self.tol - 1e-9

    def _pool(self, ship_tos, dt):
        out = []
        for s in ship_tos:
            out += [d for d in self.oi.by_shipto_date.get((s, dt), []) if d["id"] not in self.used]
        return out

    def window(self, key, ship_tos, store, dt):
        """C-25: the first search step with open items left -> {'parts': [(ship-tos, date)], 'label', 'older'}.
        Chosen once per paid line (pass 2 uses the same window)."""
        if key in self.windows:
            return self.windows[key]
        win = {"parts": [], "label": "nothing open in the search window", "older": False}
        if dt is not None:
            earlier = [(ship_tos, dt - timedelta(days=b)) for b in range(1, self.days_back + 1)]
            others = set(self.oi.store_shiptos.get(store, set())) - set(ship_tos) if store else set()
            if self._pool(ship_tos, dt):
                win = {"parts": [(ship_tos, dt)], "label": "same ship-to, same date", "older": False}
            elif earlier and any(self._pool(s, d) for s, d in earlier):
                win = {"parts": earlier, "label": f"same ship-to, up to {self.days_back} day(s) earlier",
                       "older": True}
            elif self.store_step and others and self._pool(others, dt):
                win = {"parts": [(others, dt)], "label": f"same store {store} (other ship-to), same date",
                       "older": False}
        self.windows[key] = win
        return win

    def _wpool(self, win):
        """Unused open items of a window, nearer dates first."""
        out = []
        for s, d in win["parts"]:
            out += self._pool(s, d)
        return out

    @staticmethod
    def _in_window(win, d):
        return any(d["ship_to"] in s and d["date"] == dd for s, dd in win["parts"])

    def _subsets(self, cands, target, overshoot=False):
        """Smallest set of candidates whose open amounts sum to target; (solution, count). Without overshoot the set
        must fit (P-02). MAX_COMBINATION 0 = no fixed limit (P-07): sizes 1-4 always, larger within SEARCH_BUDGET."""
        cands = cands[: self.max_cand]
        tried = 0
        for k in range(1, len(cands) + 1):
            tried += comb(len(cands), k)
            if (self.max_comb and k > self.max_comb) or (k > 4 and tried > SEARCH_BUDGET):
                break
            found = []
            for combo in combinations(cands, k):
                if abs(sum(d["due"] for d in combo) - target) < self.eps and \
                        (overshoot or fits(target, combo, self.eps)):
                    found.append(combo)
                    if len(found) > 1:
                        break
            if found:
                return list(found[0]), len(found)
        return None, 0

    def _start(self, key, paid, docs):
        """Shared state of one search: variance, result lists, take(), distance in invoice numbers."""
        st = {"var": round(paid - sum(d["due"] for d in docs), 2), "added": [], "log": [], "notes": []}
        num = int(key) if key.isdigit() else None

        def take(d, rule):
            before = st["var"]
            st["var"] = round(st["var"] - d["due"], 2)
            self.used.add(d["id"])
            st["added"].append(d)
            st["log"].append({"Rule": rule, "Doc Trx": d["trx"], "Doc Date": d["date"], "Doc Ship-to": d["ship_to"],
                              "Doc Open Amount": d["due"], "Variance Before": before, "Variance After": st["var"]})

        def dist(d):
            k = str(d.get("key", ""))
            return abs(int(k) - num) if num is not None and k.isdigit() else 10 ** 12

        return st, num, take, dist

    def _result(self, st):
        return st["added"], st["log"], st["var"], st["notes"]

    def resolve(self, key, paid, docs, ship_tos, dt, store=""):
        """Pass 1: attach open items until the variance is 0 (or nothing more helps).
        key: R12 of the paid invoice; docs: documents already attached (primary); ship_tos: ship-to of the paid
        invoice; dt: the paid invoice's date; store: its store number. Every rule searches only the line's C-25
        window. Returns (added, log, variance, notes)."""
        st, num, take, dist = self._start(key, paid, docs)
        if abs(st["var"]) < self.eps or dt is None:
            return self._result(st)
        win = self.window(key, ship_tos, store, dt)
        where = win["label"]
        if not win["parts"]:
            return self._result(st)
        if win["older"] or "store" in where:
            st["notes"].append(f"Search window: {where} (C-25)")
        exact_offs = [o for n in range(1, self.exact_range + 1) for o in (n, -n)]

        def neighbours(offsets):
            out = []
            if num is None:
                return out
            for off in offsets:
                for d in self.oi.by_key.get(str(num + off).zfill(12), []):
                    if d["id"] in self.used or not self._in_window(win, d):
                        continue
                    out.append((off, d))
            return out

        def exact():
            if win["older"]:                                   # older items never close a line exactly (C-25)
                return False
            for off, d in neighbours(exact_offs):                                              # R1
                if abs(st["var"] - d["due"]) < self.eps:
                    take(d, f"C-12 R1 Neighbour x{off:+d}: exact, {where}")
                    return True
            pool = sorted(self._wpool(win), key=dist)                                          # R2
            sol, n = self._subsets(pool, st["var"])
            if sol:
                for d in sol:
                    take(d, f"C-13 R2 {len(sol)} open item(s) by amount: exact, {where}")
                if n > 1:
                    st["notes"].append("More than one set fits; the one with the closest invoice numbers used, "
                                       "please verify")
                return True
            return False

        if exact():
            return self._result(st)

        if self.set_wo_max >= 2 and not win["older"] and not self.within_tol(st["var"]):       # R2b
            pool = sorted(self._wpool(win), key=dist)[: self.max_cand]
            best = None
            for k in range(2, self.set_wo_max + 1):
                for combo in combinations(pool, k):
                    rest = round(st["var"] - sum(d["due"] for d in combo), 2)
                    if abs(rest) >= self.eps and self.within_tol(rest):
                        score = (abs(rest), sum(dist(d) for d in combo))
                        if best is None or score < best[0]:
                            best = (score, combo)
                if best:
                    break                                                   # smallest set first
            if best:
                for d in best[1]:
                    take(d, f"C-22 R2b {len(best[1])} open item(s) leave a rest within tolerance: {where}")
                st["notes"].append("Set of open items leaves a write-off-sized rest (C-22), please verify")
                return self._result(st)

        for _ in range(2):                                                                      # R4
            best = None
            for off, d in neighbours(self.offsets):
                new = round(st["var"] - d["due"], 2)
                if abs(new) < abs(st["var"]) - self.eps and (best is None or abs(new) < best[0]):
                    best = (abs(new), d, off)
            if not best:
                break
            take(best[1], f"C-12 R4 Neighbour x{best[2]:+d}: partial (may cross 0)")
            if abs(st["var"]) < self.eps or exact():
                return self._result(st)

        if not win["older"] and not self.within_tol(st["var"]):                                 # R5
            best = None
            for d in self._wpool(win):
                new = round(st["var"] - d["due"], 2)
                if self.within_tol(new) and abs(new) < abs(st["var"]) - self.eps and \
                        (best is None or abs(new) < best[0]):
                    best = (abs(new), d)
            if best:
                take(best[1], "C-14 R5 One open item leaves a rest within tolerance")

        n_reduce = 0                                                                            # R6
        while not self.within_tol(st["var"]) and (not self.max_reduce or n_reduce < self.max_reduce):
            var, best = st["var"], None
            for d in sorted(self._wpool(win), key=dist):
                new = round(var - d["due"], 2)
                if win["older"] and abs(new) < self.eps:      # an older item may reduce, never close exactly
                    continue
                if abs(new) < abs(var) - self.eps and (self.past_zero or new * var >= 0 or self.within_tol(new)) \
                        and (best is None or abs(new) < best[0]):
                    best = (abs(new), d)
            if not best:
                break
            crossed = (var - best[1]["due"]) * var < 0
            back = (dt - best[1]["date"]).days if best[1]["date"] else 0
            when = where if not back else f"{where}: {back} day(s) earlier"
            take(best[1], "C-14 R6" + ("x Reduce by amount, past 0 to a smaller rest" if crossed
                                       else " Reduce by amount towards 0") + f": {when}")
            n_reduce += 1
            if abs(st["var"]) < self.eps or exact():
                break
        if n_reduce:
            st["notes"].append(f"{n_reduce} open item(s) of the ship-to added to reduce the variance (P-06), "
                               "please verify")
        return self._result(st)

    def second_pass(self, key, paid, docs, ship_tos, dt):
        """Pass 2, only for lines still above tolerance after every line's pass 1 (they would be SP / OP).
        docs: the primary and everything pass 1 attached. Returns (added, log, variance, notes)."""
        st, num, take, dist = self._start(key, paid, docs)
        if dt is None or self.within_tol(st["var"]):
            return self._result(st)
        win = self.windows.get(key) or {"parts": [(ship_tos, dt)], "label": "same ship-to, same date", "older": False}
        kind = "OP" if st["var"] > 0 else "SP"
        if self.close_days >= 0:                                                                # R8a
            pool = []
            for back in range(self.close_days + 1):
                pool += sorted(self._pool(ship_tos, dt - timedelta(days=back)), key=dist)   # nearer dates first
            sol, _ = self._subsets(pool, st["var"], overshoot=True)
            if sol:
                for d in sol:
                    back = (dt - d["date"]).days if d["date"] else 0
                    take(d, f"C-23 R8a {kind} closed exactly: {len(sol)} open item(s), same ship-to, "
                            + ("same date" if not back else f"{back} day(s) back"))
                st["notes"].append(f"{kind} closed exactly (C-23; may use a pair bigger than the gap or older "
                                   "dates), please verify")
                return self._result(st)
        if self.cross_pct > 0 and win["parts"] and not win["older"]:                           # R8b
            best = None
            for d in sorted(self._wpool(win), key=dist):
                new = round(st["var"] - d["due"], 2)
                if new * st["var"] < 0 and abs(new) <= self.cross_pct * abs(st["var"]) and \
                        (best is None or abs(new) < best[0]):
                    best = (abs(new), d)
            if best:
                take(best[1], f"C-24 R8b {kind} reduced past 0: one open item leaves a rest of at most "
                              f"{self.cross_pct:.0%}, {win['label']}")
                st["notes"].append(f"{kind} turned into a small rest (C-24), please verify")
        return self._result(st)

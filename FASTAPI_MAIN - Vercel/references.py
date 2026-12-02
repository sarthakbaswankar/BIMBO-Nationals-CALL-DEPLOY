"""Reference naming (NF-, SB INV-, SP/OP, NAC, DISC-) and automatic -1/-2 suffixing."""
import re


def norm_ref(ref):
    """Comparable form of a reference: upper case, single spaces, no leading zeros
    in numbers, so 'NF-026866321582' and 'NF-26866321582' are the same reference."""
    s = re.sub(r"\s+", " ", str(ref).upper().strip())
    if s.isdigit():
        return s.lstrip("0") or "0"
    m = re.match(r"^(NF-|SB INV-)0*(\d+)(.*)$", s)
    if m:
        return m.group(1) + m.group(2) + m.group(3)
    return s


class RefRegistry:
    """Hands out references that exist neither in Oracle nor earlier in this run."""

    def __init__(self, existing_refs, style="number", work_date=None):
        self.existing = set(existing_refs)
        self.created = set()
        self.style = style
        self.work_date = work_date

    def exists(self, ref):
        return norm_ref(ref) in self.existing

    def _taken(self, ref):
        n = norm_ref(ref)
        return n in self.existing or n in self.created

    def make(self, base):
        """Return (reference, suffixed?).
        style 'number': -1, -2 ...   style 'date': -MMDDYY, -MMDDYY-1 ...
        style 'mmdd' (Costco, P-08): a reference already in Oracle gets today's date -MMDD (151-022126-OP-0324);
        one used earlier in this run gets -1, -2 (1747-010426-OP-1), as the team does."""
        original = base
        if self.style == "mmdd" and self.work_date and norm_ref(base) in self.existing:
            base = f"{base}-{self.work_date:%m%d}"
        cand, n = base, 0
        while self._taken(cand):
            n += 1
            if self.style == "date" and self.work_date:
                tag = self.work_date.strftime("%m%d%y")
                cand = f"{base}-{tag}" if n == 1 else f"{base}-{tag}-{n - 1}"
            else:
                cand = f"{base}-{n}"
        self.created.add(norm_ref(cand))
        return cand, cand != original

    def renumber(self, ref, base):
        """Replace `ref` (from make) by base-1, base-2 ... (Loblaws: when -MMDD makes the name too long)."""
        self.created.discard(norm_ref(ref))
        n = 1
        while self._taken(f"{base}-{n}"):
            n += 1
        self.created.add(norm_ref(f"{base}-{n}"))
        return f"{base}-{n}"

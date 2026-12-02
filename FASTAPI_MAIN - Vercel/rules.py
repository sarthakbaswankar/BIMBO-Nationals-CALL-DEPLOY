"""Rules shared by the customers: write-off tolerance, region from the invoice number, number similarity.

Customer engines keep only what is particular to them; these helpers hold the parts every team uses the same way.
(Loblaws uses them; Metro, Costco and Walmart still carry their own copies of the first two.)
"""
import re

PATTERN_FIRST_DIGIT = {"1": "Atlantic", "2": "Western", "3": "Quebec"}


def within_tolerance(amount, tol, inclusive=True):
    """Write-off test used by every customer (Metro +/-10, Costco and Loblaws +/-11)."""
    return abs(amount) <= tol + 1e-9 if inclusive else abs(amount) < tol - 1e-9


def pattern_region(number, other="Ontario"):
    """Region from the invoice number, as the teams read it: 12 digits starting 1 = Atlantic, 2 = Western,
    3 = Quebec; 11 digits = Ontario (Oracle drops the leading 0); anything else -> `other`."""
    s = str(number).lstrip("0")
    if not s.isdigit():
        return other
    if len(s) == 12 and s[0] in PATTERN_FIRST_DIGIT:
        return PATTERN_FIRST_DIGIT[s[0]]
    if len(s) == 11:
        return "Ontario"
    return other


def digit_runs(text):
    """'026544620115QT1' -> ['026544620115', '1']."""
    return re.findall(r"\d+", str(text))


def main_number(text):
    """The invoice number inside a reference with letters or symbols around it: the longest run of digits
    ('026555121323COR' -> '026555121323', 'PS030926' -> '030926'); '' when there are no digits."""
    runs = digit_runs(text)
    return max(runs, key=len) if runs else ""


def edit_distance(a, b, limit=None):
    """Optimal string alignment distance: insertions, deletions, changes and swaps of two neighbouring digits each
    count 1 ('126123005853' vs '126123005835' = 1). Stops early (returns limit + 1) once it exceeds `limit`."""
    if a == b:
        return 0
    if limit is not None and abs(len(a) - len(b)) > limit:
        return limit + 1
    prev2, prev = None, list(range(len(b) + 1))
    for i in range(1, len(a) + 1):
        cur = [i] + [0] * len(b)
        for j in range(1, len(b) + 1):
            cost = 0 if a[i - 1] == b[j - 1] else 1
            cur[j] = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost)
            if i > 1 and j > 1 and a[i - 1] == b[j - 2] and a[i - 2] == b[j - 1]:
                cur[j] = min(cur[j], prev2[j - 2] + 1)
        if limit is not None and min(cur) > limit:
            return limit + 1
        prev2, prev = prev, cur
    return prev[-1]


def number_similarity(remit, oracle, min_prefix=11):
    """How far a remittance number is from an Oracle number (0 = same). A remittance number that is the Oracle number
    with something added at the end ('2263069057140220' = '226306905714' + '0220') counts as 1."""
    a, b = remit.lstrip("0"), oracle.lstrip("0")
    if len(a) != len(b):
        short, long_ = (a, b) if len(a) < len(b) else (b, a)
        if len(short) >= min_prefix and long_.startswith(short):
            return 1
    return edit_distance(a, b)


def common_suffix(a, b):
    """Number of equal digits at the end ('...4515' vs '...4515' = 4): the team's 'back digits' check."""
    n = 0
    while n < min(len(a), len(b)) and a[-1 - n] == b[-1 - n]:
        n += 1
    return n

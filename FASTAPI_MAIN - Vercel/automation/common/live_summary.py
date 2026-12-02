"""Formula based ("live") Summary for the cash-application outputs (all customers).

A person may still add, remove or change rows on the Upload, Receipt or WriteOffs sheet by hand (an exception, based
on the open item report). The Summary then has to follow those sheets, so:

* Receipt summary: reference lines, sum of reference amounts, write-offs and the difference to the receipt amount are
  formulas. They are the only blue cells; if the difference is not 0 they turn red.
* Status and region tables: the money columns that come from Upload / Receipt / WriteOffs are formulas
  (Applied on receipt, Upload amount, NAC amount, Write-offs, Upload lines ...). Paid / lines from the remittance do
  not change when a person edits the output, so they stay values.
* New section right after the receipt summary: "Compared with the automation calculation". The automation writes
  the Upload, Receipt and WriteOffs lines it calculated (reference, amount, category, region) a second time, as
  plain values, on the protected Automation_Calculation sheet. The section compares the sheets now with that copy.
* New section after it: live checks (each must be 0). Row 5 (under the banner) says whether they all pass.

Engines switch it on with {"name": "Summary", "blocks": ..., "live": {...}} (see excel_writer.write_workbook).
Options: wo_tolerance (write-off limit in $), wo_matches_variance (WO amount = +/- the line's variance).
"""
import re

from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

CALC_SHEET = "Automation_Calculation"
BLUE = PatternFill("solid", fgColor="DDEBF7")
RED, RED_TEXT = PatternFill("solid", fgColor="FFC7CE"), Font(bold=True, color="9C0006")
GREEN, GREEN_TEXT = PatternFill("solid", fgColor="C6EFCE"), Font(bold=True, color="006100")
YELLOW = PatternFill("solid", fgColor="FFEB9C")
COUNT = "0"
EXTRA_ROWS = 500          # rows a person may add below the automation's lines (row-by-row formulas look this far)

UP_REF, UP_AMT, UP_CAT, UP_REG, UP_GRP, UP_TYPE = ("Transaction Number", "Transaction Line Amount", "Category",
                                                  "Region", "NAC Group", "Transaction Type Name")
RC_REF, RC_AMT, RC_REG, RC_CAT = "Reference Value", "Reference Amount", "Region", "Category"
WO_AMT, WO_REG = "WO Amount", "Region"
WO_DOC = ("Oracle Trx", "Invoice")
WO_VAR = ("Net Var (L)", "Variance", "Difference")


class _Sheet:
    """Column references of one output sheet, by header name."""

    def __init__(self, name, df):
        self.name, self.cols, self.n = name, list(df.columns), len(df) + 1 + EXTRA_ROWS

    def has(self, header):
        return header in self.cols

    def first(self, headers):
        return next((h for h in headers if h in self.cols), None)

    def _letter(self, header):
        return get_column_letter(self.cols.index(header) + 1)

    def col(self, header):
        x = self._letter(header)
        return f"{self.name}!${x}:${x}"

    def rng(self, header):
        x = self._letter(header)
        return f"{self.name}!${x}$2:${x}${self.n}"


def _context(sheets, opts):
    dfs = {s["name"]: s["df"] for s in sheets if "df" in s}
    if "Upload" not in dfs or "Receipt" not in dfs:
        return None
    ctx = {"U": _Sheet("Upload", dfs["Upload"]), "R": _Sheet("Receipt", dfs["Receipt"]), "W": None,
           "dfs": dfs, "opts": opts or {}}
    if "WriteOffs" in dfs and WO_AMT in dfs["WriteOffs"].columns:
        ctx["W"] = _Sheet("WriteOffs", dfs["WriteOffs"])
    return ctx


# ===================================================================================================== definitions
def _compare_rows(ctx):
    """(measure, automation calculation formula or None, now formula, number format)."""
    U, R, W, C = ctx["U"], ctx["R"], ctx["W"], CALC_SHEET
    cn = ctx["calc_n"] if "calc_n" in ctx else 2
    money = "#,##0.00"

    def changed(sheet_ref, sheet_amt, calc_ref, calc_amt, removed=False):
        if removed:      # automation line no longer on the sheet with the same amount
            a_ref, a_amt, b_ref, b_amt = sheet_ref, sheet_amt, f"{C}!${calc_ref}$2:${calc_ref}${cn}", \
                f"{C}!${calc_amt}$2:${calc_amt}${cn}"
            return f'=SUMPRODUCT(({b_ref}<>"")*(COUNTIFS({a_ref},{b_ref},{a_amt},{b_amt})=0))'
        b_ref, b_amt = f"{C}!${calc_ref}:${calc_ref}", f"{C}!${calc_amt}:${calc_amt}"
        return f'=SUMPRODUCT(({sheet_ref}<>"")*(COUNTIFS({b_ref},{sheet_ref},{b_amt},{sheet_amt})=0))'

    rows = [
        ("Upload lines", f"=COUNTA({C}!$A:$A)-1", f"=COUNTA({U.col(UP_REF)})-1", COUNT),
        ("Upload amount (excl. NAC)", f'=SUMIFS({C}!$B:$B,{C}!$C:$C,"<>NAC")',
         f'=SUMIFS({U.col(UP_AMT)},{U.col(UP_CAT)},"<>NAC")', money),
        ("Upload NAC (all regions)", f'=SUMIFS({C}!$B:$B,{C}!$C:$C,"NAC")',
         f'=SUMIFS({U.col(UP_AMT)},{U.col(UP_CAT)},"NAC")', money),
        ("Receipt lines", f"=COUNTA({C}!$E:$E)-1", f"=COUNTA({R.col(RC_REF)})-1", COUNT),
        ("Receipt references total", f"=SUM({C}!$F:$F)", f"=SUM({R.col(RC_AMT)})", money),
    ]
    if W:
        rows += [("Write-off lines", f"=COUNT({C}!$J:$J)", f"=COUNT({W.col(WO_AMT)})", COUNT),
                 ("Write-offs total", f"=SUM({C}!$J:$J)", f"=SUM({W.col(WO_AMT)})", money)]
    rows += [
        ("Upload lines new or changed", None, changed(U.rng(UP_REF), U.rng(UP_AMT), "A", "B"), COUNT),
        ("Upload lines removed or changed", None,
         changed(U.col(UP_REF), U.col(UP_AMT), "A", "B", removed=True), COUNT),
        ("Receipt lines new or changed", None, changed(R.rng(RC_REF), R.rng(RC_AMT), "E", "F"), COUNT),
        ("Receipt lines removed or changed", None,
         changed(R.col(RC_REF), R.col(RC_AMT), "E", "F", removed=True), COUNT),
    ]
    if W:
        doc = W.first(WO_DOC)
        if doc:
            rows += [("Write-off lines new or changed", None, changed(W.rng(doc), W.rng(WO_AMT), "I", "J"), COUNT),
                     ("Write-off lines removed or changed", None,
                      changed(W.col(doc), W.col(WO_AMT), "I", "J", removed=True), COUNT)]
    return rows


def _checks(ctx, diff_cell="0"):
    """(check, formula for 'value now', what it catches). Every value must be 0."""
    U, R, W, o = ctx["U"], ctx["R"], ctx["W"], ctx["opts"]
    checks = [
        ("Receipt: references + write-offs - receipt amount", f"={diff_cell}",
         "A Receipt row added / removed / changed without the matching NAC change; a write-off typed wrong"),
        ("Upload lines in a NAC group that does not sum to 0 (count)",
         f'=SUMPRODUCT(({U.rng(UP_GRP)}<>"")*(ROUND(SUMIFS({U.col(UP_AMT)},{U.col(UP_GRP)},{U.rng(UP_GRP)}),2)<>0))',
         "An SP / OP / NF / deduction line changed, added or removed without changing that NAC line"),
        ("Receipt NAC - Upload NAC",
         f'=MAX(ROUND(SUMPRODUCT(({U.rng(UP_CAT)}="NAC")*ABS(SUMIFS({R.col(RC_AMT)},{R.col(RC_REF)},'
         f'{U.rng(UP_REF)})-{U.rng(UP_AMT)})),2),ABS(ROUND(SUMIFS({R.col(RC_AMT)},{R.col(RC_CAT)},"NAC")'
         f'-SUMIFS({U.col(UP_AMT)},{U.col(UP_CAT)},"NAC"),2)))',
         "The NAC changed on one sheet only (e.g. Upload changed, Receipt forgotten)"),
    ]
    if W:
        tol = o.get("wo_tolerance")
        if tol is not None:
            checks.append((f"Write-offs above ${tol:g} (count)",
                           f'=COUNTIFS({W.col(WO_AMT)},">{tol:g}")+COUNTIFS({W.col(WO_AMT)},"<-{tol:g}")',
                           "A write-off amount outside the write-off limit"))
        var = W.first(WO_VAR)
        if var and o.get("wo_matches_variance"):
            checks.append((f"Write-off amount different from the line's {var} (count)",
                           f'=SUMPRODUCT(({W.rng(WO_AMT)}<>"")*(ROUND(ABS({W.rng(WO_AMT)})-ABS({W.rng(var)}),2)<>0))',
                           "A write-off amount typed by hand that does not match its line"))
    checks += [
        ("Upload references longer than 20 characters (count)", f"=SUMPRODUCT(--(LEN({U.rng(UP_REF)})>20))",
         "Oracle rejects them"),
        ("Duplicate Upload references (count)",
         f'=SUMPRODUCT(({U.rng(UP_REF)}<>"")*(COUNTIF({U.rng(UP_REF)},{U.rng(UP_REF)})>1))',
         "A copied row that was not renamed"),
        ("Upload type does not match the sign (count)",
         f'=SUMPRODUCT(({U.rng(UP_AMT)}>0)*(RIGHT({U.rng(UP_TYPE)},2)="CR"))'
         f'+SUMPRODUCT(({U.rng(UP_AMT)}<0)*(RIGHT({U.rng(UP_TYPE)},2)="DR"))',
         "A debit typed as negative or a credit as positive"),
        ("Rows without Region / Category / NAC group (count)",
         f'=COUNTIFS({U.rng(UP_REF)},"<>",{U.rng(UP_REG)},"")+COUNTIFS({U.rng(UP_REF)},"<>",{U.rng(UP_CAT)},"")'
         f'+COUNTIFS({U.rng(UP_REF)},"<>",{U.rng(UP_GRP)},"")+COUNTIFS({R.rng(RC_REF)},"<>",{R.rng(RC_REG)},"")'
         f'+COUNTIFS({R.rng(RC_REF)},"<>",{R.rng(RC_CAT)},"")',
         "An added row the Summary cannot place (the region and status tables stay incomplete)"),
    ]
    return checks


# ===================================================================================================== blocks
def prepare_blocks(blocks, opts, sheets):
    """Adds the two new sections right after the receipt summary and renumbers the sections after them."""
    ctx = _context(sheets, opts)
    if ctx is None:
        return blocks
    at = next((i for i, b in enumerate(blocks) if b[0] == "section" and "Receipt summary" in b[1]), None)
    if at is None:
        return blocks
    n = int(re.match(r"(\d+)\.", blocks[at][1]).group(1))
    end = next(i for i in range(at + 1, len(blocks)) if blocks[i][0] == "kv") + 1
    new = [
        ("section", f"{n + 1}. Compared with the automation calculation"),
        ("note", f"The automation writes the Upload, Receipt and WriteOffs lines it calculated a second time, as "
                 f"plain values, on the {CALC_SHEET} sheet (protected: do not change it)."),
        ("note", "This section compares the sheets as they are now with that copy. Reference + amount must agree; a "
                 "changed amount counts once as 'new or changed' and once as 'removed or changed'."),
        ("reserve", "compare", len(_compare_rows(ctx)) + 2),
        ("section", f"{n + 2}. Live checks (recalculated on every change)"),
        ("note", "After a manual change these replace the Control_Checks sheet (which shows the automation's run). "
                 "Each value must be 0. Checks that need Oracle (document still open, open amount, name already "
                 "used) cannot be done with formulas."),
        ("reserve", "checks", len(_checks(ctx)) + 2),
    ]
    out = list(blocks[:end]) + new
    for b in blocks[end:]:
        m = re.match(r"(\d+)\.(.*)", b[1]) if b[0] == "section" else None
        out.append(("section", f"{int(m.group(1)) + 2}.{m.group(2)}") if m else b)
    return out


# ===================================================================================================== writing
def _header(ws, r, names, fill, font):
    for j, h in enumerate(names, 1):
        c = ws.cell(row=r, column=j, value=h)
        c.fill, c.font, c.alignment = fill, font, Alignment(wrap_text=True, vertical="center")


def _formula(ws, r, col, f, fmt, blue=False):
    c = ws.cell(row=r, column=col, value=f)
    c.number_format = fmt
    if col == 2:
        c.alignment = Alignment(horizontal="left")
    if blue:
        c.fill = BLUE
    return c


def _write_calc_sheet(wb, ctx, value, header_fill, header_font):
    dfs = ctx["dfs"]
    # just before Control_Checks, which stays the last sheet
    at = wb.sheetnames.index("Control_Checks") if "Control_Checks" in wb.sheetnames else None
    ws = wb.create_sheet(CALC_SHEET, at)
    heads = ["Upload reference", "Upload amount", "Upload category", "Upload region", "Receipt reference",
             "Receipt amount", "Receipt region", "Receipt category", "Write-off document", "Write-off amount",
             "Write-off region"]
    _header(ws, 1, heads, header_fill, header_font)
    parts = [(dfs["Upload"], [UP_REF, UP_AMT, UP_CAT, UP_REG], 1), (dfs["Receipt"], [RC_REF, RC_AMT, RC_REG, RC_CAT], 5)]
    if ctx["W"]:
        doc = ctx["W"].first(WO_DOC)
        parts.append((dfs["WriteOffs"], [doc, WO_AMT, WO_REG], 9))
    n = 1
    for df, cols, start in parts:
        cols = [c if c in df.columns else None for c in cols]
        for i, rec in enumerate(df[[c for c in cols if c]].itertuples(index=False), 2):
            vals = iter(rec)
            for j, c in enumerate(cols):
                v = value(next(vals)) if c else None
                cell = ws.cell(row=i, column=start + j, value=v)
                if isinstance(v, str) and v.startswith("="):
                    cell.data_type = "s"
                elif isinstance(v, float):
                    cell.number_format = "#,##0.00"
            n = max(n, i)
    for j in range(1, len(heads) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 20
    ws.protection.sheet = True          # a person edits Upload / Receipt / WriteOffs, never this copy
    ctx["calc_n"] = n + EXTRA_ROWS


def _live_kv(ws, ctx, top, bottom, money):
    """Receipt summary rows -> formulas (blue); all of them turn red when the difference is not 0."""
    U, R, W = ctx["U"], ctx["R"], ctx["W"]
    rows = {}
    for r in range(top, bottom):
        label = str(ws.cell(row=r, column=1).value or "")
        for key, start in (("amount", "Receipt amount"), ("lines", "Reference lines"),
                           ("sum", "Sum of reference amounts"), ("wo", "Write-offs to create"),
                           ("diff", "Difference to receipt amount")):
            if label.startswith(start) and key not in rows:
                rows[key] = r
    if "amount" not in rows or "diff" not in rows:
        return None
    wo_sum = f"SUM({W.col(WO_AMT)})" if W else "0"
    if "lines" in rows:
        _formula(ws, rows["lines"], 2, f"=COUNTA({R.col(RC_REF)})-1", COUNT, blue=True)
    if "sum" in rows:
        _formula(ws, rows["sum"], 2, f"=ROUND(SUM({R.col(RC_AMT)}),2)", money, blue=True)
    if "wo" in rows:
        _formula(ws, rows["wo"], 2, f"=ROUND({wo_sum},2)", money, blue=True)
    ref_sum = f"$B${rows['sum']}" if "sum" in rows else f"SUM({R.col(RC_AMT)})"
    wo = f"$B${rows['wo']}" if "wo" in rows else wo_sum
    diff = rows["diff"]
    _formula(ws, diff, 2, f"=ROUND({ref_sum}+{wo}-$B${rows['amount']},2)", money, blue=True)
    live_rows = [rows[k] for k in ("lines", "sum", "wo", "diff") if k in rows]
    sqref = " ".join(f"A{r}:B{r}" for r in live_rows)
    ws.conditional_formatting.add(sqref, FormulaRule(formula=[f"ROUND($B${diff},2)<>0"], fill=RED, font=RED_TEXT))
    return f"$B${diff}"


def _live_tables(ws, ctx, money):
    """Status / region tables: the columns that come from Upload / Receipt / WriteOffs become formulas."""
    U, R, W = ctx["U"], ctx["R"], ctx["W"]
    status_cols = {
        "Applied on receipt": lambda k: f"=SUMIFS({R.col(RC_AMT)},{R.col(RC_CAT)},{k})",
        "On receipt": lambda k: f"=SUMIFS({R.col(RC_AMT)},{R.col(RC_CAT)},{k})",
        "Upload amount": lambda k: f"=SUMIFS({U.col(UP_AMT)},{U.col(UP_CAT)},{k})",
    }
    region_cols = {
        "Applied on receipt": lambda k: f'=SUMIFS({R.col(RC_AMT)},{R.col(RC_REG)},{k},{R.col(RC_CAT)},"<>NAC")',
        "NAC amount": lambda k: f'=SUMIFS({R.col(RC_AMT)},{R.col(RC_REG)},{k},{R.col(RC_CAT)},"NAC")',
        "Upload lines": lambda k: f'=COUNTIFS({U.col(UP_REG)},{k},{U.col(UP_CAT)},"<>NAC")',
        "Upload (excl. NAC)": lambda k: f'=SUMIFS({U.col(UP_AMT)},{U.col(UP_REG)},{k},{U.col(UP_CAT)},"<>NAC")',
        "Upload (new transactions)":
            lambda k: f'=SUMIFS({U.col(UP_AMT)},{U.col(UP_REG)},{k},{U.col(UP_CAT)},"<>NAC")',
    }
    if W:
        region_cols["Write-offs"] = lambda k: f"=SUMIFS({W.col(WO_AMT)},{W.col(WO_REG)},{k})"
    r, last = 1, ws.max_row
    while r <= last:
        key = ws.cell(row=r, column=1).value
        fill = ws.cell(row=r, column=1).fill
        is_header = key in ("Status", "Region") and fill is not None and str(fill.fgColor.rgb).endswith("D9E1F2")
        if not is_header:
            r += 1
            continue
        table = status_cols if key == "Status" else region_cols
        cols = {}
        c = 1
        while ws.cell(row=r, column=c).value is not None:
            name = ws.cell(row=r, column=c).value
            if name in table:
                cols[c] = table[name]
            c += 1
        first = r + 1
        r = first
        while r <= last and ws.cell(row=r, column=1).value not in (None, "Total"):
            for c, make in cols.items():
                fmt = COUNT if ws.cell(row=first - 1, column=c).value == "Upload lines" else money
                _formula(ws, r, c, make(f"$A{r}"), fmt)
            r += 1
        if r <= last and ws.cell(row=r, column=1).value == "Total" and r > first:
            for c in cols:
                x = get_column_letter(c)
                fmt = COUNT if ws.cell(row=first - 1, column=c).value == "Upload lines" else money
                _formula(ws, r, c, f"=SUM({x}{first}:{x}{r - 1})", fmt)
        r += 1


def apply(wb, ws, anchors, opts, sheets, value, header_fill, header_font, sub_fill, sub_font, money):
    """Called by excel_writer.write_workbook after every sheet is written."""
    ctx = _context(sheets, opts)
    if ctx is None or "compare" not in anchors:
        return
    _write_calc_sheet(wb, ctx, value, header_fill, header_font)

    # receipt summary (only blue cells of the Summary)
    top = next(r for r in range(1, anchors["compare"]) if "Receipt summary" in str(ws.cell(row=r, column=1).value))
    diff_cell = _live_kv(ws, ctx, top, anchors["compare"], money) or "0"
    _live_tables(ws, ctx, money)

    # compared with the automation calculation
    r0 = anchors["compare"]
    _header(ws, r0, ["Measure", "Automation calculation", "Now (after manual changes)", "Difference"], sub_fill,
            sub_font)
    rows = _compare_rows(ctx)
    for k, (name, calc, now, fmt) in enumerate(rows, 1):
        r = r0 + k
        ws.cell(row=r, column=1, value=name)
        if calc:
            _formula(ws, r, 2, calc, fmt)
            _formula(ws, r, 4, f"=ROUND(C{r}-B{r},2)", fmt)
        else:
            ws.cell(row=r, column=2, value="-").alignment = Alignment(horizontal="left")
            ws.cell(row=r, column=4, value="-")
        _formula(ws, r, 3, now, fmt)
    n_totals = sum(1 for x in rows if x[1])
    ws.conditional_formatting.add(f"D{r0 + 1}:D{r0 + n_totals}",
                                  CellIsRule(operator="notEqual", formula=["0"], fill=YELLOW))
    ws.conditional_formatting.add(f"C{r0 + n_totals + 1}:C{r0 + len(rows)}",
                                  CellIsRule(operator="greaterThan", formula=["0"], fill=YELLOW))

    # live checks
    r0 = anchors["checks"]
    checks = _checks(ctx, diff_cell)
    _header(ws, r0, ["#", "Check", "Value now", "Must be", "Result", "What it catches"], sub_fill, sub_font)
    for k, (name, f, why) in enumerate(checks, 1):
        r = r0 + k
        ws.cell(row=r, column=1, value=k).alignment = Alignment(horizontal="left")
        ws.cell(row=r, column=2, value=name)
        _formula(ws, r, 3, f, "#,##0.00")
        ws.cell(row=r, column=4, value=0)
        _formula(ws, r, 5, f'=IF(ROUND(C{r},2)=0,"PASS","FAIL")', "@")
        ws.cell(row=r, column=6, value=why)
    rng = f"E{r0 + 1}:E{r0 + len(checks)}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"PASS"'], fill=GREEN, font=GREEN_TEXT))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"FAIL"'], fill=RED, font=RED_TEXT))

    # status line under the banner (the row the writer leaves empty)
    section = next(str(ws.cell(row=r, column=1).value).split(".")[0] for r in range(r0 - 1, 0, -1)
                   if re.match(r"\d+\. Live checks", str(ws.cell(row=r, column=1).value or "")))
    fails = f'COUNTIF($E${r0 + 1}:$E${r0 + len(checks)},"FAIL")'
    banner = next((m.min_row for m in ws.merged_cells.ranges if m.min_row <= 6), None)
    line = (banner + 1) if banner else 5
    if ws.cell(row=line, column=1).value is None:
        c = ws.cell(row=line, column=1, value=(
            f'=IF({fails}=0,"Live checks: all {len(checks)} PASS (they follow manual changes to Upload, Receipt '
            f'and WriteOffs)","NOT READY after manual changes: "&{fails}&" of {len(checks)} live checks FAIL - '
            f'see section {section}")'))
        c.font = Font(bold=True)
        ws.conditional_formatting.add(f"A{line}", FormulaRule(formula=[f"{fails}>0"], fill=RED, font=RED_TEXT))
        ws.conditional_formatting.add(f"A{line}", FormulaRule(formula=[f"{fails}=0"], fill=GREEN, font=GREEN_TEXT))

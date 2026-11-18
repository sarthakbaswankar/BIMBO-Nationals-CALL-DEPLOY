"""Detailed Summary sheet for a Walmart run (sectioned layout, see excel_writer._write_blocks).

Line-level details live in their own sheets (Formatted, regional sheets, Deductions, Upload, Receipt);
the control checks have their own Control_Checks sheet.
"""
import pandas as pd

from metro.summary import banner

ORDER = ["Matched", "WO", "Review", "NF", "DUP", "Deduction", "Trade"]


def build_walmart_summary(ctx):
    rem, lines, upload, receipt = ctx["rem"], ctx["lines"], ctx["upload"], ctx["receipt"]
    c, review, meta, hdr = ctx["controls"], ctx["review"], ctx["meta"], ctx["header"]
    tol = ctx["tol"]
    meaning = {
        "Matched": "Invoice open in Oracle, paid = open: applied on the receipt",
        "WO": f"Paid differs from open by up to +/-{tol:g}: applied, difference written off",
        "Review": "Paid differs from open: applied at the paid amount, check in Oracle",
        "NF": "Invoice not open in Oracle: uploaded as NF- at x -1 (provisional; DUP- if it was paid before)",
        "DUP": "Invoice already paid / closed in Oracle (closed-invoice API): duplicate payment, uploaded as DUP- "
               "at x -1",
        "Deduction": "Deduction code line: added into one line per region and code (<R>-NAC<check>-<code>)",
        "Trade": "Trade-store deduction (store 9000): set up individually",
    }
    raw = rem.lines
    pays = [ln for ln in lines if ln["kind"] == "Payment"]
    deds = [ln for ln in lines if ln["kind"] == "Deduction"]
    combined = [ln for ln in pays if len(ln["parts"]) > 1]
    n = len(lines)

    rows = []
    for s in ORDER:
        g = [ln for ln in lines if ln["status"] == s]
        if g:
            rows.append({"Status": s, "Meaning": meaning[s], "Lines": len(g), "% of lines": len(g) / n,
                         "Paid (remittance)": round(sum(ln["paid"] for ln in g), 2),
                         "Applied on receipt": round(sum(ln["receipt"] or 0 for ln in g), 2),
                         "Upload amount": round(sum(ln["upload"] or 0 for ln in g), 2)})
    status_df = pd.DataFrame(rows)
    regions = ctx["region_df"][["Region", "Account #", "Payment (cash for the region)", "Invoices paid", "Deductions",
                                "Applied on receipt", "NAC reference", "NAC amount", "Write-offs"]]
    groups = ctx["groups_df"]
    bad12 = [r for r in receipt["Reference Value"] if r.isdigit() and len(r) != 12]

    def count_notes(word):
        return sum(1 for ln in lines if any(word in x for x in ln["notes"]))

    actions = []
    if not c.all_pass:
        actions.append(("Fix the failed control checks before anything else", len(c.failed()), "Control_Checks"))
    for word, text in [("Provisional NF", "Check NF invoices in Oracle (not found = NF-, paid before = DUP-)"),
                       ("Paid ", "Check invoices where Walmart paid a different amount"),
                       ("Trade deduction", "Set up the trade (store 9000) deductions individually and in Blue Planner"),
                       ("number pattern", "Check region where the number pattern and Oracle disagree")]:
        k = count_notes(word)
        if k:
            actions.append((text, k, "Review"))
    n_wo = sum(1 for ln in lines if ln["status"] == "WO")
    if n_wo:
        actions.append(("After posting the receipt, create write-offs in Oracle (Bad Debt)", n_wo, "WriteOffs"))
    actions += [
        ("Copy the Upload template columns into the AutoInvoice template (as text) and import; debits on Net 7",
         len(upload), "Upload"),
        ("Create the receipt batch (one receipt, check total, Ontario account), post it and Apply Receipts "
         "using AutoMatch; check Unapplied = 0", len(receipt), "Receipt"),
        ("Drop the workbook in the Walmart SharePoint folder", 0, "-"),
    ]
    act = pd.DataFrame([{"#": i, "Action": a, "Lines": k, "Where": w} for i, (a, k, w) in enumerate(actions, 1)])

    text, level = banner(c, len(review))
    return [
        ("title", f"Walmart Cash Application Summary: check {ctx['check']}"),
        ("subtitle", f"Remittance {rem.path.name}  |  work date {ctx['work_date']:%Y-%m-%d}  |  "
                     f"run {meta['run_at']:%Y-%m-%d %H:%M}"),
        ("banner", text, level),
        ("section", "1. Run information"),
        ("note", "Which payment was processed, with which files and settings."),
        ("kv", [("Customer", "Walmart Canada (all regions, one check)"), ("Check #", ctx["check"]),
                ("Remittance file", rem.path.name), ("Work / transaction date", ctx["work_date"]),
                ("Open Item Report(s)", f"{meta['oi_file']} ({meta['oi_rows']:,} rows; "
                                        f"{meta['group_rows']:,} on Walmart bill-tos)"),
                ("Rules / parameters", meta["rules"]), ("Run at", meta["run_at"].strftime("%Y-%m-%d %H:%M"))]),
        ("section", "2. Remittance reconciliation"),
        ("note", "Proves the remittance was read completely and that combining duplicate invoice lines did not change "
                 "the total. The total of all lines is the check amount."),
        ("kv", [("Remittance lines read", len(raw)),
                ("Invoice payment lines (code 0)", f"{sum(len(ln['parts']) for ln in pays)} lines, "
                                                   f"{sum(ln['paid'] for ln in pays):,.2f}"),
                ("Deduction lines (other codes)", f"{len(deds)} lines, {sum(ln['paid'] for ln in deds):,.2f}"),
                ("Invoices paid on more than one line (added together)",
                 f"{len(combined)} invoices from {sum(len(x['parts']) for x in combined)} lines"),
                ("Lines after combining", n), ("Check total (sum of all lines)", rem.total),
                ("Unreadable lines", len(rem.exceptions))]),
        ("section", "3. How every line was classified"),
        ("note", "Each line gets one status. Matched lines go on the receipt; deductions and NF are created in Oracle "
                 "through the upload; the regional NAC line goes on the receipt and balances the upload."),
        ("note", "Line details: the Formatted sheet and the Atlantic / Western / Ontario / Quebec sheets."),
        ("table", status_df, {"status_col": "Status", "total": ["Lines", "% of lines", "Paid (remittance)",
                                                                "Applied on receipt", "Upload amount"]}),
        ("section", "4. Regions (Walmart transfer)"),
        ("note", "Payment = cash for the region = invoices paid + deductions. Applied on receipt + NAC amount + "
                 "write-offs = payment. The regions add up to the check total."),
        ("table", regions, {"total": ["Payment (cash for the region)", "Invoices paid", "Deductions",
                                      "Applied on receipt", "NAC amount", "Write-offs"]}),
        ("section", "5. Deductions by region and code"),
        ("note", "One upload line per region and deduction code (the team's subtotals). Upload amount = -(sum paid). "
                 "Codes: 11 pricing, 21 shortage, 25 POD; others as received from Walmart."),
        ("table", groups, {"total": ["Lines", "Paid (remittance)", "Upload Amount"]}),
        ("section", "6. Receipt summary"),
        ("note", "The cash receipt to create in Oracle. Reference lines: Receipt sheet. The sum of reference amounts "
                 "plus write-offs must equal the check total."),
        ("kv", [("Receipt number", hdr["number"]), ("Receipt amount", hdr["amount"]), ("Receipt date", hdr["date"]),
                ("Receipt method", hdr["method"]), ("Customer account (Ontario)", hdr["account"]),
                ("Batch name", hdr["batch"]), ("Reference lines", len(receipt)),
                ("Sum of reference amounts", round(receipt["Reference Amount"].sum(), 2)),
                ("Write-offs to create after posting", ctx["wo_total"]),
                ("Difference to receipt amount",
                 round(receipt["Reference Amount"].sum() + ctx["wo_total"] - hdr["amount"], 2)),
                ("Invoice numbers not 12 digits", ", ".join(bad12) or "none")]),
        ("section", "7. Action items"),
        ("note", "What a person has to do for this check, in order. 'Where' is the sheet with the details."),
        ("table", act, {"wrap": True}),
    ]

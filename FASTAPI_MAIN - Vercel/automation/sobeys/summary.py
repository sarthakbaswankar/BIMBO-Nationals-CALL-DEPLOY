"""Detailed Summary sheet for a Sobeys run (sectioned layout, see excel_writer._write_blocks).

Line-level details live in their own sheets (Formatted, regional sheets, Volume_Rebates, Deductions_NF_SP, Upload,
Receipt); the control checks have their own Control_Checks sheet.
"""
import pandas as pd

from metro.summary import banner

ORDER = ["Matched", "Rebate", "SP", "NF", "Deduction", "Zero"]


def build_sobeys_summary(ctx):
    rem, lines, upload, receipt = ctx["rem"], ctx["lines"], ctx["upload"], ctx["receipt"]
    c, review, meta, hdr = ctx["controls"], ctx["review"], ctx["meta"], ctx["header"]
    meaning = {
        "Matched": "Invoice open in Oracle, paid = open: applied on the receipt",
        "Rebate": "Invoice open in Oracle, paid differs (volume rebate taken inside the invoice): closed in full on "
                  "the receipt; the difference goes into the bill-to's volume rebate (VIR) line",
        "SP": "Distribution (warehouse) invoice paid short: closed in full; SP-<number> created for the difference",
        "NF": "Invoice number not open in Oracle: uploaded as NF-<number> on the region's main bill-to at x -1",
        "Deduction": "Not an invoice number (PRONT..., CREC..., 4000...): uploaded under its own number at x -1",
        "Zero": "Lines of this number add up to 0: nothing to apply or upload",
    }
    raw = rem.lines
    combined = [ln for ln in lines if len(ln["parts"]) > 1]
    n = len(lines)
    rows = []
    for s in ORDER:
        g = [ln for ln in lines if ln["status"] == s]
        if g:
            rows.append({"Status": s, "Meaning": meaning[s], "Invoices": len(g), "% of invoices": len(g) / n,
                         "Paid (remittance)": round(sum(ln["paid"] for ln in g), 2),
                         "Applied on receipt": round(sum(ln["receipt"] or 0 for ln in g), 2),
                         "Difference": round(sum(ln["var"] or 0 for ln in g), 2),
                         "Upload amount": round(sum(ln["upload"] or 0 for ln in g), 2)})
    status_df = pd.DataFrame(rows)
    nac_txt = ", ".join(f"{r} {ref} = {amt:,.2f}" for r, (ref, amt) in ctx["nac"].items())

    def count_notes(word):
        return sum(1 for ln in lines if any(word in x for x in ln["notes"]))

    actions = []
    if not c.all_pass:
        actions.append(("Fix the failed control checks before anything else", len(c.failed()), "Control_Checks"))
    for word, text, where in [
            ("without a region letter", "Check the region of deductions that came without a region letter", "Review"),
            ("more than open", "Invoices paid more than open: confirm the excess may reduce the volume rebate",
             "Review"),
            ("check it is a volume rebate", "Large differences on an invoice: check they are volume rebates", "Review"),
            ("Region letter says", "Check invoices whose region letter and Oracle bill-to disagree", "Review"),
            ("read as Oracle", "Check the invoice numbers matched on their last digits", "Review"),
            ("already used", "References already in Oracle got a suffix: check them", "Review"),
            ("longer than", "Shorten upload references over the length limit", "Review")]:
        k = count_notes(word)
        if k:
            actions.append((text, k, where))
    actions += [
        ("Copy the Upload template columns into the AutoInvoice template (as text) and import; check every "
         "transaction posted", len(upload), "Upload"),
        ("Create the receipt (NAC + EFT number, total, Quebec account), post it and apply the reference lines; "
         "check Unapplied = 0", len(receipt), "Receipt"),
    ]
    act = pd.DataFrame([{"#": i, "Action": a, "Lines": k, "Where": w} for i, (a, k, w) in enumerate(actions, 1)])

    text, level = banner(c, len(review))
    return [
        ("title", f"Sobeys Cash Application Summary: EFT {ctx['eft']}"),
        ("subtitle", f"Remittance {rem.path.name}  |  work date {ctx['work_date']:%Y-%m-%d}  |  "
                     f"run {meta['run_at']:%Y-%m-%d %H:%M}"),
        ("banner", text, level),
        ("section", "1. Run information"),
        ("note", "Which payment was processed, with which files and settings."),
        ("kv", [("Customer", "Sobeys (all regions, one EFT)"), ("EFT #", ctx["eft"]),
                ("Remittance file", rem.path.name), ("EFT date", rem.eft_date),
                ("Work / transaction date", ctx["work_date"]),
                ("Open Item Report", f"{meta['oi_file']} ({meta['oi_rows']:,} rows)"),
                ("Rules / parameters", meta["rules"]), ("Run at", meta["run_at"].strftime("%Y-%m-%d %H:%M"))]),
        ("section", "2. Remittance reconciliation"),
        ("note", "Proves the remittance was read completely and that adding up the volume rebate lines of each "
                 "invoice (the team's pivot table) did not change the total."),
        ("kv", [("Remittance lines read", len(raw)), ("Summary total (REMITTANCE SUMMARY)", rem.total),
                ("Sum of the lines (Net)", round(raw["Net"].sum(), 2)),
                ("Invoices on more than one line (added up)",
                 f"{len(combined)} invoices from {sum(len(x['parts']) for x in combined)} lines"),
                ("Invoices / references after adding up", n), ("Unreadable lines", len(rem.exceptions))]),
        ("section", "3. How every invoice was classified"),
        ("note", "Each invoice gets one status. Open invoices are closed in full on the receipt; the differences "
                 "become one volume rebate line per bill-to. SP, NF and deductions are created through the upload; "
                 "one NAC line per region balances the upload."),
        ("note", "Line details: the Formatted sheet and the Atlantic / Western / Ontario / Quebec sheets."),
        ("table", status_df, {"status_col": "Status", "total": ["Invoices", "% of invoices", "Paid (remittance)",
                                                                "Applied on receipt", "Difference", "Upload amount"]}),
        ("section", "4. Volume rebates (one line per bill-to)"),
        ("note", "The difference between what Sobeys paid and the open amount, added up per bill-to (the team's "
                 "<letter><EFT>-VIR lines). Differences on other Sobeys bill-tos go to the region's main bill-to."),
        ("table", ctx["vir_df"], {"total": ["Invoices", "Paid (remittance)", "Open in Oracle", "Difference",
                                            "Upload amount"]}),
        ("section", "5. Regions"),
        ("note", "Paid = what Sobeys paid on the region's lines. The NAC line of each region balances that region's "
                 "new transactions (the team's TS sheet)."),
        ("table", ctx["region_df"], {"total": ["Invoices / lines", "Paid (remittance)", "Applied on receipt",
                                               "Volume rebates", "Short pays", "Not found", "Deductions",
                                               "NAC amount"]}),
        ("section", "6. Receipt summary"),
        ("note", "The cash receipt to create in Oracle. Reference lines: Receipt sheet. The sum of reference amounts "
                 "must equal the EFT total."),
        ("kv", [("Receipt number", hdr["number"]), ("Receipt amount", hdr["amount"]), ("Receipt date", hdr["date"]),
                ("Receipt method", hdr["method"]), ("Customer account (Quebec)", hdr["account"]),
                ("Batch name", hdr["batch"]), ("Reference lines", len(receipt)), ("NAC lines", nac_txt),
                ("Sum of reference amounts", round(receipt["Reference Amount"].sum(), 2)),
                ("Difference to receipt amount", round(receipt["Reference Amount"].sum() - hdr["amount"], 2))]),
        ("section", "7. Action items"),
        ("note", "What a person has to do for this EFT, in order. 'Where' is the sheet with the details."),
        ("table", act, {"wrap": True}),
    ]

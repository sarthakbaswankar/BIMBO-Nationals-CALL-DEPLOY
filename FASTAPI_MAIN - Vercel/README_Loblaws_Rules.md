# Loblaws rules (L-01 … L-18)

Source: the team walkthrough of 08-Sep-2026 (`FOR AUTOMATION HELP\Loblaws`: transcript, review notes, the video
workbook) and the 13 completed team workbooks in `SAMPLE FILES\LOBLAWS\Team Workbooks` (Feb, Mar and Sep 2026).
Every rule below was checked against those 13 workbooks; the counts are from them.

Inputs: the Loblaws remittance (`.xlsx`, the team's `$` sheet) and one Oracle open item report with the four Loblaws
accounts (the team's `VIEW` sheet). Output: the same workbook layout as Costco and Walmart.

| Region   | Bill-to  | Letter |
|----------|----------|--------|
| Atlantic | 60455049 | A (also deductions, the NAC line and the receipt account) |
| Western  | 60463886 | W |
| Ontario  | 60477290 | O |
| Quebec   | 60503134 | Q |

## Rules

| ID | Rule | Team evidence (13 workbooks) |
|----|------|------------------------------|
| L-01 | Read every `REMITTANCE` line (Store Number, Invoice Date, Invoice, Net, Gross, Discount, PO); the lines must add up to the `REMITTANCE SUMMARY` total. Columns are found by name. | 13 / 13 totals tie; discount is 0 on every line |
| L-02 | **Exact number**: the invoice equals an Oracle number (leading zeros ignored, as the team's VLOOKUP on numbers). Also L001 lines. | 3 L001 lines were matched this way |
| L-03 | One invoice paid on several lines is added together and applied once. | "find duplicates, H + H, delete one row" |
| L-04 | **L001 deductions** (Store Number `L001`): uploaded on **Atlantic** under the number as received, amount x -1. | 1,285 of 1,286 |
| L-05 | **Letters removed** (PS, COR, CR, QT1, RV1, REV, …): the longest run of digits is looked up again. | video 17:11-17:48 |
| L-05b | **Earlier memo**: an open `NF-` / `SP-` / `DUP-` / `INASCR-` / `OP-` / `COR-` document for the same number (from an earlier payment) **with exactly the paid amount** is applied. Only for full numbers (10+ digits): for short numbers (1830, 1028143, 60503134) and open `<store>-<invoice>-<MMDD>` memos the team creates a new memo instead. | about 240 lines, all but 2 at the same amount; 8 of 8 store-name memos not applied |
| L-06 | **Last 10 digits** equal to exactly one open item (the team's `=RIGHT(B,10)` column). | 52 lines |
| L-07 | **Same amount + similar number**: exactly the paid amount, number off by at most 2 digits (changed, swapped, missing, extra, or a suffix added). Several equal candidates -> left as not found. | 449 of the 461 numbers the team corrected |
| L-08 | Region = the Oracle bill-to of the matched document. | sorted by column P |
| L-09 | Difference (paid - open) within **+/-11** (11.00 included) -> write-off; applied at the open amount. | 11.00 written off twice |
| L-10 | Paid and open positive, paid more by over 11 -> **OP-\<Oracle invoice\>**, upload -difference. | 303 |
| L-11 | Paid and open negative, credit taken bigger by over 11 -> **SP-\<Oracle credit\>**, upload -difference. | 45 |
| L-12 | Signs differ: credit paid against an open invoice -> **INASCR-\<invoice\>**; amount paid against an open credit -> **INASDR-\<credit\>**; upload -difference. | 45 + 15 (1 exception) |
| L-13 | Same sign, difference the other way (short paid invoice, smaller credit taken) -> **left alone**: applied at the paid amount, the rest stays open, nothing uploaded. | 487 + 56 + 66 paid 0 |
| L-14 | **Not found** -> `NF-` + the **last 10 digits** (video file), on the region of the number: 12 digits starting 1 / 2 / 3 = Atlantic / Western / Quebec, 11 digits = Ontario, anything else = Atlantic. Amount x -1. | region 1,000 of 1,002; older files used the whole number (parameter `NF_REF_DIGITS`) |
| L-15 | **Short or text invoice** (9 digits or fewer, or no digits) -> `<store>-<invoice>-<MMDD of the invoice date>`. | about 225 lines |
| L-16 | References are unique: already in Oracle -> `-MMDD` (today); repeated in this payment -> `-1`, `-2`; when `-MMDD` would make the name longer than 20 characters, `-1` instead (team: `3437-1028143-0612-1`). At most 20 characters (Oracle limit; the team aims for fewer than 20 but uploads 20). | video 43:05-44:21 |
| L-17 | **Upload**: every new transaction on its region's account + **one** balancing line `NAC<EFT>-A` on Atlantic; the upload sums to 0. | 13 / 13 have a single NAC line on Atlantic |
| L-18 | **Receipt**: one receipt (EFT number, total, Atlantic account). Documents at their open amount (L-13 at the paid amount) + the NAC line; references + write-offs = EFT total. | rebuilt exactly in 13 / 13 files |

## Common rules (shared code) and Loblaws-only rules

**Shared with the other customers** (same code, `automation/common`):

| What | Where | Also used by |
|------|-------|--------------|
| Open item report loading and lookups | `common/open_items.py` | Metro, Costco, Walmart |
| Invoice number clean-up, 12-digit receipt numbers | `common/keys.py` | all |
| Unique references, `-MMDD` / `-1` suffix (L-16) | `common/references.py` (style `mmdd`) | Costco P-08 |
| Upload (AutoInvoice) and receipt layouts | `common/upload.py` | all |
| Control checks, output workbook, run folders, file name with seconds | `common/controls.py`, `excel_writer.py`, `run_folder.py`, `timing.py` | all |
| Write-off tolerance test (L-09) | `common/rules.py` `within_tolerance` | same idea as Metro +/-10, Costco +/-11 |
| Region from the number (L-14) | `common/rules.py` `pattern_region` | same pattern as Walmart W-07 and Costco C-07 |
| Number similarity (L-07) | `common/rules.py` `number_similarity` | new; ready for the Costco remittance-typo idea |
| NF- / OP- / SP- naming, x -1 for not-found lines | parameters | Metro, Costco, Walmart |

**Only Loblaws** (`automation/loblaws`): L001 deductions on Atlantic (L-04), letters removed (L-05), earlier memos
(L-05b), last 10 digits (L-06), amount + similar number (L-07), the sign rules with INASCR / INASDR and "left alone"
(L-10 to L-13), NF with the last 10 digits and the store-invoice-MMDD name (L-14, L-15), one NAC line on Atlantic
(L-17) and the receipt with partial lines at the paid amount (L-18).

## To confirm with the business

1. NF reference: last 10 digits (video, Sep) or the whole number (Feb / Mar files)? Parameter `NF_REF_DIGITS`.
2. Receipt method, batch name and the receipt account (Atlantic assumed, as the NAC line is on Atlantic).
3. Payment terms on the upload lines.
4. L-07: is a typo fix by amount acceptable without a person checking each one (they are listed on Number_Fixes)?

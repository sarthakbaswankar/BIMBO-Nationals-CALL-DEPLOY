# Sobeys rules (S-01 … S-12)

Built on 26-Nov-2026 from `FOR AUTOMATION HELP\Sobeys` (meeting of 03-Sep-2026 with Umer and Linda, the transcript,
the video review notes, the walkthrough workbook `SEPT 03 EFT2000177335.xlsx` and its raw 820 CSV) and checked
against 19 completed team workbooks (18 from February 2026 + the walkthrough day) in `SAMPLE FILES\SOBEYS`.

The output keeps our own layout (Summary, Formatted, Upload, Receipt, regional sheets, Control_Checks), not the
team's split into QUE / ATL / ON / W sheets and their -COM lookup sheets.

## Accounts

| Region   | Main bill-to | NAC line (S-09)   | Other bill-tos with their own volume rebate line (S-05)                       |
|----------|--------------|-------------------|--------------------------------------------------------------------------------|
| Atlantic | 60453589 (589) | `NAC<EFT> A`    | 60454643 (Quebec / Atlantic border, `VIR<EFT>`), 60454787 (Lawton's, `VIR<EFT>-A`) |
| Western  | 60459289 (289) | `NAC<EFT>-VL`   | 60463694 Safeway (`S<EFT>-VIR`), 60463661 Safeway (`P<EFT>-VIR`), 60463825 Thrifty's (`T<EFT>-VIR`) |
| Ontario  | 60477322 (322) | `NAC<EFT>SO-O`  | 60477181 (`VIR-O<EFT>`)                                                        |
| Quebec   | 60503137 (137) | `NAC-<EFT>-Q`   | –                                                                              |

Main bill-to volume rebate lines: `A<EFT>-VIR`, `W<EFT>-VIR`, `O<EFT>-VIR`, and for Quebec `NAC<EFT>-Q`.

## Rules

| ID | Rule | Team evidence |
|----|------|---------------|
| S-01 | Read every `REMITTANCE` line (Store Number = province, Invoice Date, Invoice, Gross, Discount, Net, region letter in the unnamed column after Net); the lines must add up to the `REMITTANCE SUMMARY` total. Reads the raw `.csv` or the team's `data` sheet. | 19 / 19 totals tie; discount is 0 on every line |
| S-02 | **Volume rebate lines added up**: Sobeys takes its volume rebate inside the invoice, so one invoice comes on 2-3 lines (amount, rebate lines). All lines of the same number are added up (the team's pivot table). Region = the region letter (Q / O / A / W); without a letter, the number pattern (12 digits 1 / 2 / 3 = Atlantic / West / Quebec, 11 digits = Ontario). | video 6:11-10:00; FEB 02: 14,885 lines -> 5,511 numbers |
| S-03 | **Invoices are looked up** in the open item report (numbers of 11-12 digits, longer ones on their last 12 digits, distribution invoices of 5 digits). Lawton's (60454787) also on the last 8 digits. | team VLOOKUPs; =RIGHT(A,12) West, =RIGHT(A,8) Lawton |
| S-04 | **Deductions** (anything that is not an invoice number: PRONT..., PRWBU..., PRATL..., CREC..., 4000..., 46884890, ...REV, ...C) are never applied to an open item, even when Oracle already has the number: uploaded under their own number, x -1, on the main bill-to of their region (no region letter: Ontario). | video 52:07 "you still have to upload it as a different one"; FEB 02 CREC1 / CREC2 |
| S-04b | **Region of a line without a region letter**, as the team places it: reference starts `PRATL` / `PRONT` / `PRWBU` / `PRQUE` -> Atlantic / Ontario / West / Quebec; starts `50` (warehouse penalty) -> West; contains an invoice number (`126171403069DUP`, `126351203831REV`) -> that number's region; else the province (NB / NS / NL / PE -> Atlantic, QC -> Atlantic, ON -> Ontario, AB / BC / MB / SK / NT -> West); else Ontario. | 30 deductions in 12 files that the first run had put on Ontario; all now placed as the team |
| S-05 | **Volume rebate**: an open invoice is closed in full (receipt at the open amount); the difference paid - open is added up per bill-to into one `<letter><EFT>-VIR` line (x -1). Differences on Sobeys bill-tos without their own line (9201256, 60477383, 60566260 ...) go to the main bill-to of the line's region. | 19 workbooks: same 10 names, amounts to the cent |
| S-06 | **Distribution (warehouse) invoices**, 5 digits starting 5 or 6: closed in full; the difference becomes `SP-<number>` on the invoice's own bill-to (never partially applied). | video 40:47-41:21 (Linda); SP-55549, SP-55620 |
| S-06b | A distribution invoice on bill-to 60574428 is booked on West main 60459289 (parameter ACCOUNT_MAP). | SP-55560, SP-55816, SP-55956 |
| S-07 | **Invoice number not open** -> `NF-<number>` (without leading zeros) on the main bill-to of the region, x -1. Border invoices (number starting 1, letter Q) go to Atlantic. | NF-25939031120; FEB 09 NF-133312546747 |
| S-07b | **Many not-found invoices in one region** (at least 50) -> one line `DUP-<main bill-to>-<yymmdd>` for their total instead of one NF- line each. | FEB 06 / 10 / 16 / 18 / 19: 154-331 Atlantic lines, totals to the cent; FEB 09 / 17 (14-16 lines) one by one |
| S-08 | Main bill-to per region (table above): deductions, NF lines and the NAC line. | TS sheet |
| S-09 | **Upload**: VIR, SP, NF and deductions + one NAC line per region, so every region sums to 0. | Transactions sheet: 4 NAC lines, sum 0 |
| S-10 | Newer 7-digit bill-tos (9201256) are uploaded as 191 + the number (1919201256). | video 1:07:46 |
| S-11 | References are unique: already in Oracle or repeated in this payment -> `-1`, `-2`. At most 20 characters. | FEB 09: 6 of 6 with -1; FEB 02 used -26-1 / -26-2: to confirm |
| S-12 | **Receipt**: one receipt, number `NAC<EFT>`, on the Quebec account 60503137, batch `Sobeys <yyyy-mm-dd>`: every Oracle document at its open amount + the four NAC lines = EFT total. | video 1:15:43-1:16:20; Receipt sheet |

## To confirm with the business

1. Suffix for a deduction number already in Oracle (team: `000003469CREC1-26-2`, `-1`, `-MMDD`).
2. Region of a deduction without a region letter: QC deductions went to Atlantic (101030686 237,500.00;
   DM26-068 299,816.59). Is that the rule?
2b. When do many not-found invoices become one `DUP-<bill-to>-<yymmdd>` line (we use 50 or more), and are they
   duplicate payments of invoices already paid?
3. Distribution invoices that are not open: NF- or SP-?
4. Receipt method name and batch name pattern; receipt account (Quebec, as Umer does).
5. Whether Lawton's (787) keeps its own volume rebate line (Linda, 34:18: "we may be able to leave it all on the
   same sheet").

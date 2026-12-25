# ParcelGuard

**Freight invoice auditing and recovery tracking for finance and logistics teams**

What should a parcel have cost, which charges need review, and how much was actually recovered? ParcelGuard compares carrier invoices with shipment records and contract rates. A reviewer can inspect the calculations, prepare a dispute and record a verified refund or credit.

**Try the demo** · Download the application ZIP under **Releases → Assets**, extract it and follow the steps below. The examples use synthetic data. All amounts are in Singapore dollars before GST.

## Start locally

Use Python 3.10 or later with SQLite and a modern browser. Keep the terminal open while using the dashboard. The launcher checks for openpyxl 3.1.x and needs internet access for first-time installation if missing.

| Platform | Dashboard | Sample generator |
| --- | --- | --- |
| macOS | `Start ParcelGuard.command` | `Generate Samples.command` |
| Windows | `System/Start ParcelGuard.bat` | `System/Generate Samples.bat` |

From the extracted project directory, you can also run `python3 System/bootstrap.py` on macOS or `py -3 System/bootstrap.py` on Windows. Open the localhost URL printed by the launcher if the browser does not open. The HTML file alone cannot run the audit. Stop the local service with Ctrl+C.

## Audit the supplied invoices

1. In a fresh copy, select **Load Demo Workspace**. It loads October and November 2026. **This replaces the current data, templates and contracts.** Use **File Upload → Workspace → Export ZIP** before restoring a demo over your work.
2. In **File Upload**, select **Choose Files**. Select all five Excel files in [the December sample folder](Sample%20Dataset/2026-12%20-%20Full%20Month/), then click **Run Audit**. The four invoice formats are detected automatically.
3. Select **December 2026** with all carriers and accounts. Before making any changes, check the results below.
4. In **Case Detail**, open **CASE00142**. The invoice bills S$9 for base freight against an expected S$6 and includes a further S$5 oversize fee. Review both lines. The S$8 difference is a proposed dispute. Only a verified payment or credit counts as recovery.
5. In **Report Center**, export the audit workbook, review memo or management presentation. Compare them with [Output Examples](Output%20Examples/).

| Before manual review | December 2026 | All Periods |
| --- | ---: | ---: |
| Shipments audited | 1,200 | 3,600 |
| Cases, including closed cases | 106 | 247 |
| Audited spend | S$11,138.50 | S$33,673.80 |
| Potential overcharges | S$401.50 | S$934.40 |
| Potential / spend | 3.60% | 2.77% |
| Confirmed disputes | S$0.00 | S$452.90 |
| Actual recovery | S$0.00 | S$340.80 |

December has 107 flagged lines in 106 cases. Two lines need evidence and have no estimated amount. The earlier periods include simulated reviews and recoveries. October and November each cover 15 days, December covers 31. Avoid comparing raw monthly totals across unequal periods. The simulated date advances to 8 January 2027 when the last December invoice is received.

## Generate additional data

Run the separate generator from the table above. For a one-month trial enter `2027-01`, leave the last month blank, use 300 shipments per carrier, leave the error rate blank and enter seed 42. The generator creates one shipment register and four invoices under **Sample Dataset**. Use one set per month. Existing folders are preserved.

For a full-year test, run this from the project directory on macOS. On Windows replace `python3` with `py -3`.

```bash
python3 System/bootstrap.py generator --start 2027-01 --end 2027-12 --count 300 --seed 42
```

With the bundled four carriers this produces 60 files and 14,400 shipments. The default scenario includes deliberately unmatched charges. A specified error percentage controls the generation of anomalies, not the fraction of spend flagged. These are test records, not measured business savings.

## How the audit works

- **Inputs** · One shipping workbook with shipments and packages, carrier workbooks with invoice headers and charge lines, and the active contract settings. The starter templates and rate rules are under `System/templates` and `System/config`.
- **Matching** · Match carrier, account and tracking number, with a unique shared reference as a fallback. A single order can contain multiple parcels.
- **Pricing** · Apply the contract effective on the order or pickup date, then calculate chargeable weight, base freight and surcharges. Investigate weight, duplicate, surcharge, rate and unmatched exceptions.
- **Action** · Review flagged lines, obtain approval where needed and track disputes through settlement. The dashboard highlights potential overcharges above 2.5% of audited spend and carrier flagged shipment rates above 3%.
- **Storage** · Python serves the browser interface locally. SQLite stores the workspace under `System/database`. Each installation has its own data. Role changes, correspondence and settlements are simulated. This prototype does not provide multi-user authentication or live bank integration.

## Troubleshooting

- For missing dependencies, install from `System/requirements.txt` into your Python environment. On macOS you can run `bash "Start ParcelGuard.command"` in the extracted folder.
- If a month has already been imported, do not upload it again. **Clear Workspace** removes transactions and cases but retains the active contract settings. Back up first.
- The preset contracts cover September 2025 through December 2027. For a later period use **File Upload → Rate Configuration → New Version** with an approver profile.
- Only use trusted workbooks and backups. Keep private invoices, database files and exported workspaces out of the public repository.

See [Start Here](Start%20Here.txt) for bilingual setup and contract instructions. This project was developed for AN6821 Python Office Automation at Nanyang Technological University. The bundled browser libraries and icons retain their notices in `System/ParcelGuard.html`.

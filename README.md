![ParcelGuard — Freight audit and recovery tracking](docs/images/banner.svg)

<p align="center">
  <a href="https://github.com/ParcelGuard-Labs/ParcelGuard/releases/latest"><img alt="Latest release" src="https://img.shields.io/github/v/release/ParcelGuard-Labs/ParcelGuard?label=release&amp;color=206153&amp;labelColor=243d39"></a>
  <a href="https://github.com/ParcelGuard-Labs/ParcelGuard/releases"><img alt="Total release asset downloads" src="https://img.shields.io/github/downloads/ParcelGuard-Labs/ParcelGuard/total?label=downloads&amp;color=206153&amp;labelColor=243d39"></a>
  <img alt="Python 3.10 or later" src="https://img.shields.io/badge/Python-3.10%2B-34685f?labelColor=243d39">
  <img alt="Launchers for macOS and Windows" src="https://img.shields.io/badge/launchers-macOS%20%7C%20Windows-755737?labelColor=243d39">
</p>

<p align="center">
  <a href="https://github.com/ParcelGuard-Labs/ParcelGuard/releases/download/V1.0.0/ParcelGuard_Github.zip"><img src="docs/images/download.svg" width="280" alt="Download ParcelGuard V1.0.0 ZIP"></a>
</p>

<p align="center">
  <a href="#quick-start">Quick start</a> ·
  <a href="#how-it-works">Workflow</a> ·
  <a href="#sample-reports">Sample reports</a> ·
  <a href="#batch-validation">Test results</a> ·
  <a href="#meet-the-team">Team</a>
</p>

**Which shipping charges should you challenge, and how much did you get back?** ParcelGuard helps finance and logistics teams check carrier invoices against shipping records and contract rates. Reviewers can trace each discrepancy to its source, prepare a claim and track the refund or credit.

![All Periods dashboard with S$33,673.80 audited, S$934.40 flagged, S$452.90 confirmed and S$340.80 recovered](docs/images/overview.jpg)

In the three-period demo, **S$934.40** was flagged for review. The team confirmed **S$452.90** in disputes and verified **S$340.80** in recoveries. These figures represent successive stages of the same process. Adding them would double-count money.

## Quick start

Download the [V1.0.0 application ZIP](https://github.com/ParcelGuard-Labs/ParcelGuard/releases/download/V1.0.0/ParcelGuard_Github.zip) and extract the entire folder. Use **Python 3.10+** with SQLite and a modern browser. The launcher checks for openpyxl 3.1.x and needs internet access if it must install the dependency.

| Platform | Launch the dashboard | Generate new samples |
| --- | --- | --- |
| macOS | `Start ParcelGuard.command` | `Generate Samples.command` |
| Windows | `System/Start ParcelGuard.bat` | `System/Generate Samples.bat` |

Keep the terminal open. If the browser does not open automatically, use the local address printed in the terminal. Press **Ctrl+C** to stop. The public release is **V1.0.0**. The launcher and dashboard still display the internal build number **4.1**. The macOS launchers have been tested. Windows device testing is pending.

> **Before loading the demo**, export any existing work under **File Upload → Workspace → Export ZIP**. Loading the demo replaces the current transactions, templates and contracts.

1. In a fresh copy, choose **Load Demo Workspace** to load the October and November 2026 audit history.
2. Under **File Upload → Choose Files**, select all five workbooks in [Sample Dataset / 2026-12 - Full Month](Sample%20Dataset/2026-12%20-%20Full%20Month/). Click **Run Audit** once.
3. Select **December 2026** with all carriers and accounts. Check the figures below before reviewing any charges.
4. In **Case Detail**, open **CASE00142** to inspect the calculation. Switch to **All Periods** for the cumulative dashboard and management report.

| Demo checkpoint | December 2026 | All Periods |
| --- | ---: | ---: |
| Shipments audited | 1,200 | 3,600 |
| Cases, including closed cases | 106 | 247 |
| Audited spend | S$11,138.50 | S$33,673.80 |
| Potential overcharges | S$401.50 | S$934.40 |
| Potential overcharges / spend | 3.60% | 2.77% |
| Confirmed disputes | S$0.00 | S$452.90 |
| Actual recovery | S$0.00 | S$340.80 |

December has 107 flagged lines across 106 cases. Two lines need evidence before an amount can be estimated. The earlier periods include simulated reviews and recoveries. October and November cover 15 days each, while December covers 31, so their spending totals are not directly comparable. All amounts are in SGD before GST.

## How it works

![Invoices, shipping records and rates feed an automated check. Reviewers examine exceptions and file claims. Finance verifies settlement.](docs/images/workflow.svg)

Carrier invoices often use different column names. ParcelGuard maps each format to a shared structure and matches shipments by carrier, account and tracking number. A unique shared reference can serve as a fallback. Multiple parcels can belong to one order.

The audit applies the contract in force on the relevant order or pickup date. It recalculates chargeable weight, base freight and surcharges, then flags weight differences, duplicates, unsupported surcharges, rate differences and charges without a matching shipment.

### Follow one S$8 case

In **CASE00142**, the carrier billed 12 kg. The package measurements and contract rounding rule give a chargeable weight of 6.5 kg. Base freight falls from S$9 to S$6, leaving **S$3** to review. Neither parcel meets the oversize threshold, so the **S$5** surcharge also needs review.

![Case detail for CASE00142 showing the S$3 base freight difference, S$5 oversize charge and review stage](docs/images/case.jpg)

The proposed dispute is **S$8**. A reviewer can confirm or exclude each charge, or ask for more evidence. Only a verified payment or offset increases actual recovery.

## Sample reports

Open an example below to see what the team can share after an audit. The Excel and Word files cover December. The management presentation covers all three periods.

| Example | What to look for |
| --- | --- |
| [Excel audit workbook](Output%20Examples/Audit_December_2026.xlsx) | Review lines, source evidence and reason codes |
| [Word review memo](Output%20Examples/Review_Memo_December_2026.docx) | Pending decisions, proposed amounts and sign-off |
| [PowerPoint management report](Output%20Examples/Management_All_Periods.pptx) | Six slides on spending, carrier alerts, disputes, recovery and follow-up |

![Report Center showing the three exported examples and a preview of the management report](docs/images/reports.jpg)

## Batch validation

In a separate test, the sample generator produced a full year of synthetic invoices and shipping records for four carriers. The audit matched every injected discrepancy by charge ID, reason and amount.

| Test period | Excel files | Shipments | Flagged cases | Matched anomaly lines |
| --- | ---: | ---: | ---: | ---: |
| January–December 2027 | 60 | 14,400 | 688 | 700 of 700 |

A case can contain several lines. This check measures consistency with the built-in generator. Accuracy on independent carrier data still needs to be evaluated.

### Generate your own test

For one month, run the sample generator, enter `2027-01`, leave the last month blank, choose 300 shipments per carrier, leave the error rate blank and use seed 42. The generator writes one shipment register and four invoices under **Sample Dataset**. Existing folders are preserved. Import only one set for each month.

To reproduce the full-year inputs, start from the extracted project directory with the preset rates and four default carriers. On Windows, replace `python3` with `py -3`.

```bash
python3 System/bootstrap.py generator --start 2027-01 --end 2027-12 --count 300 --seed 42
```

Use a separate fresh copy to audit the 60 generated files without the demo history. A custom error rate controls how often the generator introduces anomalies. The proportion of spend flagged will vary with the charges.

## Setup and data handling

- **Startup** · From the extracted folder, run `python3 System/bootstrap.py` on macOS or `py -3 System/bootstrap.py` on Windows. Opening the HTML file alone skips the Python service. Dependencies are listed in [requirements.txt](System/requirements.txt).
- **Contracts** · The presets cover September 2025 through December 2027. An approver can extend coverage under **File Upload → Rate Configuration → New Version**. See the [bilingual user guide](Start%20Here.txt) for carrier setup.
- **Thresholds** · The dashboard highlights potential overcharges above 2.5% of audited spend and carrier flagged shipment rates above 3%.
- **Storage** · Each local installation keeps its own SQLite database under `System/database`. **Clear Workspace** removes transactions and cases while keeping active contracts and templates. Export a backup first.
- **Scope** · Only import trusted files. Keep private invoices, databases and workspace backups out of the public repository. User roles, correspondence and payments are simulated. Each demo runs locally without shared logins or live bank connections.

## Meet the team

[ParcelGuard Labs](https://github.com/ParcelGuard-Labs) is a five-person team from the MSc Business Analytics programme at Nanyang Technological University. We built ParcelGuard for AN6821 Python Office Automation.

| Role | Responsibility |
| --- | --- |
| A · Data integration | Map carrier invoice formats and validate shipment records. |
| B · Freight audit | Apply contract rates, recalculate charges and classify exceptions. |
| C · Case review | Design evidence checks, review decisions and approval steps. |
| D · Recovery and reporting | Track dispute settlements and prepare finance reports. |
| E · Dashboard and integration | Connect the workflow, build the dashboard and test the complete application. |

[Report an issue or suggest an improvement](https://github.com/ParcelGuard-Labs/ParcelGuard/issues). Please use synthetic examples and remove personal or commercial data before posting.

Third-party browser library and icon notices are included in [ParcelGuard.html](System/ParcelGuard.html).

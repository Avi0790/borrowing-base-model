# Borrowing Base Model (Excel)

An Excel model that calculates how much a company can draw on an asset-based revolving line of credit. It takes a client's accounts receivable aging and inventory listing, removes ineligible collateral, applies advance rates, subtracts reserves and outstanding loans, and reconciles the collateral and loan balances to the general ledger.

The client, "Riverbend Industrial Supply, Inc.", and every number in the workbook are made up. The structure follows how asset-based lenders build a monthly borrowing base certificate.

![Borrowing base certificate](borrowing_base_certificate.png)

## Result (as of 11/30/2026)

| | Amount |
|---|---|
| Gross AR | $4,421,735 |
| Eligible AR (66% of gross) | $2,931,133 |
| AR availability at 85% | $2,491,463 |
| Gross inventory at cost | $2,691,801 |
| Eligible inventory (64% of gross) | $1,728,017 |
| Inventory availability at 50% (under the $1M sublimit) | $864,009 |
| Rent reserve | ($75,000) |
| Borrowing base | $3,280,472 |
| Loans and letters of credit outstanding | ($3,150,000) |
| Excess availability | $130,472 |

About a third of the gross receivables are ineligible. The largest items are invoices over 90 days ($577K), affiliate receivables ($246K) and concentration: one customer, Delta Fabrication, is 32% of eligible AR, so the $224K above the 25% cap is excluded. With only $130K of headroom, the client would go over its borrowing base if it drew more cash without new eligible sales.

## Workbook sheets

| Sheet | Contents |
|---|---|
| README | Purpose, sheet guide, color legend |
| Borrowing_Base | The certificate: gross collateral, ineligibles by category, advance rates, sublimit, reserves, facility limit, availability |
| Assumptions | Facility terms and eligibility rules (blue inputs) |
| AR_Aging | 169 invoices with days past invoice, aging bucket, ineligibility reason and eligible amount |
| Customers | Customer master and aging by customer, with cross-aging, contra and concentration tests |
| Inventory | 48 SKUs at cost with category, location, days since last movement and ineligibility reason |
| GL_Trial_Balance | Mock trial balance for the same date |
| GL_Reconciliation | AR subledger to GL 1200, inventory perpetual to GL 1400, and loan balance to GL 2500 |
| Checks | 10 control checks that all have to show OK |

## Eligibility rules

Accounts receivable, tested in this order so no dollar is excluded twice:

1. Invoice more than 90 days past invoice date
2. Cross-aging: if 50% or more of a customer's balance is over 90 days, all of that customer's AR is out
3. Foreign customer without credit insurance (the Canadian customer is insured and stays eligible; the Mexican one is not)
4. Affiliate (intercompany) receivables
5. Government receivables without an assignment of claims
6. Contra: the customer is also a vendor, so AR up to the amount owed to them is excluded
7. Concentration: eligible AR from one customer above 25% of total eligible AR
8. Unapplied cash found in the GL reconciliation

Inventory:

1. Work in process
2. Stock on consignment at customer sites
3. In-transit stock
4. Slow-moving stock with no movement in over 180 days
5. Cycle count shrink posted to the GL but not yet to the perpetual records

Stock at the third-party warehouse in Memphis stays eligible, but the lender holds a $75,000 rent reserve because there is no landlord waiver.

## GL reconciliation

| Account | Subledger | Reconciling items | GL | Difference |
|---|---|---|---|---|
| 1200 AR | AR aging | Unapplied cash (-$42,500), credit memo not yet posted to GL (+$6,800) | $4,386,035 | $0 |
| 1400 Inventory | Perpetual listing | Capitalized freight (+$18,750), unposted shrink (-$9,420) | $2,701,131 | $0 |
| 2500 Revolver | Lender loan system $3,000,000 | none | $3,000,000 | $0 |

Two reconciling items also change the borrowing base: the unapplied cash comes out of eligible AR, and the shrink comes out of eligible inventory. If anyone edits the aging or inventory, the reconciliation status changes to INVESTIGATE and the Checks sheet flags it.

## How to use it

- Change any blue input on the Assumptions sheet (advance rates, the 90-day cutoff, the concentration cap, loan balance) and the whole workbook recalculates.
- Every calculated cell is a formula. Blue text is source data, black is a calculation, green pulls from another sheet.
- Try raising the concentration cap to 35% or the loan balance to $3.2M to see the excess availability move. At $3.2M the client is overadvanced by about $70K and the status turns red. The revolver reconciliation also flags it, because the GL still shows $3.0M.

## Rebuilding the data

The workbook is generated with Python so the mock data can be reproduced:

```
python3 generate_data.py     # writes mock_data.json (fixed random seed)
python3 build_workbook.py    # writes Borrowing_Base_Model.xlsx with live formulas
```

Requires Python 3 and openpyxl. Open the file in Excel afterward so the formulas calculate.

## Tools

Excel (SUMIFS, INDEX/MATCH, nested IF, MIN/MAX, conditional formatting, data validation), Python (openpyxl) for generating the mock data.

## Independent scenario and reconciliation check

The Excel workbook remains the primary certificate. The standard-library Python
calculator independently evaluates its documented eligibility order and single-pass
concentration rule against the same synthetic source, using decimal arithmetic.
It does not alter the workbook.

```bash
python scenario.py
python scenario.py --loan 3200000
python scenario.py --concentration 0.35
python -m unittest discover -s tests -v
```

At the default terms, the independently calculated borrowing base is $3,280,471.53675
and excess availability is $130,471.53675 (displayed to the nearest dollar in the
certificate). Increasing the outstanding loan to $3.2M gives an overadvance of
$69,528.46. All figures are fictional scenario results.

For reconciliation, supply an external JSON file with positive balances keyed
`ar`, `inventory` and `revolver` via `--gl path/to/gl.json`; missing GL is
reported as null (unverified), not silently marked reconciled. The regression
tests use the fixed mock GL balances shown in the certificate.

The Python scenarios do not recalculate Excel cells or confirm lender compliance.
The existing workbook's fixed 90-day display buckets and configurable eligibility
cutoff should be reviewed when changing that cutoff; the independent calculator
uses the actual chosen cutoff consistently. The Excel worksheet should also be
reconciled after changing source data or loan inputs.

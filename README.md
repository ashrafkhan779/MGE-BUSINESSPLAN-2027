# Business Plan 2027 dashboard: MGE, KSA, PVG, MTES

One interactive dashboard for four companies, built from their business-plan workbooks.
Pick a company in the header and every tab (Overview, OIT, Sales target, Billing,
Carry forward 2028) shows that company only. Every number can be edited inside the page,
so the Excel files are not needed again after the first conversion.

## Files

| File | What it is |
|---|---|
| `index.html` | The dashboard. One self-contained file: charts, fonts and a copy of all four companies' data are inside it. Works offline. This is the only file you need to open. |
| `data.json` | The input numbers of all companies (targets, actuals, order in hand, COGS, opex, customer lists). |
| `convert.py` | Turns the Excel workbooks into `data.json`, and can write that data into `index.html`. |
| `README.md` | This file. |

## Open it

Double-click `index.html`. No server, no installation and no internet connection are needed.
A list of alerts for the selected company opens on start. Close it, or tick
"Do not open this list when the dashboard starts".

## Companies

The company buttons sit in the header, in front of the supply / service switch.

| Company | Streams | OIT target | Sales target | Booked sales | Opex | Customers |
|---|---|---|---|---|---|---|
| MGE | supply + service | 48,500,000 | 40,800,000 | 15,628,272 | 14,000,000 | 65 |
| KSA | supply + service | 31,000,000 | 23,000,000 | 0 | 1,200,000 | 0 |
| PVG | supply + service | 3,200,000 | 2,700,000 | 190,000 | 610,592 | 20 |
| MTES | service only | 8,000,000 | 7,000,000 | 1,470,000 | 2,200,000 | 18 |

- Selecting a company changes the red initials, every chart, table, alert, the break-even
  panel and the settings. Nothing from another company is mixed in, and there is no combined view.
- The dashboard remembers the last company you looked at.
- MTES has no supply columns in its workbook, so its supply columns, tiles and the
  supply / service switch are hidden.
- Each company has its own settings (name, currency label, opex, alert limits) behind the
  sliders icon. KSA, PVG and MTES carry only their short name; type the full name there.

## Change the numbers inside the dashboard

1. Pick the company, then click **Edit data**. A red bar confirms editing is on.
2. Type in any outlined cell on any tab. Enter moves down, Tab moves right.
   `1.5M` and `250K` are accepted. Leave a cell empty for "not entered yet".
3. Each change is saved in the browser at once and every tab of that company recalculates.
   **Undo** steps back one change at a time.
4. Click a customer row (OIT tab) to edit or delete it. **Add customer** adds a line.

Edits live in that browser on that computer. To keep or share them, open **Save / load**:

- **Download the dashboard with these numbers built in** gives a new `index.html` holding
  all four companies with your edits. This is the simplest way to archive or email a version.
- **Download data.json** saves the numbers of all companies. **Load a data.json** brings them back.
  A file that holds one company replaces only that company.
- **Reset** returns one company, or all of them, to the numbers converted from the workbooks.

Edits made to MGE in the earlier one-company version are carried over the first time this
version is opened in the same browser.

## How the five tabs are linked

Only input cells are stored. Everything else is calculated in the page.

| Tab | You enter | Calculated |
|---|---|---|
| OIT (order intake) | Monthly target and actual. Customer list with target and actual. | Totals, achievement, running total, customer ranking, check that monthly and customer totals agree. |
| Sales target | Monthly target, order in hand (OIH) and sales from OIT. | Sales actual = OIH + OIT. Variance and variance %. |
| Billing | COGS by month. Annual opex (settings). | Billing = Sales actual (linked). Gross profit, GP %, opex per month, net profit, NP %. |
| Carry forward 2028 | Nothing of its own. | Balance = OIT actual (OIT tab) less OIT billed as sales (Sales target tab). |
| Overview | Nothing. | Headline, the five-stage plan rail, profit bridge, break-even what-if, top alerts. |

The supply / service switch and the period selector apply to every tab. Clicking a month in a
monthly chart focuses all tabs on that month; click it again to clear.

The break-even panel (Overview) lets you type a gross margin and an opex figure. Those are a
what-if for that panel only; the plan is not changed. For a single stream, opex defaults to that
stream's share of the sales target.

## convert.py

Needs Python 3.8+ and openpyxl (`pip install openpyxl`). One workbook per company; the short name
comes from the file name (`MGE_Business_Plan2027.xlsx` gives MGE, `KSA.xlsx` gives KSA).

```
python convert.py MGE_Business_Plan2027.xlsx KSA.xlsx PVG.xlsx MTES.xlsx --embed index.html
python convert.py --into data.json KSA.xlsx --embed index.html     # refresh one company, keep the rest
python convert.py --embed-only data.json index.html                # push an edited data.json into index.html
python convert.py ... --name KSA="Full company name" --currency KSA=SAR
```

Use `--embed` when you open the dashboard by double-click: browsers do not let a local page read a
separate `data.json`. On a web server the dashboard reads `data.json` itself. A newly converted
file replaces older browser edits (they are kept aside, not deleted). A fifth workbook simply
becomes a fifth button.

## What to know about the three new workbooks

1. **KSA has no customers and no booked sales.** Its customer sheet holds 20 numbered blank rows,
   and there is no order in hand, so sales, billing and gross profit are zero. The 1,200,000
   opex is the only figure below the targets.
2. **PVG and MTES have no COGS.** Where billing exists with no cost, gross profit equals billing
   (100% margin), exactly as the workbooks calculate it. The dashboard marks those months
   "no COGS", raises an alert, and does not quote a break-even point until a cost is entered
   or a margin is typed into the break-even panel.
3. **MTES is service only**, and its NP % column is broken in the workbook (`#REF!` in the formula).
   The dashboard calculates NP % itself.
4. **Currency.** No workbook names a currency. All four are labelled AED. If KSA is planned in SAR,
   change the label in KSA's settings. Because companies are never added together, the label is
   the only thing affected.
5. **Billing totals** in the KSA and PVG workbooks sum January to July only, as in MGE.
   The dashboard sums all twelve months.

## Where the dashboard differs from the workbooks, on purpose

- **NP %** is net profit divided by billing. The workbooks divide by gross profit.
- **MGE service gross profit.** MGE has no service COGS and types a lump sum of 2,600,000 on the
  Total row. The dashboard spreads it across months by service billing and marks it "est.".
  Full-year gross profit (6,041,149) and net profit (-7,958,851) match the workbook.
- Customers that appear on several lines are added together in the ranking charts.
- **OIT = order intake, OIH = order in hand**, read from the column names.

## Checks run on this build

Automated in headless Chrome at 1440 and 390 pixels wide: all four companies on all five tabs
with no script errors; control totals match the workbooks; switching companies changes every
figure and leaves the others untouched; an edit in MTES is stored under MTES only; reset of one
company; the service-only layout (columns removed in all five tables); alerts per company;
break-even inputs and filters; customer add, edit, search, sort; download and reload of
data.json; the built-in export reopens with all companies; CSV export; carry-over of earlier
MGE edits; `convert.py` with several workbooks, `--into`, `--embed` and `--embed-only`.

Not tested: Safari and Firefox, printing, and screen readers.

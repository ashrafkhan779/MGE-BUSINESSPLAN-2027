# MGE Business Plan 2027 dashboard

An interactive dashboard built from `MGE_Business_Plan2027.xlsx`. It has five linked tabs
(Overview, OIT, Sales target, Billing, Carry forward 2028), every number can be edited inside
the page, and the Excel file is not needed again after the first conversion.

## Files

| File | What it is |
|---|---|
| `index.html` | The dashboard. One self-contained file: charts, fonts and a copy of the data are inside it. Works offline. |
| `data.json` | The plan's input numbers only (targets, actuals, order in hand, COGS, opex, customer list). |
| `convert.py` | Turns the Excel workbook into `data.json`, and can write that data into `index.html`. |
| `README.md` | This file. |

## Open it

Double-click `index.html`. No server, no installation and no internet connection are needed.

A list of alerts opens on start. Close it, or tick "Do not open this list when the dashboard starts".

## Change the numbers inside the dashboard

1. Click **Edit data** (top right). A red bar confirms editing is on.
2. Type in any outlined cell on any tab. Press Enter to move down a row, Tab to move right.
   Shortcuts such as `1.5M` and `250K` are accepted. Leave a cell empty for "not entered yet".
3. Each change is saved in the browser straight away and every tab recalculates.
   **Undo** steps back one change at a time.
4. Click a customer row (OIT tab) to edit its group, products, services and remarks,
   or to delete it. **Add customer** adds a new line.
5. The settings button (sliders icon) holds the company name, plan year, currency label,
   annual opex, the service gross-profit estimate and the alert limits.

Edits live in that browser on that computer. To keep or share them, open **Save / load**:

- **Download the dashboard with these numbers built in** gives a new `index.html` that opens
  with your edits inside. This is the simplest way to archive a month-end version or email it.
- **Download data.json** saves just the numbers. **Load a data.json** brings them back.
- **Go back to the original numbers** drops the browser edits.

## How the five tabs are linked

Only input cells are stored. Everything else is calculated in the page, so one edit flows
through all tabs.

| Tab | You enter | Calculated |
|---|---|---|
| OIT (order intake) | Monthly target and actual, supply and service. Customer list with target and actual. | Totals, achievement, running total, customer and group ranking, check that monthly and customer totals agree. |
| Sales target | Monthly target, order in hand (OIH) and sales from OIT, supply and service. | Sales actual = OIH + OIT. Variance and variance %. |
| Billing | Supply COGS and service COGS by month. Annual opex (settings). | Billing = Sales actual (linked). Gross profit, GP %, opex per month, net profit, NP %. |
| Carry forward 2028 | Nothing of its own. | Balance = OIT actual (OIT tab) less OIT billed as sales (Sales target tab). |
| Overview | Nothing. | Headline, the five-stage plan rail, profit bridge, break-even slider, top alerts. |

The **Supply + service / Supply / Service** switch and the **period** selector apply to every tab.
Clicking a month in any monthly chart focuses all tabs on that month; click it again to clear.

## Alerts

Alerts are recalculated on the full year after every edit. They cover: net loss and break-even
billing, sales covered by orders, months with nothing booked, months far below target, the share
of OIT that must be billed in-year, thin supply margin, missing COGS, the service profit estimate,
customer concentration, the unassigned "GAP" line, OIT reconciliation, order intake behind plan
(once 2027 starts), accounts awaiting registration, and the expected carry forward.
Limits are editable in settings.

## convert.py

Needs Python 3.8+ and openpyxl (`pip install openpyxl`).

```
python convert.py MGE_Business_Plan2027.xlsx                    # writes data.json
python convert.py MGE_Business_Plan2027.xlsx --embed index.html # also refreshes the copy inside index.html
python convert.py --embed-only data.json index.html             # push an edited data.json into index.html
```

Use `--embed` when you open the dashboard by double-click: browsers do not let a local page read
a separate `data.json`. If the files sit on a web server, the dashboard reads `data.json` itself.
A newly converted file replaces older browser edits (they are kept aside, not deleted).

The script finds sheets and columns by name, so rows can be added and columns reordered.
It prints control totals after each run. For the supplied workbook:

| Check | Value |
|---|---|
| OIT target, month wise | 48,500,000 |
| OIT target, customer wise | 48,500,000 |
| Customers | 65 |
| Sales target | 40,800,000 |
| Sales actual (OIH + OIT) | 15,628,272 |
| Supply COGS | 6,949,694 |
| Opex | 14,000,000 |
| Service gross profit, lump sum | 2,600,000 |

Full-year gross profit (6,041,149) and net profit (-7,958,851) match the workbook.

## Where the dashboard differs from the workbook, on purpose

1. **NP %** is net profit divided by billing. The workbook divides by gross profit.
2. **Service gross profit by month.** The workbook has no service COGS and types a lump sum of
   2,600,000 (1,400,000 + 1,200,000) on the Total row only. The dashboard spreads that lump sum
   across months in proportion to service billing and marks it "est.". As soon as a month has
   service COGS, that month uses billing less COGS instead. Full-year totals are unchanged;
   monthly net profit differs from the workbook because the workbook leaves service profit out
   of the monthly rows.
3. **Billing totals** cover all twelve months. The workbook's Total row sums January to July only,
   which will under-count once August to December have billing.
4. **Total GP, August to December.** The workbook adds the two COGS columns there instead of the
   two gross-profit columns. The dashboard uses gross profit throughout.
5. Customers that appear on several lines (DEWA, EGA, SAPCO, NOMAC, ENOC and others) are added
   together in the ranking charts. The table keeps every line.

## Assumptions to confirm

- **Currency.** The workbook names no currency. The dashboard labels figures AED; change it in settings.
- **OIT = order intake, OIH = order in hand.** Read from the column names.
- **Sales actual** is treated as sales already covered by orders, since the plan year has not started.
- **Opex** is spread evenly, one twelfth a month.
- The workbook's empty `DASHBOARD` sheet is ignored.

## Checks run on this build

Automated in a headless Chrome browser, light and dark mode, at 1440, 820 and 390 pixels wide:
all five tabs render with no script errors; totals match the workbook; an OIT actual typed in
the OIT tab appears in Carry forward; OIT sales typed in Sales target changes Billing and
Carry forward; service COGS replaces the estimate; invalid input is rejected; undo; reload keeps
edits; stream and period filters; chart month click; customer add, edit, search and sort;
settings; download and reload of data.json; built-in export reopens with the edits; CSV export;
reset; `convert.py` with `--embed` and `--embed-only`; reading `data.json` over a web server.

Not tested: Safari and Firefox, printing, and screen readers.

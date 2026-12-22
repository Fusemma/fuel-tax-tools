# Federal return balancing workbook

Version 4

## What it does

The month's federal excise balancing on the Balancing, gas recap, dsl
recap and oilspill tabs, from six reports pasted whole at A1, each on
its own tab:

| Report | Copy | Paste at A1 on |
|---|---|---|
| Gas purchase report, the PRE-SORT as it comes out | the whole sheet | GAS PURCH |
| Diesel purchase report, the PRE-SORT | the whole sheet | DSL PURCH |
| Federal Gas Collected | its Detail tab | GAS COLLECTED |
| Federal Diesel Collected | its Detail tab | DSL COLLECTED |
| Tax in Price Monthly | its Results tab, with or without its title row | TAX IN PRICE |
| TERSE, if you have it | its Results tab | TERSE |

The sheet sorts every purchase row onto its line: fuel, pipeline,
inventory loads, additive, and tax-paid additive, which counts with
fuel. A pipeline row is one whose order the Collected report sells as
PIPELINE. An inventory load is any other fuel row whose Supplier
Terminal Name has the Inventory supplier (MAIN C9) in it. Its gallons
go on Balancing's Purchases lines and come out due on the 720. The
purchase cells, the sales side, Tax in Price and the 1-15 block fill
themselves. You type the GL amounts (the report's figure sits beside
the gas and diesel AP and the gas AR, with a warning when they're more
than $1.00 apart), the GL account numbers, the on-truck loads and the
EOM pulls. Under each recap's "should be close to zero" sit the sales
and supplier rounding, the lines you explain and what's still off. When
a recap is still $1.00 or more off, CHECK names the order with the
biggest billing mistake and the amount to type if that's it. With the
TERSE in, LOADS ties sold gallons kind by kind, finds the on-truck
loads and lists the orders furthest apart and the rows billed wrong.
Beside exempt diesel (Balancing G37) sits its kerosene (type C): Form
720 claims kerosene on line 8a and diesel on line 7a. A claimed load
comes off the kerosene only up to its order's own kerosene gallons,
since those orders carry diesel too. The light on MAIN says All clear
or the first thing to fix; the gray lines right under it, also on
CHECK, are notes worth a look, but they don't turn the light red. A
filter left on a Collected report's Detail tab: CHECK catches one on a
tax column (Category, Tax Name or Tax Exemption), since every sale has
an excise line and a LUST line and that filter splits them. A filter on
order, customer or ship-to drops whole sales, both lines, so only the
TERSE's ties catch it, when the TERSE is pasted.

The Collected figures are added up on COLLECTED WORK first, with the
figures and names your own Collected files add them up by: Excise Tax
Paid, Lust Tax Paid, Lust Tax In Price, Excise and Transit, Excise
Exempt-Gov't by product with the Half Month beside it, and the Lust
Total and Excise Total rows with S/B 0. The recaps read their
Collected figures from there, and Goes to names the cell.

One macro keeps the month's file small. It runs only when you click
Trim TERSE, the small gray button on MAIN under the TERSE step; saving
doesn't trim. It takes the TERSE rows the sheet never counts off the
TERSE tab and empties the columns nothing reads. It keeps one row for
each order with none counted, for the on-truck finder, and four
columns to trace a load by: Ship To State, Ship To City, Customer Name
and Ship To Name. No figure changes but CHECK's TERSE row count. Any
time it can't be sure, as when the TERSE tab has hidden or filtered
rows, notes, merged cells or anything typed beside it, or Excel is set
to calculate by hand, it leaves the TERSE whole. Either way, a gray
line beside the button says what the click did. It never shows a box.
Rows a click took off don't come back, and Ctrl Z can't undo it: paste
the TERSE again to see them, and again after you give a product type a
line on LISTS.

Printed, gas recap is portrait at full size on 6 pages: the recap
across 4, then the on-truck table, then what the TERSE finds. dsl
recap is landscape, fit to one page wide, on 2: the recap, then the
on-truck table.

## Each month

The steps are on MAIN.

## Open

- A fuel row with a blank Dollars cell that isn't an inventory load is
  one nobody billed tax on. CHECK names it and the amount to type under
  Explained by hand if the supplier left the tax off. The sheet doesn't
  add that tax to the return.
- An inventory load needs its Supplier Terminal Name left on its row.
  Cleared, it reads as fuel nobody billed.
- A barrel load from the Inventory supplier that isn't sold as PIPELINE
  the same month counts as an inventory load, so its gallons are due.
- A truck load on the same order as a pipeline sale counts as pipeline.
- An order taxed wrong on a sale, or sold gallons that don't tie, turn
  the light red at $1.00 or more.
- Tax-paid additive moves to fuel by one rule: an additive row the
  supplier billed federal tax on, its Dollars cell showing a figure,
  $0.00 included. It counts clear or dyed by its product type. If you
  moved additive gallons by hand before, compare the first month's
  count with yours; MAIN lists each row.
- Which month an exempt load on truck goes on is still open. Last
  month's on-truck table takes claimed clear or claimed gas: that load
  comes out of this month's exempt sales, and out of the 1-15 block's
  too when it was invoiced the 1st to the 15th, and its dollars come
  off at LUST. Typed clear or gas, it stays in this month's exempt
  sales. A claimed load whose order is blank or isn't on this month's
  exempt sales turns the light red, so check the order number. So does
  an order typed claimed for more gallons than it sold exempt this
  month; fewer shows a gray note. An order typed claimed and as another
  kind turns it red too: type the load once. So does a load's gallons
  typed below zero or as text, or a claimed load's left blank or 0.
- No tab is protected, so nothing stops typing over a formula.
- Superfund in price is the Tax in Price report's figure. If you typed
  it by hand before, compare the first month's with yours.
- The superfund rate on LISTS, $0.18 a barrel, holds for 2026 and 2027.
  Superfund has no check: it's a pass through and won't balance, so
  nothing on CHECK or MAIN looks at it, and the oilspill superfund
  block works as on your own sheet.
- Diesel's still off can hold a few dollars: purchase rows billed
  short by more than Tax in Price's LUST in price, or an X DROP load
  the supplier billed and the customer wasn't. They stay in still off
  until you explain them on the lines above it.
- COLLECTED WORK's Excise Total rows take the X DROP off too, so their
  S/B 0 is 0. If your own Collected files' Excise Total leaves the X
  DROP in, yours shows it. The S/B 0 cell's note says so.
- The line beside Trim TERSE says what the last click did. It stays
  until the next click, even after you paste a new TERSE.
- A shape drawn on the TERSE stays where it is when a click takes rows
  off, and a cell's fill on a row that goes ends up on an empty row far
  down. Neither changes a number; a pasted report brings neither.

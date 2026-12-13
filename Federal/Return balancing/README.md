# Federal return balancing workbook

Version 1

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
| Tax in Price Monthly | its Results tab | TAX IN PRICE |
| TERSE, if you have it | its Results tab | TERSE |

The sheet sorts every purchase row onto its line: fuel, pipeline (the
rows under the report's blank gap), additive, and tax-paid additive,
which counts with fuel. The purchase cells, the sales side, Tax in
Price and the 1-15 block fill themselves. You type the GL amounts (the
report's figure sits beside the gas and diesel AP and the gas AR, with
a warning when they're more than $1.00 apart), the GL account numbers,
the on-truck loads and the EOM pulls. Under each recap's "should be
close to zero" sit the sales and supplier rounding, the lines you
explain and what's still off. With the TERSE in, LOADS ties sold
gallons kind by kind, finds the on-truck loads and lists the orders
furthest apart and the rows billed wrong. Beside exempt diesel
(Balancing G37) sits its kerosene (type C): Form 720 claims kerosene on
line 8a and diesel on line 7a. A claimed load comes off the kerosene
only up to its order's own kerosene gallons, since those orders carry
diesel too. The light on MAIN says All clear or the first thing to
fix; the gray lines right under it, also on CHECK, are notes worth a
look, but they don't turn the light red. A filter left
on a Collected report's Detail tab: CHECK catches one on a tax column
(Category, Tax Name or Tax Exemption), since every sale has an excise
line and a LUST line and that filter splits them. A filter on order,
customer or ship-to drops whole sales, both lines, so only the TERSE's
ties catch it, when the TERSE is pasted.

The Collected figures are added up on COLLECTED WORK first, with the
figures and names your own Collected files add them up by: Excise Tax
Paid, Lust Tax Paid, Lust Tax In Price, Excise and Transit, Excise
Exempt-Gov't by product with the Half Month beside it, and the Lust
Total and Excise Total rows with S/B 0. Each recap cell reads its
figure from there, and Goes to names the cell.

One macro keeps the month's file small. Each time you save, it takes
the TERSE rows the sheet never counts off the TERSE tab and empties
the TERSE columns nothing reads. An order with no row the sheet counts
keeps its first row, since the on-truck finder looks for every order.
It keeps the columns the sheet reads and four to trace a load by: Ship
To State, Ship To City, Customer Name and Ship To Name. No other tab
changes, and only CHECK's TERSE row count goes down. It leaves the
TERSE whole, and the file big, when the tab doesn't hold the TERSE or
runs past row 40,000, when it's protected or a table, when rows on it
are hidden or filtered, when it has notes, comments or merged cells or
anything typed to its right, or when Excel is set to calculate by hand
or is still calculating. When its dates run into a second month it
keeps every row and only empties the columns. The macro never shows a
box. Rows a save took off don't come back: if you give a left-out
product type a line on LISTS later, paste the TERSE again, as LISTS
says.

Printed, gas recap is portrait at full size on 6 pages: the recap
across 4, then the on-truck table, then what the TERSE finds. dsl
recap is landscape, fit to one page wide, on 2: the recap, then the
on-truck table.

## Each month

The steps are on MAIN.

## Open

- Tax-paid additive moves to fuel by one rule: an additive row the
  supplier billed federal tax on, its Dollars cell showing a figure,
  $0.00 included. It counts clear or dyed by its product type. If you
  moved additive gallons by hand before, compare the first month's
  count with yours; MAIN lists each row.
- A refund is claimed in the month the fuel is sold, so an exempt load
  on truck is typed clear or gas like any load, and its refund goes on
  the month it's sold. Last month's table also takes claimed clear or
  claimed gas, for a load whose refund you already claimed last month:
  it comes out of this month's exempt sales, and out of the 1-15
  block's too when it was invoiced the 1st to the 15th. A claimed load
  whose order is blank or isn't on this month's exempt sales turns the
  light red, so check the order number. So does an order typed claimed
  for more gallons than it sold exempt this month, its rows added up;
  fewer shows a gray note to type the whole load if its whole refund
  was claimed. An order typed claimed and as another kind on last
  month's table turns it red too: type the load once. So does a load's
  gallons typed below zero or as text, or a claimed load's left blank
  or 0.
- Superfund in price is the Tax in Price report's figure. If you typed
  it by hand before, compare the first month's with yours.
- The superfund rate on LISTS, $0.18 a barrel, holds for 2026 and 2027.
  Superfund collected isn't in any of the six reports, so its still off
  can't be traced from them. While it's inside the Superfund note band
  on LISTS (1% of the superfund AR GL you type in oilspill K5), it
  shows in gray under the light on MAIN as left over and doesn't turn
  the light red. Past the band, as a typo in a superfund GL would be,
  or with K5 blank, it turns the light red. The 1% is a starting pick,
  not settled: a $1,000 typo can stay inside it. You set it on LISTS.
- Diesel's still off can hold a few dollars: purchase rows billed
  short by more than Tax in Price's LUST in price, or an X DROP load
  the supplier billed and the customer wasn't. They stay in still off
  until you explain them on the lines above it.
- COLLECTED WORK's Excise Total rows take the X DROP off too, so their
  S/B 0 is 0. If your own Collected files' Excise Total leaves the X
  DROP in, yours shows it. The S/B 0 cell's note says so.
- When a save leaves the TERSE whole, nothing on the sheet says so; the
  file just stays big, and CHECK's TERSE row count shows the whole
  report.
- A shape drawn on the TERSE stays where it is when a save takes rows
  off, and a cell's fill on a row that goes ends up on an empty row far
  down. Neither changes a number; a pasted report brings neither.

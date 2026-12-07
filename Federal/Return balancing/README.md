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
furthest apart and the rows billed wrong. The light on MAIN says All
clear or the first thing to fix; gray notes under it on CHECK are
worth a look but don't hold the light. CHECK also catches a Collected
report copied short, as a filter on its Detail tab would leave it,
since every sale has both an excise line and a LUST line. No macro.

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
  claimed gas, for a load whose refund last month's 720 already
  claimed: it comes out of this month's exempt sales.
- Superfund in price is the Tax in Price report's figure. If you typed
  it by hand before, compare the first month's with yours.
- The superfund rate on LISTS is 2026's, $0.18 a barrel. Superfund
  collected isn't in any of the six reports, so its still off can't be
  traced from them: CHECK shows it as a gray note.
- Diesel's still off can hold a few dollars: purchase rows billed
  short by more than Tax in Price's LUST in price, or an X DROP load
  the supplier billed and the customer wasn't. They stay in still off
  until you explain them on the lines above it.

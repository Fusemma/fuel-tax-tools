# GL sort

Version 3

Two macros for the month-end general ledger. SortGL sorts and totals the AP GL. ARGLTotals totals the AR GL. Each works on the sheet that's open.

SortGL moves the AP rows whose document number says ORD, or whose description says BANK or MISC, below a gap, one group per keyword. Then it sums the block left on top. It copies the sheet first. It is safe to run twice, but an amount you type under the sums counts as a row the next time.

It also pairs each ORD with the payment that clears it, on the vendor and the amount. The payments drop to the bottom of the top block, shaded: green when the bill of lading matches too, yellow when one row has no bill of lading, orange when it's your call.

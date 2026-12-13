# GL sort

Version 1

Two macros for the month-end general ledger. SortGL sorts and totals the AP GL. ARGLTotals totals the AR GL. Each works on the sheet that's open.

SortGL moves the AP rows whose document number says ORD, or whose description says BANK or MISC, below a gap, one group per keyword. Then it sums the block left on top. It copies the sheet first, and it is safe to run twice.

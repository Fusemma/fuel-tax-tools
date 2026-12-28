# Sales tax recon

Version 2

Reconciles the TERSE report against the AR sales report and shows only what doesn't agree. Paste each report on its own tab and press Compare reports on HOW TO. RECON shows the totals, a line for each order that doesn't agree, and that order's full rows from both reports. It never changes the report tabs.

It finds the columns by their header text and totals the lines per order number before it compares.

It compares TERSE's Total Product to AR's Taxable Sales. To compare other columns, change AMOUNT_PAIRS at the top of the macro. If you changed it in the old macro, change it here too. Alt F11 opens it.

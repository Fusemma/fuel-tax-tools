# Sales tax recon

Version 1

Reconciles the TERSE report against the AR sales report and shows only what doesn't agree. The two reports go on tabs named TERSE and AR SALES, and CompareReports writes the RECON sheet. It never changes the report tabs.

It finds the columns by their header text and totals the lines per order number before it compares. The note at the top of SalesTaxRecon.bas says what RECON shows.

Open: it builds its own RECON tab, so it's due to ship as one .xlsm with the macro in it.

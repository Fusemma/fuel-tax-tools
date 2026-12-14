# New York sales tax workbook

Version 2

The New York sales and use tax return for part-quarterly (monthly) filers, one workbook a quarter. Paste in each month's five reports: AR Sales Taxes By County, the Terse Sales Report, AR Excise Taxes twice (the PPD one and the OTHER one), and the Purchase Report For PPD Sales. It fills the month's ST-809 with Schedule FR and Local Sales By Jurisdiction, the ST-810 with its Calculate step, and the RECAP. At quarter end the QTR tabs add the three months into the ST-810. One light on MAIN reads All clear, or names the first problem and what to do. No macro. Any Excel from 2010 on.

The steps are on MAIN, under the light.

Open:
- Rates are from Publication 718-F, effective September 1, 2026, so they're right through November 2026. When a rate changes, change it on LISTS.
- The December 1, 2026 edition of 718-F isn't on LISTS yet. It changes how four counties are figured: Chemung, and Oswego outside the city of Oswego, go to a percentage rate; Onondaga goes to cents per gallon through February 28, 2027; Seneca goes to a percentage rate. Moving a county between the cents-per-gallon rows and the percentage rows takes more than a new rate.
- Jurisdiction codes not on LISTS yet: Chemung, Dutchess, Orange, Oswego, Putnam and Rockland on FR steps 4 and 4A, and Ogdensburg (city) on step 5. Type each in its Code cell on LISTS when you have it.
- When the light names something new, like a product type, tax name, exemption or county spelling, add it on LISTS in the first empty row of that table.
- An order with both gas and diesel on one AR line can't be split between step 5's gas and diesel columns. The light names it.

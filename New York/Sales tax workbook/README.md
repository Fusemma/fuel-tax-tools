# New York sales tax workbook

Version 7

The New York sales and use tax return for part-quarterly (monthly) filers, one workbook a quarter. Paste in each month's five reports: AR Sales Taxes By County, the Terse Sales Report, AR Excise Taxes twice (the PPD one and the OTHER one), and the Purchase Report For PPD Sales. It fills the month's ST-809 with Schedule FR and Local Sales By Jurisdiction, the ST-810 with its Calculate step, and the RECAP. At quarter end the QTR tabs add the three months into the ST-810. One light on MAIN reads All clear, or names the first problem and what to do. No macro. Any Excel from 2010 on.

Every void and rebill files on the return in the month it's billed, crossing month or not. To keep an order off the return, type its number in H18 on the month's RECAP: all its lines come off, and v/r xmo carries its tax.

Dyed fuel (a product type whose Fuel is Dyed diesel on LISTS) stays off FR step 7. Dyed sold to GOVT stays off FR step 1 too. Dyed charged sales tax at 3 to 5% or per gallon still counts on FR step 1, the same as clear.

The steps are on MAIN, under the light.

Open:
- Rates are from Publication 718-F. LISTS has the edition effective September 1, 2026, for September to November 2026, and the one effective December 1, 2026, for December 2026 to February 2027; C8 on MAIN picks one. A later quarter turns the light red until LISTS has the next edition. When a rate changes, change it in its edition's table on LISTS.
- One edition a quarter works only while New York changes rates on a quarter's first day. If a new edition starts mid-quarter, the light can't tell.
- New York hasn't posted the December 2026 to February 2027 Schedule FR and ST-810, so December's codes are from the latest form that has each row. Check them against the December forms when they're posted. Seneca's December step 5 code isn't on any form yet, and the light won't say so: type it in its Code cell in the December edition's table on LISTS when you have it.
- Oswego and Ogdensburg go by Ship To City: OSWEGO in Oswego County and OGDENSBURG in St. Lawrence County file on the city's rows. Another spelling, like CITY OF OSWEGO, can land on the county's row; to file it on the city, add that spelling on LISTS under "Where an AR line files".
- When the light names something new, like a product type, tax name, exemption or county spelling, add it on LISTS in the first empty row of that table.
- An order with both gas and diesel on one AR line can't be split between step 5's gas and diesel columns. The light names it.

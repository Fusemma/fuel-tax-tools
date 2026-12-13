# New York sales tax workbook

Version 3

The New York sales and use tax return for part-quarterly (monthly) filers, one workbook a quarter. Paste in each month's five reports: AR Sales Taxes By County, the Terse Sales Report, AR Excise Taxes twice (the PPD one and the OTHER one), and the Purchase Report For PPD Sales. It fills the month's ST-809 with Schedule FR and Local Sales By Jurisdiction, the ST-810 with its Calculate step, and the RECAP. At quarter end the QTR tabs add the three months into the ST-810. One light on MAIN reads All clear, or names the first problem and what to do. No macro. Any Excel from 2010 on.

The steps are on MAIN, under the light.

Open:
- Rates are from Publication 718-F. LISTS has two editions: effective September 1, 2026, for September to November 2026, and effective December 1, 2026, for December 2026 to February 2027. C8 on MAIN picks the one for the quarter. From December 1, 2026, Chemung, Oswego outside the city and Seneca are percentage rows on step 5, and Onondaga is on step 4 at 16 cents a gallon. Dutchess, Onondaga, Orange and Rockland's cents-per-gallon rates end after February 28, 2027, so a later quarter turns the light red until LISTS has the next edition. When a rate changes, change it in its edition's table on LISTS.
- From December 1, 2026, Oswego County and the city of Oswego are both 4%, so an Oswego line at 4% files on the county's row. The AR report's rate can't tell them apart.
- Jurisdiction codes are from New York's Schedule FR (ST-810.10) and Form ST-810. The December 2026 to February 2027 Schedule FR wasn't posted when this version was built, so December's codes are from the latest one that has each row. Seneca's step 5 code isn't on any of them; type it in its Code cell in the December edition's table on LISTS when you have it. Check the codes against the December form when it's posted.
- One edition a quarter works only while New York changes rates on a quarter's first day. If a new edition starts mid-quarter, the light can't tell.
- When the light names something new, like a product type, tax name, exemption or county spelling, add it on LISTS in the first empty row of that table.
- An order with both gas and diesel on one AR line can't be split between step 5's gas and diesel columns. The light names it.

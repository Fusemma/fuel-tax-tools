# New York sales tax workbook

Version 3

The New York sales and use tax return for part-quarterly (monthly) filers, one workbook a quarter. Paste in each month's five reports: AR Sales Taxes By County, the Terse Sales Report, AR Excise Taxes twice (the PPD one and the OTHER one), and the Purchase Report For PPD Sales. It fills the month's ST-809 with Schedule FR and Local Sales By Jurisdiction, the ST-810 with its Calculate step, and the RECAP. At quarter end the QTR tabs add the three months into the ST-810. One light on MAIN reads All clear, or names the first problem and what to do. No macro. Any Excel from 2010 on.

The steps are on MAIN, under the light.

Open:
- Rates are from Publication 718-F. LISTS has two editions: effective September 1, 2026, for September to November 2026, and effective December 1, 2026, for December 2026 to February 2027. C8 on MAIN picks the one for the quarter. From December 1, 2026, Chemung, Oswego outside the city and Seneca are percentage rows on step 5, and Onondaga is on step 4 at 16 cents a gallon. Dutchess, Onondaga, Orange and Rockland's cents-per-gallon rates end after February 28, 2027, so a later quarter turns the light red until LISTS has the next edition. When a rate changes, change it in its edition's table on LISTS.
- Oswego and Ogdensburg go by Ship To City. An AR line in Oswego County with Ship To City OSWEGO files on Oswego (city)'s rows, and one in St. Lawrence County with Ship To City OGDENSBURG on Ogdensburg (city)'s, on step 5 and on the Calculate. Other lines in those counties file on the county's row, unless the rate is the city's own (Oswego's 4% before December 2026). On step 5 from December 1, 2026, and on the Calculate all along, each city is at its county's rate, so the AR report's rate can't tell them apart. Another spelling, like CITY OF OSWEGO, files on the county's row; to file it on the city, add that spelling on LISTS under "Where an AR line files".
- Jurisdiction codes are from New York's Schedule FR (ST-810.10) and Form ST-810. The December 2026 to February 2027 Schedule FR wasn't posted when this version was built, so December's codes are from the latest one that has each row. Seneca's step 5 code isn't on any of them; type it in its Code cell in the December edition's table on LISTS when you have it. Check the codes against the December form when it's posted.
- The Calculate rows are Form ST-810's: Ogdensburg (city) is in, and Corning and Hornell, which the form doesn't have, are out.
- One edition a quarter works only while New York changes rates on a quarter's first day. If a new edition starts mid-quarter, the light can't tell.
- When the light names something new, like a product type, tax name, exemption or county spelling, add it on LISTS in the first empty row of that table.
- An order with both gas and diesel on one AR line can't be split between step 5's gas and diesel columns. The light names it.

# New Mexico QFR builder

Version 4

Turns the NON-EXCISE purchase report for New Mexico into rows for NMED's quarterly fuel report upload template (CTFP-ARCS, Liquids tab). The Upload sheet is in the template's column order. The CHECK sheet shows every report row and what happened to it.

The steps are on HOW TO, beside the Build QFR rows button.

**New version**

Use the new NM QFR Builder.xlsm. Nothing carries over from one quarter to the next. Your version is in small gray type on HOW TO, under the title.

**Defaults**

Each is one line at the top of the macro. Alt F11 opens it.
- NO2ULCNRT counts as clear diesel.
- A dyed import goes up like clear diesel, and CHECK counts its gallons.
- The business partner is the terminal name.
- Ethanol is 10% of an E10 load.
- The ethanol plant's EPA Facility ID is blank, for when the plant isn't known. Filled in, it goes on the ethanol rows.

The business partner's FEIN is always left blank. No line at the top changes that.

Open:
- New Mexico's rule and its staff differ on dyed. The rule exempts it only for vehicles mainly in farm, construction, mining or timber work, on sales that can take a gross receipts tax credit. The FAQ calls dyed exempt through 2028 and names no uses, and staff say to add an "Exempt fuel - Dyed fuel" line after the import. The builder goes by the rule and never writes that line. An exempt line can't go on once the quarter's deadline has passed.
- Other second lines take dyed or clear back off: "Not used for transportation", for fuel that moves no people or goods, like a generator's, and exempt lines for aircraft, locomotives and military tactical vehicles. The builder doesn't write those either.
- Ethanol is a flat share of the E10 load.
- The rule wants gallons at 60 degrees. The builder uses the report's Purchased Gallons as they are.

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
- The ethanol plant's EPA Facility ID is blank. Filled in, it goes on the ethanol rows.

The business partner's FEIN is always left blank. No line at the top changes that.

Open:
- New Mexico has second lines that take gallons back off when the use fits: "Not used for transportation", for fuel that moves no people or goods, like a generator's, and exempt lines for some vehicles. The builder doesn't write them, so a dyed import stays on.
- Ethanol is a flat share of the E10 load. The rule has its own formula for ethanol, with quantities at 60 degrees.

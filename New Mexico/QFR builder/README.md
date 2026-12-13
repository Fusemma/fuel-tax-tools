# New Mexico QFR builder

Version 2

Turns the NON-EXCISE purchase report for New Mexico into rows for NMED's quarterly fuel report upload template (CTFP-ARCS, Liquids tab). The Upload sheet is in the template's column order. The CHECK sheet shows every report row and what happened to it.

The steps are on HOW TO, beside the Build QFR rows button.

**New version**

Use the new NM QFR Builder.xlsm. Nothing carries over from one quarter to the next. Your version is in small gray type on HOW TO, under the title.

**Defaults**

Each is one line at the top of the macro. Alt F11 asks for the code's password.
- NO2ULCNRT counts as clear diesel.
- Dyed loads are left out.
- The business partner is the terminal name.

The business partner's FEIN is always left blank. No line at the top changes that.

Open: New Mexico's clean fuel rule says three kinds of loads get reported, and this doesn't report them right yet:
- Dyed imports are left out. Turning dyed loads on writes every dyed load as exempt, which is too broad.
- Loads lifted at a New Mexico rack and delivered out of state are dropped.
- Loads delivered for sale on tribal lands have no way to be marked.

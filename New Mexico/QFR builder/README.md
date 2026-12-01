# New Mexico QFR builder

Version 2

What it does: an Excel workbook, NM QFR Builder.xlsm, that turns the
NON-EXCISE purchase report for New Mexico into rows for NMED's quarterly
fuel report upload template (CTFP-ARCS, Liquids tab): an Upload sheet in
the template's column order and a CHECK sheet showing every report row and
what happened to it.

Setup: download NM QFR Builder.xlsm and open it. If Excel blocks its
macros, close it, right-click the file, Properties, tick Unblock, OK, and
open it again. The steps are on its HOW TO tab, beside the Build QFR rows
button. Each quarter, paste the report onto Report and press the button,
then paste Upload as values into the template downloaded from CTFP-ARCS.

A new version comes as a new NM QFR Builder.xlsm. Nothing in it carries
over from one quarter to the next, so just use the new one. The version
you have is in small gray type on HOW TO, under the title.

Defaults, each one line to change at the top of the macro (Alt F11 asks
for the code's password): NO2ULCNRT counted as clear diesel, dyed loads
left out, the business partner as the terminal name with FEIN blank.

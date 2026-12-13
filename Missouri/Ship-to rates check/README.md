# Missouri ship-to rates check

Version 1

An Access database that re-matches every ship-to against the DOR's boundary file each quarter. It shows where the use tax rate changed, which ship-tos need fixing, and the ones to look up on the state's map. It keeps the last two quarters. In Ship-tos to fix, a click on a ship-to's 123456/1 copies it.

**Once**

The setup is in mo_rates_notes.txt. After that, everything runs from the MO Rates Check form. Its How to use it panel, at the right, has every step: where to get the DOR's two files each quarter, and what to do with them.

**Where the state data goes**

Each quarter goes in its own file in the data folder, %LOCALAPPDATA%\MO Rates Check, unless you change DataFolder in Settings. It keeps the two newest quarters, so the database stays a few MB and never needs compacting. A load builds Loading.accdb first, so a bad file changes nothing.

To change the How to use it text, change HowToText in the .bas.

Open: how the ship-to list comes isn't settled. Three rules aren't confirmed yet:
- An active, non-exempt ship-to with Tax empty is flagged as no rate set up.
- Tax that matches the sales rate is flagged as the sales rate.
- The list's county is a cross-check, and a different county goes to the map.

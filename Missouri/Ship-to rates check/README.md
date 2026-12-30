# Missouri ship-to rates check

Version 3

An Access database that re-matches every ship-to against the DOR's boundary file each quarter. It shows where the use tax rate changed, which ship-tos need fixing, and the ones to look up on the state's map. It keeps the last two quarters. In Ship-tos to fix, a click on a ship-to's 123456/1 copies it.

It opens on the MO Rates Check form. The How to use it panel, at the right, has every step: where to get the DOR's two files each quarter, and what to do with them.

**New version**

Version 3 checks the same way as Version 2. If you already have Version 2 set up, keep using it. A new copy starts with no ship-tos: load the full list, or every list so far, and type the map codes again. The state's two quarters stay on this PC, so they don't need loading again. If you changed DataFolder in the Settings table, change it in the new copy too. Your version is in small gray type at the bottom left of the form.

**Where the state data goes**

Each quarter goes in its own file in the data folder, %LOCALAPPDATA%\MO Rates Check, unless you change DataFolder in the Settings table. It keeps the two newest quarters, so the database stays a few MB. A bad file changes nothing.

**Which town an address is in**

- Two towns with the same street and house number: the ship-to list's county decides. If that doesn't settle it, the ship-to goes to Look up on the map.
- An address the state doesn't list under the ship-to's city: it goes to Look up on the map, with the code the county has for that street, if there is one. That can be another town's street, so check it.

The How to use it text is HowToText in the database's code. Change it there. Version 1's code is in MORatesCheck Version 1.txt.

Open:
- How the ship-to list comes isn't settled. Three rules aren't confirmed yet:
  - An active, non-exempt ship-to with Tax empty is flagged as no rate set up.
  - Tax that matches the sales rate is flagged as the sales rate.
  - The list's county is a cross-check, and a different county goes to the map.

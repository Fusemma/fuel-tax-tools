# City replace

Version 1

The Mississippi site doesn't take every city we deliver to. This macro changes each city on its list, in the TERSE's Ship To City column, to the closest city the site takes. It changes only a cell that is the whole city name. At the end it says how many rows it changed, city by city.

**To add or take out a city**

The list is near the top of the macro, between "Private Sub TheList()" and "End Sub". One line per city:

    Swap "city on the report", "city the site takes"

To add a city, copy a line and change the two names. To take one out, delete its line. Don't put a ' in front of a line, or Excel skips it.

Open: the list starts empty. The cities go in as they come up.

# City replace

Version 1

What it does: an Excel macro (ReplaceMSCities.bas) for the TERSE. The
Mississippi site doesn't take every city we deliver to, so it changes
each city on its list to the closest city the site does take. It looks
only in the Ship To City column, and only at a cell that is the whole
city name. At the end it says how many rows it changed, city by city.

The list is at the top of the macro, one line per city:
`Swap "city on the report", "city the site takes"`. To add a city, copy
a line and change the two names. To take one out, delete its line.

Open: the list starts empty; the cities go in as they come up.

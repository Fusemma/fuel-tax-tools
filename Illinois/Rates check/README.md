# Illinois rates check

Version 1

What it does: an Excel macro (ILRates.bas) that reads the two machine
readable rate files the Department of Revenue posts (ordmache-current.txt
and ordmacha-current.txt) and shows which rates you watch changed since
the last files loaded: place, county, old rate, new rate, start date.

Setup: in a new workbook, paste all of ILRates.bas into a new module
(Alt F11, Insert, Module, Ctrl A, Ctrl V), save as .xlsm, and follow the
steps at the top of the macro or in
il_rates_notes.txt. Each time the state posts new files, download the top
two links and click Check new rates file, picking both.

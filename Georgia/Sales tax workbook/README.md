# Georgia sales tax workbook

Version 3

The monthly Georgia sales tax returns, off-road and on-road, in one
workbook. You paste in the month's two reports. Every county's rate comes
from the state's own import template, so no rate is typed anywhere. Two
buttons fill the state's import file for each return.

## Once

1. Download GA Sales Tax Workbook.xlsm and keep it in a folder on the PC.
   If Excel blocks its macros, close it, right-click the file,
   Properties, check Unblock, OK, and open it again.
2. On RECAP, type the off-road account number in C15 and the on-road one
   in D15. Save. Make the state's files puts them on each file's Main
   tab.

## Each month

The steps are on the RECAP tab, under the two buttons. The workbook's
READ ME tab has the rest: what each tab is for, the rates and other
numbers, and notes.

The state's ST-3 Excel import template comes from
dor.georgia.gov/sales-use-tax-import, once a quarter. Make the state's
files saves two filled copies of it, like GA ST-3 off-road 2026-09.xls,
and a box shows each copy's lines next to RECAP's. If a box says Nothing
made or Nothing saved, it says why. Nothing half-made is left behind.

A month longer than the gray helper rows (2,500 AR lines, 4,000 TERSE
lines) shows on REVIEW. Copy the last gray helper row down to the
report's last line, and those lines count.

## What it checks

REVIEW flags these, and each line says how it decides. If an AR line was
charged a rate that isn't the state's, it shows the state's rate, and the
return uses the state's. It also flags a county with no state code, a
code with no rate for the month, rates loaded for the wrong quarter, rows
left from another month under the paste, stale orders, untaxed fuel with
no exemption, and gallons or sales that didn't land on a return.

Each month you type the collected A/R GL on RECAP, in D6. Beside it, E6
adds up the AR report's tax. REVIEW flags the two when they're more than
$1.00 apart, and flags D6 left empty or 0 once the reports are pasted.
The A/P GL in D7 stays typed only: Georgia has no purchase report to
pull it from.

An AR line whose tax name says neither OFF ROAD nor ON ROAD still goes on
a return. Its Tax Rate says which: the county's total rate is off-road,
its local part on-road. The order's fuel on the TERSE has to agree: dyed
is off-road, clear diesel or gas on-road. An order with both goes by the
rate. When they agree, the line goes on that return, and the light on
RECAP says how many tax names to fix in the system. When they don't, or
the order isn't on the TERSE, the light goes red and REVIEW names the
line and what each one says. Typing OFF ROAD or ON ROAD in its Tax Name
puts it on that return.

REVIEW also flags a product type that isn't on the LISTS tab, or whose
row there is missing Fuel or Counts in sales; report lines below the gray
helper columns at the right of each tab; gray helper columns gone after a
paste over the whole sheet; and a gray helper cell showing an error, like
#N/A. A check that can't be worked out because a cell it reads shows an
error says so, and the light on RECAP counts it.

## Files

GA Sales Tax Workbook.xlsm is the workbook, with the two buttons, the
3Q26 rates and the system's 40 product types on LISTS already in it. The
state import files folder holds the 3Q26 template.

## College Park, East Point and Hapeville

On the on-road return these three cities go on line 4 as sales tax. That's
how College Park has always been filed. They share one 1% city tax, so
they go together, and College Park's Clayton side goes with them. The
state's bulletin on that tax, Policy Bulletin SUT-2022-01 (August 30,
2022), calls it prepaid local tax, which would be line 6. The dollars due
are the same either way. Ask DOR. If they say line 6, all of them move there
in one change to the workbook.

## Open

The 4Q26 template isn't posted yet, and October's return needs it. One
question for DOR (1-877-423-6711) still stands. The template's off-road motor fuel
tab claims a flat 3% vendor's compensation, and the state takes the
tiered rate. The workbook matches what the state does and leaves that
tab empty.

When a product type shows up that isn't on LISTS, add it there in the
first empty yellow row, then tell whoever keeps this workbook, so the
next copy comes with it.

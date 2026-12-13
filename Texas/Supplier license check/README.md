# Supplier license check

Version 1

For a Texas file that may only hold sellers licensed as a supplier. It reads the state's list of licensed fuels taxpayers, permitted-fuels-taxpayers.csv, which the state updates nightly. Each line whose seller holds no supplier license for that fuel, diesel or gasoline, moves below the lines to keep, under a banner, for you to check and delete. It works on a copy of the sheet, named with SUPPLIERS on the end, so the original isn't changed. The note at the top of SupplierLicenseCheck.bas says where to get the list and what it asks for.

On a file that also goes through the credit rebill matcher, run this one first and delete what it moves down.

**What the colors mean**

- Red: licensed, but not as a supplier of that fuel. A distributor or a permissive supplier lands here.
- Orange: the number isn't on the state's list.
- Gray: no number, or the supplier license is suspended.

The column just past the data says why each line moved. Red and suspended lines list the licenses the seller does hold. Orange says Not on the state's list, and a line with no number says No taxpayer number.

Open: it matches on the 11-digit Texas taxpayer number only, so a column of federal IDs finds nothing. When not one number matches, the message says so. The state's list has no dates: it shows who is licensed today, not when a license started or ended.

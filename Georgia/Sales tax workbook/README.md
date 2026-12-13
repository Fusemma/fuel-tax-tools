# Georgia sales tax workbook

Version 3

The monthly Georgia sales tax returns, off-road and on-road, in one workbook. Paste in the month's two reports. Every county's rate comes from the state's ST-3 import template, so no rate is typed. Make the state's files fills the state's import file for each return.

The steps are on RECAP, under the two buttons. The READ ME tab says what each tab is for, and has the rates and notes.

**Once**

On RECAP, type the off-road account number in C15 and the on-road one in D15. Save. Make the state's files puts them on each file's Main tab.

**When REVIEW names a line**

- A month longer than the gray helper rows (2,500 AR lines, 4,000 TERSE lines) shows on REVIEW. Copy the last gray helper row down to the report's last line, and those lines count.
- An AR line whose tax name says neither OFF ROAD nor ON ROAD still goes on a return, by its rate and the order's fuel on the TERSE. The light on RECAP says how many tax names to fix in the system. When the two disagree, or the order isn't on the TERSE, the light goes red and REVIEW names the line. Typing OFF ROAD or ON ROAD in its Tax Name puts it on that return.
- A product type that isn't on LISTS: add it in the first empty yellow row on LISTS. Then tell whoever keeps this workbook, so the next copy comes with it.

Open:
- The 4Q26 template isn't posted yet, and October's return needs it.
- One question for DOR (1-877-423-6711): the template's off-road motor fuel tab claims a flat 3% vendor's compensation, and the state takes the tiered rate. The workbook matches what the state does and leaves that tab empty.
- College Park, East Point and Hapeville go on the on-road return's line 4 as sales tax, the way College Park has always been filed. College Park's Clayton side goes with them. Policy Bulletin SUT-2022-01 (August 30, 2022) calls their shared 1% city tax prepaid local tax, which would be line 6. The dollars due are the same. Ask DOR. If they say line 6, all of them move there in one change to the workbook.

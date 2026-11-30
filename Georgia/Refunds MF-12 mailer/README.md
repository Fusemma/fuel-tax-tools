# Georgia refunds, the MF-12 mailer

Version 2

An Excel macro for the GA tracking workbook that builds each supplier's
MF-12 packet from Refunds Due and makes an Outlook draft to send it.

## Putting the macros in

The first time:

1. Open the GA tracking workbook and press Alt F11.
2. Paste all of GARefundsReader.bas into a new module (Insert, Module,
   Ctrl A, Ctrl V).
3. Paste all of GARefundsWorker.bas into its own new module the same way.
4. Save the workbook as .xlsm. Save mf12_template.pdf in the same folder.

To update, paste the new copy over the old one the same way: open each
module under Modules, press Ctrl A, and paste the new GARefundsReader.bas
over the reader and the new GARefundsWorker.bas over the worker. The top
lines of each say which one it is.

## The first run

Press Alt F8 and run Refunds1_BuildPackets. It asks for the company's
name and address and the packets folder, once each. Then it puts the HOW TO
tab at the front, with the three buttons and the rest of the steps.

## Every open month at once

Every button works every open month at once: there's no month to pick, and
each month's packets go in that month's folder. An older SETUP tab loses its
Month to work line on the first click. A row with MF-12 Sent filled in and
no packet from this macro counts as sent by hand and is left alone, in every
month.

## ENTRY and Mark filed

Mark filed asks Yes or No once for each month on ENTRY, so one month can be
filed today and another later. A supplier whose MF-12 comes back after the
rest of its month went in shows on ENTRY as a later filing of its own.

Keyed x's the older version kept on its hidden Keyed marks tab go back
beside their loads as each load shows on ENTRY. The tab is deleted once
they're all back.

## The Omit x

To leave a supplier's MF-12 packet out, type x in the Omit column beside it
on CHECK. It gets no draft, stays off ENTRY and is never marked filed until
you clear the x; the next click brings it back. The x stays while the
packet's rows are open on Refunds Due, even through a click where something
else holds the packet.

## The three tabs

Each refund sits on one of three tabs, all with your Refunds Due columns,
and moves along as it goes.

Refunds Due holds what's not filed yet.

Refunds Filed holds what's filed and waiting on Georgia. Mark filed moves a
month's rows here when you say Yes, and a row on Refunds Due with a Filed
Date typed in moves here on the next click.

Refunds Received holds what's paid. Type the Refund Receive Date on Refunds
Filed (or Refunds Due), and the next click moves the row here.

Refunds Filed is made the first time a row needs it, right after Refunds
Due, with Refunds Due's header row. Rows you'd already filed move there on
the first click. A row that's already on the next tab just comes off, so
nothing is doubled. A tab that won't take a row (protected, say), or that
can't be made because the workbook is protected, leaves the row where it
is with a line on CHECK.

## What's open

Nothing right now.

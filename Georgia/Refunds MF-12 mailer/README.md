# Georgia refunds, the MF-12 mailer

Version 5

An Excel workbook, GA Refunds Tracking.xlsm, that is a blank GA tracking
workbook with its macro already in it. It builds each supplier's MF-12
packet from Refunds Due, makes an Outlook draft to send it, and fills in
each filing's MFD-33.

## Setup

Once: download GA Refunds Tracking.xlsm, mf12_template.pdf and
mfd33_template.pdf into the same folder, and open it. If the buttons do
nothing (Excel blocked its macros), close it, right-click the file,
Properties, tick Unblock, OK, and open it again. HOW TO says so too, beside
the version. Then copy your Refunds Due list and paste it into Refunds
Due, under its headers on row 4. Paste your suppliers into Corp License
Number the same way, under its headers on row 1, each column under its own
header: Corp, License Number, Contact name, Email address, Group Email
Address, Additional Email, Short Name and NET. Any you don't have can stay
blank. Then save the workbook.

Every tab comes drawn, empty, with its headers: HOW TO, Refunds Due,
Refunds Filed, Refunds Received, Corp License Number, SETUP, ENTRY and
CHECK. So refunds you've already been paid can go in before the first
click: paste them onto Refunds Received, under its headers on row 1. They
stay there as you pasted them.

It opens on HOW TO, with its buttons, the steps beside them and the
version in small gray type under the title.

## A new version

A new version comes as a new GA Refunds Tracking.xlsm. To update, download
the new version, save it beside the templates, open it and click Bring
over my old workbook, then pick your old one. It copies in your Refunds
Due, Refunds Filed, Refunds Received and Corp License Number, your SETUP
answers and refund types, and your x's in Omit on CHECK and Keyed on
ENTRY. Your old workbook isn't changed. Then click Build packets.

Before it copies anything, it saves a backup of the new workbook in Backups
in the packets folder your old one uses, so Undo last click can take the
Bring over back. If no backup could be saved, its last box says so.

## The buttons

Four big ones, in the order a month goes: Build packets, Make drafts, Add
notarized MF-12 and Mark filed. Under them, two smaller ones for now and
then: Undo last click and Bring over my old workbook.

## The first run

Click Build packets on HOW TO. It asks for the company's name and address
for the MF-12, its license number, FEIN, phone, trade name and mailing
address for the MFD-33, and the packets folder, once each, and puts them
on SETUP. The trade name and mailing address can be left blank.

If the packets folder is moved or renamed later, the next click stops
before it makes anything and asks where it is now; Undo last click does
too. Pick the folder that holds the month folders, like 2026-08 August. A
folder with none in it is turned down, and Cancel changes nothing.

## Every open month at once

Every button works every open month at once: there's no month to pick, and
each month's packets go in that month's folder. A row with MF-12 Sent
filled in and no packet from this macro counts as sent by hand and is left
alone, in every month.

## A notarized MF-12 comes back

Step 5 on HOW TO: click Add notarized MF-12 and pick the scan. It asks
which packet it's for, and which MF-12 when the packet has more than one,
copies the scan into the packet's folder with NOTARIZED in its name, then
does what Build packets does. A long list of packets comes in pages: type
more to see the next ones. It asks everything before it changes anything,
so Cancel at any question changes nothing. Your scan stays where it was,
and a file already in the folder is never written over.

Saving the scan into the packet's folder yourself, with NOTARIZED at the
end of its name, still works: the next click sees it.

A packet goes on ENTRY only once every MF-12 in it is back notarized and up
to date.

If its rows change after a copy came back, the packet is held off ENTRY and
CHECK says to move the old MF-12 and its notarized copy out of the folder.
No fresh MF-12 is made while the notarized copy is still there. Once both
are out, Build packets makes a fresh one. Its email went before, so Make
drafts won't send it: CHECK says to send it by hand, with the MF-12 and the
invoices from the packet's folder attached. Your x's in Keyed wait while
it's held and come back with it.

## ENTRY and Mark filed

Mark filed asks Yes or No once for each month on ENTRY, so one month can be
filed today and another later. Enter is No, so a stray Enter files nothing.
A supplier whose MF-12 comes back after the rest of its month went in
shows on ENTRY as a later filing of its own.

## Saving, backups and Undo

Every click saves the workbook when it's done, also a click that stops
partway. Before a click changes anything, a copy of the workbook goes in
Backups in the packets folder, named for the button and the time. The
newest 30 are kept.

Undo last click puts every tab back the way it was before your last click,
from that copy. It asks first, and Enter is No. Click it again to go one
more click back. It uses only this workbook's own backups, even when
another workbook uses the same packets folder. Files the macro saved
(MF-12s, MFD-33s, invoices filed from INBOX, notarized copies Add notarized
MF-12 filed) and Outlook drafts it made stay as they are. If a notarized
copy went to the wrong packet, move it out of that folder by hand.

## The locks

HOW TO, CHECK, ENTRY and SETUP are locked, so nothing on them gets typed
over by mistake. The cells you type in stay open: Omit on CHECK, Keyed on
ENTRY, and SETUP's answers and refund type lines. ENTRY can still be
selected and copied.

The tabs themselves are locked too: none can be added, deleted, renamed,
moved, hidden or unhidden. Refunds Due, Refunds Filed, Refunds Received and
Corp License Number stay open for your pastes.

Each click takes the locks off while it works and puts them back when it's
done, also after a Cancel or a click that stops partway. None of them has a
password: Review, Unprotect Sheet or Unprotect Workbook takes one off by
hand, and the next click puts it back.

## The MFD-33

Build packets fills in the state's MFD-33 for each filing on ENTRY (a
month and refund type), the way it fills in the MF-12s. It goes in that
month's MFD-33 folder, named like Licensed MFD-33 August 2026.pdf; a later
filing's name adds the day the rest of its month went in. It has the
company from SETUP, the month as the claim period, Excise Tax ticked, a
line per fuel with its gallons and tax as ENTRY adds them up, and the
reasons line from SETUP. Print it, fill in the Date of Claim, sign it and
have it notarized, then upload it with the filing as ENTRY's banner says.

If a filing changes after its MFD-33 is made (another MF-12 comes back, say),
the next Build packets puts (out of date) on the old one's name and makes a
fresh one. CHECK lists the rename. A file the macro didn't make is never
touched.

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

Only a real date moves a row. Something else in Filed Date or Refund
Receive Date, like x, ? or pending, leaves the row where it is, with a line
on CHECK.

If Refunds Filed or Refunds Received is ever deleted, it's made again the
first time a row needs it, right after Refunds Due, with Refunds Due's
header row. A row that's already on the next tab just comes off, so nothing
is doubled. A tab that won't take a row (protected, say), or that can't be
made because you've locked the workbook with a password of your own, leaves
the row where it is with a line on CHECK.

## What's open

Nothing right now.

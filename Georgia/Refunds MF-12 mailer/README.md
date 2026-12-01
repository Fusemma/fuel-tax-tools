# Georgia refunds, the MF-12 mailer

Version 3

An Excel workbook, GA Refunds Tracking.xlsm, that is a blank GA tracking
workbook with its macro already in it. It builds each supplier's MF-12
packet from Refunds Due and makes an Outlook draft to send it.

## Setup

Once: download GA Refunds Tracking.xlsm and mf12_template.pdf into the
same folder, and open it. If Excel blocks its macros, close it, right-click
the file, Properties, tick Unblock, OK, and open it again. Then copy your
Refunds Due list and paste it into Refunds Due, under its headers on row 4.
Paste your suppliers into Corp License Number the same way, under its
headers on row 1, each column under its own header: Corp, License Number,
Contact name, Email address, Group Email Address, Additional Email, Short
Name and NET. Any you don't have can stay blank. Then save the workbook.

It opens on HOW TO, with the three buttons, the steps beside them and the
version in small gray type under the title.

A new version comes as a new GA Refunds Tracking.xlsm. Nothing carries
over from the old one, so download the new version and paste your lists
into it the same way.

## The first run

Click Build packets on HOW TO. It asks for the company's name and address
and the packets folder, once each, then makes SETUP, CHECK and ENTRY.

## Every open month at once

Every button works every open month at once: there's no month to pick, and
each month's packets go in that month's folder. A row with MF-12 Sent
filled in and no packet from this macro counts as sent by hand and is left
alone, in every month.

## ENTRY and Mark filed

Mark filed asks Yes or No once for each month on ENTRY, so one month can be
filed today and another later. A supplier whose MF-12 comes back after the
rest of its month went in shows on ENTRY as a later filing of its own.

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

# Credit rebill matcher

Version 1

Texas rejects negative lines. This macro finds the credits and rebills that net to zero on the same BOL and moves them out of the order list. The lines to upload stay at the top. It works on a copy of the sheet, named with MATCHED on the end, so the original isn't changed. The note at the top of CreditRebillMatcher.bas says what it asks for.

On a file that also goes through the supplier license check, run that one first.

**What the colors mean**

- Each matched group gets its own color and moves below the upload lines, under a banner. Check them, then delete them.
- Red: a credit with no matching rebill. It moves below the upload lines too, under its own banner. It may mean amending a prior return.
- Gray: a line with no BOL or no gallons. Check it by hand. Lines at the very bottom of the list with no BOL, or a total, are cut from the copy instead.

On each BOL it tries, in order:

1. The whole BOL, if it nets to zero.
2. One credit against one rebill of the same size.
3. One credit against several rebills, or one rebill against several credits.
4. Whatever is left, if it nets to zero.

Open: a BOL with more than 20 lines to try is left for you to check by hand. The message at the end can count it more than once.

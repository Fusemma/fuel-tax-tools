# NY upload builder

Version 2

Turns New York PBT schedule exports from Crystal into one Web File upload file. Pick one export, or the A and B exports of a schedule together. It does the three Notepad steps for you: each comma in the data becomes a space, 999999999 becomes nine spaces when it fills a whole field, and each * becomes a comma. It saves "<name> upload.txt" next to the first file you picked, and never changes the files you pick.

Nothing pops up. The CHECK sheet opens with one line: green when it's good to go, red when something needs a look. Red lists only the lines to look at, or says why nothing was saved. Every line, and what changed in it, is folded away under the + on the left.

The steps are on HOW TO, beside the Build upload file button.

**New version**

Use the new NY Upload Builder.xlsm. Nothing carries over from one run to the next. Your version is in small gray type on HOW TO, under the title.

**Defaults**

Each is one line at the top of the macro. Alt F11 asks for the code's password.
- The dummy FEINs it turns to spaces.
- What a comma becomes.
- The upload file is a .txt. Web File takes it the same as a .csv, and it opens in Notepad instead of Excel.
- A file whose first line has fewer than four * counts as already clean, so its commas stay.

Also in this folder: New York upload rules.txt (what Web File takes, in the state's own words) and Crystal Reports.txt (the versions and the export box).

Open: whether Web File refuses 999999999 as an EIN, and why nine spaces gets through. New York's own papers don't say either.

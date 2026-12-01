# Fuel tax tools

Excel macros, workbooks and Word templates for state fuel and sales tax
work. One folder per state. A tool for several states sits under
Streamlined states, and tools not tied to a state sit under General. Each
tool's folder has a README: what it does, how to set it up, what's still
open.

To get a file: click its name below. For a workbook or Word file, click
the download button at the top right of the file. An .xlsm workbook has
its macro in it already, so download it and use it. A .bas file is a macro:
click the copy button at the top right of the file (GitHub calls it Copy
raw file), then open the workbook, press Alt F11, click Insert, Module,
and press Ctrl A, then Ctrl V to paste it in. To update a macro, open its
module under Modules, press Ctrl A, and paste the new copy over it, so
there's only ever one copy. The Georgia refunds mailer comes as two .bas
files, GARefundsReader.bas and GARefundsWorker.bas; paste each into its
own module.

Version is the number each tool shows: the first line of its macro, a
small gray line on the tab a workbook opens on, and under the title of
its README. If the one you have is lower than the one here, there's a
newer copy to get.

| State | Tool | Version | What it does | Download |
|---|---|---|---|---|
| Alabama | [Rates check](Alabama/Rates%20check/) | 2 | Shows which local rates changed going into this month and next, from the state's taxrates.csv. | [AL Rates Check.xlsm](Alabama/Rates%20check/AL%20Rates%20Check.xlsm) |
| California | [Rates check](California/Rates%20check/) | 2 | Shows what changed in city and county rates, from the CDTFA's quarterly rates file. | [CA Rates Check.xlsm](California/Rates%20check/CA%20Rates%20Check.xlsm) |
| Federal | [Forms templates](Federal/Forms%20templates/) | 1 | Word templates for the 637 notification certificate, the excise exemption certificate, and the written explanation that goes with a Form 843 claim. | [Notification Certificate - TEMPLATE.docx](Federal/Forms%20templates/Notification%20Certificate%20-%20TEMPLATE.docx), [Exemption Certificate - TEMPLATE.docx](Federal/Forms%20templates/Exemption%20Certificate%20-%20TEMPLATE.docx), [Form 843 Explanation - TEMPLATE.docx](Federal/Forms%20templates/Form%20843%20Explanation%20-%20TEMPLATE.docx) |
| Georgia | [Refunds MF-12 mailer](Georgia/Refunds%20MF-12%20mailer/) | 2 | Works the running list of GA refunds: files the invoices into packets, fills each supplier's MF-12, makes the Outlook drafts, and follows each refund until it's paid. | [GARefundsReader.bas](Georgia/Refunds%20MF-12%20mailer/GARefundsReader.bas), [GARefundsWorker.bas](Georgia/Refunds%20MF-12%20mailer/GARefundsWorker.bas), [mf12_template.pdf](Georgia/Refunds%20MF-12%20mailer/mf12_template.pdf) |
| Georgia | [Sales tax workbook](Georgia/Sales%20tax%20workbook/) | 3 | The monthly sales tax returns; paste the reports in, rates come from the state's template, and a button makes both upload files. | [GA Sales Tax Workbook.xlsm](Georgia/Sales%20tax%20workbook/GA%20Sales%20Tax%20Workbook.xlsm) |
| Illinois | [Rates check](Illinois/Rates%20check/) | 2 | Shows which rates changed since the last machine-readable files you loaded. | [IL Rates Check.xlsm](Illinois/Rates%20check/IL%20Rates%20Check.xlsm) |
| Indiana | [Freight on exempt diesel](Indiana/Freight%20on%20exempt%20diesel/) |  | What Indiana has written on sales tax on freight billed with exempt diesel, both ways, and how refunds work. Also a reply to a customer who asks. | [Indiana freight on exempt diesel.docx](Indiana/Freight%20on%20exempt%20diesel/Indiana%20freight%20on%20exempt%20diesel.docx), [README.md](Indiana/Freight%20on%20exempt%20diesel/README.md), [Customer email drafts.md](Indiana/Freight%20on%20exempt%20diesel/Customer%20email%20drafts.md) |
| Missouri | [Sales tax workbook](Missouri/Sales%20tax%20workbook/) | 1 | The quarterly use tax worksheet; paste the month's two reports in and RECAP adds up the month and the quarter by county and rate. | [MO Use Tax Workbook - BLANK.xlsx](Missouri/Sales%20tax%20workbook/MO%20Use%20Tax%20Workbook%20-%20BLANK.xlsx) |
| Missouri | [Ship-to rates check](Missouri/Ship-to%20rates%20check/) | 1 | An Access database that re-matches every ship-to against the DOR's boundary file each quarter. | [MORatesCheck.bas](Missouri/Ship-to%20rates%20check/MORatesCheck.bas) |
| Nebraska | [Streamlined rates check](Streamlined%20states/Rates%20check/) | 2 | Shows what changed in the state's rates since its last Streamlined file. | [SST Rates Check NE.xlsm](Streamlined%20states/Rates%20check/SST%20Rates%20Check%20NE.xlsm) |
| New Mexico | [QFR builder](New%20Mexico/QFR%20builder/) | 2 | Turns the non-excise purchase report into rows for NMED's quarterly fuel report upload. | [NM QFR Builder.xlsm](New%20Mexico/QFR%20builder/NM%20QFR%20Builder.xlsm) |
| New York | [Sales tax workbook](New%20York/Sales%20tax%20workbook/) | 2 | The monthly ST-809 with Schedule FR and the ST-810; paste the month's five reports in and it fills each return line and the recap, with one status light. | [NY Sales Tax Workbook - BLANK.xlsx](New%20York/Sales%20tax%20workbook/NY%20Sales%20Tax%20Workbook%20-%20BLANK.xlsx) |
| New York | [Upload builder](New%20York/Upload%20builder/) | 2 | Turns PBT schedule exports into one Web File upload file. | [NY Upload Builder.xlsm](New%20York/Upload%20builder/NY%20Upload%20Builder.xlsm) |
| Ohio | [PAT recap](Ohio/PAT%20recap/) | 3 | The quarterly Petroleum Activity Tax recap: three month tabs add up to the quarter return and its EFT amount, with one status light, and buttons to add a row or take out the empty ones. | [OH PAT Recap.xlsm](Ohio/PAT%20recap/OH%20PAT%20Recap.xlsm) |
| Ohio | [Streamlined rates check](Streamlined%20states/Rates%20check/) | 2 | Shows what changed in the state's rates since its last Streamlined file. | [SST Rates Check OH.xlsm](Streamlined%20states/Rates%20check/SST%20Rates%20Check%20OH.xlsm) |
| Oklahoma | [Streamlined rates check](Streamlined%20states/Rates%20check/) | 2 | Shows what changed in the state's rates since its last Streamlined file. | [SST Rates Check OK.xlsm](Streamlined%20states/Rates%20check/SST%20Rates%20Check%20OK.xlsm) |
| Texas | [Credit rebill matcher](Texas/Credit%20rebill%20matcher/) | 1 | Pulls credits and rebills that net to zero out of the order list so the rest can be uploaded, and flags credits with no rebill. | [CreditRebillMatcher.bas](Texas/Credit%20rebill%20matcher/CreditRebillMatcher.bas) |
| Texas | [Supplier license check](Texas/Supplier%20license%20check/) | 1 | Moves out every line whose seller isn't licensed as a supplier of that fuel, from the state's list of licensed fuels taxpayers. | [SupplierLicenseCheck.bas](Texas/Supplier%20license%20check/SupplierLicenseCheck.bas) |
| Virginia | [ST-1 worksheet](Virginia/ST-1%20worksheet/) | 2 | The monthly ST-1 sales and use tax return: paste the TERSE and AR reports once each, and it fills in the ST-1, ST-1R and ST-1B, lists the ST-1A lines for the eForms site, and checks itself with one status light. | [VA ST-1 Worksheet - BLANK.xlsx](Virginia/ST-1%20worksheet/VA%20ST-1%20Worksheet%20-%20BLANK.xlsx) |
| Washington | [Streamlined rates check](Streamlined%20states/Rates%20check/) | 2 | Shows what changed in the state's rates since its last Streamlined file. | [SST Rates Check WA.xlsm](Streamlined%20states/Rates%20check/SST%20Rates%20Check%20WA.xlsm) |
| General | [Dyed waivers](General/Dyed%20waivers/) | 1 | Shows where every state stands on dyed diesel on the road as of Nov 3, 2026, and whether each order is in effect today. | [Dyed Waivers.xlsx](General/Dyed%20waivers/Dyed%20Waivers.xlsx) |
| General | [File reorg](General/File%20reorg/) | 1 | Writes a shared drive's folder tree to a text file, names only. | [ListShareFolders.bas](General/File%20reorg/ListShareFolders.bas) |
| General | [GL sort](General/GL%20sort/) | 1 | Sorts and totals the month-end AP and AR general ledger. | [GLSort.bas](General/GL%20sort/GLSort.bas) |
| General | [Sales tax recon](General/Sales%20tax%20recon/) | 1 | Reconciles the TERSE report against the AR sales report and shows only what disagrees. | [SalesTaxRecon.bas](General/Sales%20tax%20recon/SalesTaxRecon.bas) |
| General | [State info](General/State%20info/) | 1 | One workbook for every state's returns, licenses, rates and contacts, one state per page. | [State Info.xlsx](General/State%20info/State%20Info.xlsx) |
| General | [Work tracker](General/Work%20tracker/) | 2 | One list of everything you track, each added as one plain line. | [Work Tracker.xlsm](General/Work%20tracker/Work%20Tracker.xlsm) |

# AP dispute emails

Version 1

Writes the email that asks a supplier to correct an invoice, and opens it in Outlook as a draft. Fill in the supplier, the invoice number and a line for each tax that's wrong, then press Open the draft. The email shows at the right as you type. You read the draft and send it yourself. The workbook never sends anything.

- **Dispute** is the tab you work on. Each tax gets its name, its amount and a problem from the list: missing, shouldn't be there (plain, exempt, or you remit it yourself), wrong rate, wrong jurisdiction, charged on an exempt product, or duplicated. The load reference, the notes and the exemption certificate line show in the email only when you use them. Clear the form empties it for the next one.
- **Suppliers** holds each supplier's name and email, and fills in To. A supplier with no email still gets a draft.
- **Log** gets a row for each draft you open, with the day, the supplier, the invoice, the load reference and the taxes. It can't tell whether you sent it. Save the workbook to keep the row.
- **Wording** has the fixed words of the email. Change one in yellow and every email after it changes. Your company's name and abbreviation go at the top, once, and the empty yellow rows under the problems take new ones.

Open:
- The certificate tick only adds the words. Attach the certificate yourself.
- It needs the classic Outlook. The new Outlook can't take a draft from Excel.
- A new version comes as a new workbook. Copy your suppliers, your log and your wording over.

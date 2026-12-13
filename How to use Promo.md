# How to use Promo

**What it does:** You send a promotion to a customer list. Promo checks your sales/POS export and tells you which of those customers came back to claim it. You get one Excel file with every customer's name, contact number, and **Claimed: Yes / No / Check**.

Your files never leave your computer, and Promo never changes or deletes your original files.

## What you need each week

| File | Format | Must include |
|---|---|---|
| 1. Customer list (who got the promo) | Excel (.xlsx / .xls) or .csv, data on the **first sheet** | Customer name column and contact number column |
| 2. Sales / POS export | Excel (.xlsx / .xls) or .csv, data on the **first sheet** | Customer contact number, sale date. Receipt no. is optional |

Tips:
- In your POS, export sales for **at least the promotion dates**. Extra dates are fine because Promo ignores them.
- Phone formats don't need cleaning. `012-345 6789`, `+60 12 345 6789`, `60123456789` and `123456789` (leading zero lost) all match each other.
- Title rows above the headers are fine. Promo finds the header row itself.

## Weekly steps (about 2 minutes)

1. Open the **Promo** folder and double-click **Promo.html**. It opens in your web browser.
2. **Step 1:** type the promotion name, then the **Start date** and **End date**. Both dates count.
3. **Step 2:** click the box and choose your **customer list**. Check that the two dropdowns show the right columns (name, contact number).
4. **Step 3:** click the box and choose your **sales export**. Check the contact number, sale date and receipt columns.
   - **What counts as a claim?** Leave it on *Any purchase during the promotion period*, or choose *Only purchases where a column contains…* and type the promo code or product (for example `XMAS20` or `Vitamin C`).
5. **Step 4:** click **Check who claimed**. Review the totals and anything in the yellow *Please review* box.
6. Click **Download Excel report**. The file saves to your Downloads folder as `Promo_<promo name>_Claim_Report_DD-MM-YYYY.xlsx`.

## What's in the Excel report

| Sheet | What it shows |
|---|---|
| **Summary** | Customers sent, Claimed, Not claimed, Check, claim rate. These are live formulas from the Customers sheet, plus a "Totals reconcile? OK" check |
| **Customers** | One row per customer in your original order: name, contact number (as you typed it), **Claimed Promotion**, first claim date, number of visits, receipt no., note |
| **Buyers Not On List** | People who bought during the promo period but weren't on your list (walk-ins or new customers). These are **not** counted as claims |
| **Data Issues** | Rows Promo could not handle safely, with the Excel row number so you can fix them |

## What "Check" means (Promo does not guess)

A customer is marked **Check** instead of Yes/No when:
- their phone number is missing, too short, or damaged by Excel (shown as `6.01E+10`), or
- they have a sale in the export whose date can't be read (for example "TBC").

Other cases are flagged in the Note column but still counted:
- **Same phone on two rows:** both rows are kept and both are flagged. Confirm whether it's a duplicate.
- **Name missing:** the row is kept and matched by phone.

Fix these in your source file and run Promo again if you want them settled.

## Good to know

- Text dates are read as **DD/MM/YYYY** (Malaysia format). Real Excel dates are always read correctly.
- If a customer has two numbers in one cell (`019-111 2222 / 03-7788 9900`), either number counts.
- Keep the `lib` folder next to `Promo.html`. The app needs it to work offline.

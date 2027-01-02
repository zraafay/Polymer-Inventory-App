# Polymer Inventory App

Stock, purchases, sales, returns, duty and freight, party credit, bank accounts, expenses and
profit & loss for a plastic granules trading business. It runs on your own computer; data stays in `inventory.db`.

Files in this folder: `app.py`, `requirements.txt`, `.streamlit/config.toml` (display settings),
`Start Inventory App.bat` (Windows), `Start Inventory App.command` (macOS). The app
creates `inventory.db` and `backups/` here.

## First-time setup

Install Python 3.10 or newer (on Windows tick "Add Python to PATH"). Then open a terminal
in this folder. Installing the packages needs an internet connection once; running the app does not.

Windows (PowerShell). Keep the `.\` at the start of the second line. If `python` is not
recognised, use `py` in the first line:

    python -m venv .venv
    .\.venv\Scripts\python -m pip install -r requirements.txt

macOS:

    python3 -m venv .venv
    .venv/bin/python -m pip install -r requirements.txt
    chmod +x "Start Inventory App.command"

## Starting the app

Double-click `Start Inventory App.bat` (Windows) or `Start Inventory App.command` (macOS). The launcher
moves to its own folder, uses the Python in `.venv` if there is one (otherwise the computer's Python),
prints the local and Wi-Fi addresses and starts Streamlit on port 8501. The app opens in your browser at
http://localhost:8501. Close the black window to stop it. Do not start it twice: the second copy finds
port 8501 already in use.

To start it by hand from this folder (Windows; on macOS use `.venv/bin/python`):

    .\.venv\Scripts\python app.py --urls
    .\.venv\Scripts\python -m streamlit run app.py --server.address 0.0.0.0 --server.port 8501

To keep other devices out, use `--server.address 127.0.0.1` instead. Leaving the option out does **not**
restrict the app to this computer.

## One-click shortcut: Windows

The launcher is `Start Inventory App.bat`; you do not need to write one. Finish **First-time setup** first.

1. In File Explorer open the app folder.
2. Right-click `Start Inventory App.bat`. On Windows 11 choose **Show more options** first. Then choose
   **Send to > Desktop (create shortcut)**.
3. On the Desktop, right-click the new shortcut and choose **Properties**, then the **Shortcut** tab.
4. **Target** should be the full path of the `.bat` file, in quotes, for example
   `"C:\Inventory\Start Inventory App.bat"`.
5. **Start in** should be the app folder, for example `C:\Inventory`.
6. Optional icon: put your own `.ico` file in the app folder, press **Change Icon > Browse** and pick it.
7. Press **OK**, rename the shortcut if you like, and double-click it.

If you move the app folder, make the shortcut again. `.venv` also has to be recreated after a move:
delete it and repeat First-time setup.

**Conda instead of `.venv` (optional).** Install the packages into your environment with
`python -m pip install -r requirements.txt`. Then save this in the app folder as `Start with Conda.bat`
and make the shortcut to it. Change `inventory` to your environment's name and the path to where Conda is
installed. The launcher uses `.venv` first, so this only applies when there is no `.venv` folder.

    @echo off
    call "%USERPROFILE%\miniconda3\condabin\conda.bat" activate inventory
    call "%~dp0Start Inventory App.bat"

## One-click shortcut: macOS

The launcher is `Start Inventory App.command`; you do not need to write one. Finish **First-time setup**
first, including the `chmod +x` line (needed once).

1. In Finder open the app folder.
2. Right-click `Start Inventory App.command` and choose **Make Alias**.
3. Drag the alias to the Desktop and rename it if you like, for example `Inventory App`.
4. Double-click it. A Terminal window opens and runs the app; closing that window (and confirming) stops it.

Optional icon: copy a picture, select the alias, press **Cmd+I**, click the small icon at the top and paste.

**In the Applications folder (optional).** If you want a real app there instead of an alias, open **Script
Editor**, choose **File > New** and paste the line below with your folder's real path (drag the folder onto
a Terminal window to see it):

    do shell script "open " & quoted form of "/Users/yourname/Inventory/Start Inventory App.command"

Choose **File > Save**, set **File Format** to **Application**, name it `Inventory App` and save it to
Applications.

**Conda instead of `.venv` (optional).** Save this in the app folder as `Start with Conda.command`, with
your own Conda path and environment name, run `chmod +x "Start with Conda.command"`, and make the alias to
it. It only applies when there is no `.venv` folder.

    #!/bin/bash
    source "$HOME/miniconda3/etc/profile.d/conda.sh"
    conda activate inventory
    exec /bin/bash "$(dirname "$0")/Start Inventory App.command"

**First run and permissions.** macOS may block a downloaded script or app. Try to open it once, then go to
**System Settings > Privacy & Security**, scroll to **Security** and press **Open Anyway**. On macOS
Sequoia (15) and later, right-click > Open no longer gets past this. macOS may also ask to let Terminal or
the app reach the folder or accept network connections; allow it for your own app.

### Opening it on a phone or another computer

The black window shows two addresses. Use the `http://192.168.x.x:8501` (or `10.x.x.x`) one on any
device on the same Wi-Fi. The computer running the app must stay on.

- **Trusted local Wi-Fi only. There is no HTTPS/TLS encryption**, so data (including the PIN you type)
  crosses the network unprotected. Never expose the app to the public internet (no port forwarding,
  tunnels or public hosting) and do not use it on public or guest Wi-Fi.
- **The PIN lock is off until you turn it on.** Set one before you share the address. Without it, anyone
  on that Wi-Fi can view, edit and void records and download everything.
- Windows may ask to allow Python through the firewall. Allow **Private networks** only.
- The address can change after a router restart; check the black window.
- On a phone, the **Cards** view is easier to read than tables.
- **Bank Accounts tables:** the account list and the account ledger are each a single table with `Balance`
  as the last column. Secondary details (type, dates, notes; in the ledger the account, details, method
  and number) are small lines under the account or entry name; **Full** adds more of them. An overdrawn
  balance is red. On a very narrow phone the table scrolls sideways and `Balance` stays in view. These two
  tables have no column sorting, search or CSV download; use the Excel export instead.

## Appearance
Choose it in the sidebar under **Appearance**.

- **Same as System** is the default: Light or Dark, following each device's own setting.
- **Light** and **Dark**.
- Extra dark themes: **Royal Purple** (the purple theme), **Graphite Amber**, **Nordic Ledger**,
  **Forest / Emerald**.
- Extra light themes: **Warm Newsprint**, **Mint Lab**, **Cool Slate**.

The extra themes have their own fonts (only ones already on the device), button styles and green / red
marks with arrows for profit, loss and ledger movements. Their fonts do not reach the text inside the
standard grid tables. The choice is saved in the `settings` table of `inventory.db`, so it survives
restarts. It is one shared setting: changing it on one device changes the others on their next click.
A choice saved under an older name still opens: Muted Amethyst / Plum Slate as Royal Purple, Warm Amber as
Graphite Amber, Midnight Blue as Nordic Ledger, and Paper / Sepia as Warm Newsprint.

## The Inventory page
Its tables show every row at once. The stock table lists lots that still have stock (turn on **Show sold-out
lots** for the rest). Base rate, Duty, Freight and Transport are under **View Cost Breakdown**.

## Suggested order for a new business

1. Parties & Credit Ledgers: add suppliers and customers.
2. Bank Accounts: add each account with its balance today (the date defaults to today).
3. Inventory & Worth: add each polymer, with opening stock if you have it.
4. Entries Hub: record purchases, sales, payments and expenses.

## How the figures work

### Stock and lot costing
- Weight = bags x kg per bag (25 kg unless changed). Prices are per kg. Stock is tracked in kg.
- USD/AED purchases: PKR rate per kg = foreign rate x exchange rate. The rate must be above zero.
- Every purchase line is a **lot** with its own landed cost per kg:
  (goods + its duty, freight and transport) / its kg. A sale or wastage takes bags from the lot you
  choose, at that lot's cost. A sale can draw on several lots.
- **Opening Stock** (brought-forward stock): under **Inventory & Worth > Add Polymer / Opening Stock**, pick
  an existing polymer or **+ New Polymer** and leave **Payment Method** on **Opening Stock**. The supplier and
  the rate per kg are required (the Supplier list offers **Local**, **Import** or a named supplier; Local and Import create no party and no ledger); put any duty or freight into the rate. It adds sellable stock and nothing else:
  no payment, no bank or cash entry, nothing on the supplier's ledger, no returns or charges. It is listed
  under Purchase History as Opening Stock, so it also counts in the "Purchases, goods" totals. After
  recording it, do not go back to an older `app.py`, which could turn it into a purchase you owe for.
- Entries made before lots existed keep their weighted-average cost; editing one asks for a source.
- Editing, voiding or back-dating replays that polymer from the start. A change that would leave
  stock below zero at any date is refused.

### Containers and local purchases
- **Buy Polymer** records either a **Container** (you type its ID, which must be unique among active
  containers) or a **Local Purchase** (numbered LP-1, LP-2, ...). Both take several polymer lines with
  one currency and FX rate.
- **Duty, Freight and Transport** belong to the whole container or local purchase and are split over
  its lines by weight (kg). Each must name the Cash, bank or wallet account that paid it. They are part
  of stock cost and are not added to what you owe the supplier. Old charges saved with no account still
  count on the supplier's balance until you edit them and choose one.
- **One line of a multi-line container or local purchase cannot be voided**, because its share of the
  charges would move onto the other lines. Void the whole container / purchase and enter it again.

### Containers in transit
A new **Container** waits under **Pending / In-Transit Containers** and is not sellable stock until you
**Clear to Warehouse** (the whole container). The **Clearance Date** cannot be in the future or before the
Purchase Date. Stock arrives on that date; payments and supplier balances stay on their original dates. Net
worth counts these goods separately as **Goods in transit**. Containers entered before this change are
treated as cleared on their purchase date. Local Purchases enter stock at once. The Full Summary Workbook
lists uncleared containers on `Pending_Containers`, not on `Inventory`. Do not go back to an older `app.py`
afterwards: it would count containers still in transit as stock.

### Returns
- **Sales Return** (credit note SR-n): bags go back into the exact lot they were sold from.
- **Purchase Return** (note PR-n): bags leave one lot and the supplier's balance drops by their goods
  price. Duty, freight and transport on them are not refunded and show as a loss in Profit & Loss.
- Returns use the original price per kg. Settle on account, or refund now through Cash or a bank.
- **Refund check (sales and purchase returns).** A return first reduces what is still owed on that
  invoice or purchase; only the excess is suggested as money back. "Paid" means payments entered on the
  deal plus Party Payments of the same side (**Received** for sales, **Paid** for purchases), applied to the
  oldest dues first. **Voided records never count**, either as money paid or in deciding
  whether someone is both a customer and a supplier. For someone who is both, the two sides are never netted,
  and an advance held as their opening balance is not counted (it does not say which side it belongs to).
  Money back beyond that
  needs the **Refund it anyway** tick, and History records it.
- **Existing refunds are checked again** whenever a purchase or sale is saved. A save that would leave an earlier refund without enough money behind it (for
  example the first purchase from a customer, or a back-dated sale) asks you to confirm.
- **Second payout warning.** A Party Payment marked **Paid** within 30 days of that party's sales return,
  or **Received** within 30 days of their purchase return, asks you to confirm with **Save anyway**.
- **Refund dated before the money.** A refund dated earlier than the payment it returns asks you to confirm.
  These confirmations are recorded in History.
- **Voiding or reducing a payment behind a refund** shows the refund amount and asks you to confirm.
  So does an opening balance change that would take away money a refund relied on. History records the
  confirmation.
- A return cannot be edited: void it and enter it again. While a return is active, the original entry
  cannot be voided, and its goods, party and price cannot be changed.

### Money
- All accounts are in **PKR**. USD and AED are used only for supplier rates. An old USD/AED account
  that still holds money is left out of Net Worth and shows a warning until moved with **Bank Transfer**.
- There is one **Cash** routing: Cash entries go to the Cash account automatically; choose a bank or
  wallet instead if the money went straight into or out of it.
- Party balance: + they owe you, - you owe them. Sale +, Purchase -, Payment received -,
  Payment paid +, Sales return -, Purchase return +.
- Every purchase and sale needs a supplier or customer (Opening Stock, under
  **Add Polymer / Opening Stock**, records its supplier without touching their balance). Party payments and expenses always need an account.
- Payment method on a purchase or sale (it covers the goods amount, not duty or freight):
  Credit / On Account leaves it on the balance; Bank Transfer and Online need a bank or wallet;
  for a Cheque, tick "cleared now".
- **Cheque entry rule:** enter a cheque only **on the date it actually clears**. The entry date is the
  clearing date, so there is no separate clearing-date field.
- A bank balance is the balance you set, plus entries dated from that moment onwards.
  If you save an entry dated before that, a short notice says the set balance anchors the account.
- **Opening balance date.** Every account has one (today unless you choose otherwise). Before that date
  the account counts as 0.00, and **money dated earlier cannot be entered through it**: move the date
  first under **Bank Accounts > Change an opening balance date**. On the opening day itself, use the
  opening balance time or later. Changes are recorded in History. After a balance reset the date can
  only move earlier. (Entries already saved before the date by an earlier version are kept.)
- **No future dates.** Nothing can be dated after today.
- **Duplicate warning.** A new sale, purchase, payment, expense, charge or wastage that matches a saved
  one (same date, party or account, and amount) saves only after you tick **Save duplicate anyway**.
  The same applies to a Party Payment whose amount is already recorded on a sale or purchase for that party
  on that date. The check does not run the other way round (party payment first, then a paid sale).
- **Overdraft warning, by date.** Creating, editing, voiding or transferring saves only after you tick to
  confirm if it would leave an account below zero (and lower than before) at the end of any day,
  including a past day, even when today's balance is positive. The warning names the first such day.
- **Bank Charges** is a built-in expense category for bank fees, SMS alerts, transfer fees, FED and account
  maintenance. Choose the account it was taken from; the description is optional. It lowers that account and
  net profit, and touches no party ledger. Profit & Loss shows it as "of which Bank Charges", already
  included in Operating Expenses.
- **Container partnerships** are entered as a Party Payment. Pick the type under "Money":

  | Type | Cash / bank | What you owe the partner | Net profit |
  |---|---|---|---|
  | Partnership Investment Received | in | goes up | no effect |
  | Partnership Payout: capital return part | out (one entry for the total) | goes down | no effect |
  | Partnership Payout: profit share part | (same entry) | no effect | goes down |
  | Shared Expense (Partner Share) | no movement | goes down | credited back (goes up) |

  The two payout parts must add up to the total; either can be 0. For a shared expense, record the **whole** expense under Expenses, then enter only the partner's share as Shared Expense. It needs no account and shows in Profit & Loss as `Partner Shared Expense Recoveries`. Shared expenses saved earlier with an account keep their cash outflow and are not credited back. This money is never counted as payment for an invoice or purchase. After recording partnership entries, do not go back to an older `app.py`: it would treat them as ordinary payments.
- Nothing is deleted. "Void" keeps the record with your reason.

### Profit & Loss
Gross Profit = Sales - Sales Returns - Cost of Goods Sold.
Net Operating Profit = Gross Profit - Wastage Loss - Operating Expenses - charges not recovered on
purchase returns. Months go by entry date. There are no sales tax or withholding tax fields.

## Years
- The fiscal year is the calendar year, 1 January to 31 December. **Active Year** in the sidebar starts
  on the current year and every screen shows that year's activity.
- Only balances carry into a new year: stock lots (bags left and landed cost), party receivables and
  payables, and bank, wallet and Cash balances. Sales, purchases, charges, wastage, expenses, returns
  and profit start from 0. Nothing is deleted.
- There is no "Close Year". Carried-forward figures are calculated from the entries each time, so a
  change in last year shows in this year at once.
- On the first opening in a new year a **Year Rollover Notice** shows what carried forward until you
  press Dismiss.
- **Last year can be edited. Two or more years back is read-only.** This also refuses any change that
  would alter a closed year's cost or profit, for example adding freight to an old container. Money
  for an old credit sale or cheque is recorded as a Party Payment dated today. Returns of old goods are
  allowed when dated in an editable year.
- Between an account's opening balance date and the first balance you set, the balance is worked back
  from that set balance.
- If duty or freight is paid after a year ends on goods bought before it, that year's stock value
  includes it, and net worth subtracts it as "charges paid later".
- **Closed-year check.** When the app starts it recalculates read-only years on a temporary copy. If a
  stored cost, profit or loss differs, a warning lists it. Nothing is rewritten and you can keep
  entering records.

## Editing from two devices
If a record changes after you open it (for example from a phone), saving or voiding it is refused with
"This record was modified elsewhere—please refresh and try again". The form then reloads the saved
values; make your change again.

## Excel exports
Choose a **Report Period**, press **Generate Excel Export**, then **Download .xlsx**.
- **Year-to-Date:** 1 January to 31 December of the chosen year.
- **Monthly:** one month.
- **Custom Date Range:** any start and end date, across years.

Each file has a `Summary` sheet stamped with the period, and the period is in the file name. The **Full
Summary Workbook** (sidebar or **Reports & Export**) shows opening balances (the day before the start),
activity inside the period and closing balances. Single sheets are on **Reports & Export**, and on the
history, ledger, expense and P&L screens. Sheets run oldest first.

The report sheets are `Profit_And_Loss`, `Inventory`, `Containers`, `Local_Purchases`, `Purchases`,
`Duty_And_Freight`, `Sales`, `Parties`, `Payments`, `All_Ledgers`, `Bank_Accounts`, `Bank_Transactions`,
`Bank_Ledgers`, `Expenses`, `Wastages`, `Returns` and `History`. A single-sheet file holds `Summary` plus
that sheet. The full workbook holds all of them and the ledger sheets described below. Sheets that list
saved records, such as Purchases, Sales, Payments and Expenses, include voided rows; check `is_void`.

**Single sheets** start with a header: Report Period, Opening Balance, Period Total and Closing Balance.
The balance is named on each line (Sales: To Receive; Purchases: To Pay; Expenses and Payments: Cash &
bank; and so on) and matches the full workbook. Payments also shows Received and Paid totals. Closing does
not have to equal Opening plus Period Total: for example, sales add to To Receive and receipts take away
from it. History has only a Period Total.

**Screen filters carry over** from Purchase History, Sales History and Expenses (dates, Source ID, the
other filters and the Expense search box) and the From / To dates on Profit & Loss. A date filter narrows
the Report Period. A customer, supplier or account filter narrows the balances too; other filters narrow
only the rows and Period Total, and the header says so.

## Invoices, receipts and renaming
- **Invoices & Receipts** shows a printable sales invoice, payment receipt or payment voucher.
  Use **Print / Save as PDF**, or download the HTML file and print that. Set your business name first.
- **Delivery Order (DO):** choose it under **Document** and pick a sale. It lists grades, bags and weights
  with signature lines, and no prices, balances or container IDs. Vehicle, driver, CNIC, address and notes are
  typed for that printout only and are not saved. Voided sales are not listed. A later sales return does not
  change it, since it records what was dispatched. Choose A4 or A5 in the print box.
- Rename a polymer under Inventory & Worth, or an account under Bank Accounts. Past records show the
  new name; History / Changes records the old one.

## PIN lock
- Turn it on in the sidebar under **PIN lock**. Every new browser tab or reload then asks for the PIN
  before anything can be seen, changed, voided or exported. Turn it off there with the current PIN.
  A PIN is 4 to 64 characters.
- Only a salted hash is stored, inside `inventory.db`. At the unlock screen every 5 wrong tries bring a
  wait: 30 seconds the first time, growing to at most 5 minutes. Restarting the app resets this count.
- Changing or turning off the PIN asks for the **Current PIN**. 5 wrong tries lock that box for 60
  seconds, on every device.
- While no PIN exists, anyone who can open the app can set one, so set yours before sharing on Wi-Fi.
- The PIN does not encrypt `inventory.db` or the backups: anyone with access to the files can read them.
- **Forgot it?** Close the app, open a terminal in this folder on the computer that holds the data and
  run `.\.venv\Scripts\python app.py --reset-pin` (macOS: `.venv/bin/python app.py --reset-pin`).

## Opening balances and history

- **Party opening balance:** enter it when adding a party, or change it under Add / Manage Parties. Choose
  To Receive or To Pay and the "as of" date. Do not also enter the old bills it already covers.
- **History / Changes** lists edits, voids, returns, renames, bank balance resets, opening balance date
  changes, PIN changes and confirmed refund warnings made from this version on, newest first.

## Ledger sheets in the Full Summary Workbook

Only the full workbook has these; single-sheet exports are unchanged.

- **Sheet_Index:** every ledger and account sheet with opening, in / out and closing, and a link to it.
- **Ledger_&lt;party&gt;:** one per party with a balance brought forward or an entry in the period.
- **Acct_&lt;name&gt;:** Cash and each PKR bank or wallet, with balance resets shown as checkpoints. The header
  shows its `opening_balance_date`; older entries dated before it are not listed, and a note gives their
  number. USD/AED accounts get no sheet. An inactive account with no balance or entries is left out.
- **All_Cash_Bank_Txns:** all of those entries in one filterable sheet.

Sheet names are cut to Excel's 31 characters and characters Excel forbids are removed; names that then
clash end in `_2`, `_3` and so on. Files are built when you press the button, not on a schedule.

## Backups

`inventory.db` and `backups/` stay on this computer and are not encrypted, so that you cannot be locked
out of your own data. Protect the computer itself.

Changes are also logged inside the database (the `audit_log` table, shown as History / Changes).

A copy of the database is saved in `backups/` on this computer before every data change (choosing a theme
or typing a wrong PIN does not make one). The app keeps the
**newest 25** copies **plus the first copy of each of the last 30 days** that had changes, so a busy day
cannot push earlier days out. A day's first copy is the data as that day started.

To restore one: close the app, rename `inventory.db` to keep it, copy the chosen backup into this folder
and rename it to `inventory.db`. A restored copy brings back the PIN setting it had at the time.
The app keeps backups only on this computer, so a disk failure would lose them along with the data.

## Updating
Close the app, copy the whole folder somewhere safe (including `inventory.db` and `backups/`), then replace
`app.py` with the new one. Your `inventory.db` is upgraded the next time the app starts.

## Not yet verified on real hardware
- The Windows `.bat` launcher and Desktop shortcut.
- The `.command` launcher, its Desktop alias and the Script Editor app on a real Mac.
- The Conda variants.
- The layout on a real phone over Wi-Fi, and Safari. Phone-sized windows were checked in Chromium only.
- Upgrading your live `inventory.db`. Keep the copy described under **Updating** until you have compared
  the balances.

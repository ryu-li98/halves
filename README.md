# Halves

Split a trip's expenses between two people: import each card's statement, sort every charge as Split, one person's, or Skip, and see who owes whom.

Open `index.html` in a browser, or host the folder on GitHub Pages. There's no server and no account: your statements are read in the browser and never uploaded. The only things that leave your computer are the map lookups described under **Map**.

## How it works

Every row has a **payer** and a **belongs to**:

- Paid by one person, belongs to **Split**: the other person owes half.
- Paid by one person, belongs to **the other person**: the other person owes all of it.
- Belongs to **the payer** or **Skip**: doesn't count.
- Paid with **shared cash** (cash you both put in), belongs to one person: the other person gets half back.
- **Unassigned** rows never count. You decide every row.

## Workflow

1. Set the trip name, local currency and cash exchange rate in the top bar. The balance bar below it shows who owes whom, what each person paid and their share, and how much is sorted.
2. **Import statement**: a CSV or .xlsx export from any card (Amex, Chase, Capital One, Discover, Citi, Apple Card and Bank of America are recognized; anything else, pick the columns yourself). Choose which card it is and who pays it. The column setup is remembered per card.
3. **Sort**: unsorted rows come up one at a time, oldest first. Press **1** Split, **2** person 1, **3** person 2, **0** Skip, or **L** to come back to it later. If you've sorted the same merchant before, the card reminds you what you picked (it never picks for you). The **Ledger** next to it shows every row. Change any of them there, or tick several to assign in bulk (shift-click selects a range; ↑/↓ and the same number keys work on ledger rows).
4. **Add expense** for cash withdrawals, cash purchases, pre-trip purchases, or a card total you don't want to import.
5. Transactions that post late: click the card's pill under **Sources** and choose **Import more**. Rows already imported are skipped.
6. **Save** writes a `.json` trip file you can **Open** again. A draft is also kept in the browser. **Export CSV** gives every row with its effect on the balance.

Shortcuts: Ctrl+S save, Ctrl+Shift+S save as, Ctrl+O open, Ctrl+Z / Ctrl+Shift+Z undo/redo.

## Map

For card rows, the Sort card shows a map of where the charge happened (scroll or pinch over it to zoom). The place is worked out from the statement itself, so it works for any country:

- The merchant line and the city line are read from the statement's details; category lines ("GROCERY STORE") are never mistaken for a city, and a neighbourhood after a dash ("-CHIYODA-KU") is used too.
- City names are learned from the rest of the statement, so names glued to their city by fixed-width columns ("KYOTOUSHIMITSKYOTO") are split back apart.
- Chain stores with no city on the statement use the city of your other charges that day (labelled **Best guess**).
- Card-terminal companies (Culqi, Openpay, Omise, 2C2P, …) list their head office, so those use that day's city (**City only**).
- Online shops, rides (Uber, Grab), transit-card top-ups (ICOCA, Rabbit, EZ-Link), refunds and fees show "No physical location".
- US street addresses are searched first; addresses abroad are often wrong on statements, so they are ignored.

Lookups use OpenStreetMap (only the merchant name, city and country are sent, never amounts), one request per second, and are saved with the row. Map images come from Esri's public basemaps (no key needed): Dark Gray Canvas in dark mode, World Street Map in light mode. Needs an internet connection.

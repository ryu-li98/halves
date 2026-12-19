# Halves

Split a trip's expenses between two people: import each card's statement, sort every charge as Split, one person's, or Skip, and see who owes whom.

Open `index.html` in a browser, or use the hosted version on GitHub Pages. Statements are read in the browser and never uploaded. Trips stay on your computer unless you put one online to share it (see **Sharing a trip**). The other thing that leaves your computer is the map lookups described under **Map**.

## How it works

Every row has a **payer** and a **belongs to**:

- Paid by one person, belongs to **Split**: the other person owes half.
- Paid by one person, belongs to **the other person**: the other person owes all of it.
- Belongs to **the payer** or **Skip**: doesn't count.
- Paid with **shared cash** (cash you both put in), belongs to one person: the other person gets half back.
- **Unassigned** rows never count. You decide every row.

## Workflow

1. Set the trip name in the top bar. Amounts are in dollars, as your card charged them. The balance bar below it shows who owes whom, what each person paid and their share, and how much is sorted.
2. **Import statement**: a CSV or .xlsx export from any card (Amex, Chase, Capital One, Discover, Citi, Apple Card and Bank of America are recognized; anything else, pick the columns yourself). Choose which card it is and who pays it. The column setup is remembered per card.
3. **Sort**: unsorted rows come up one at a time, oldest first. Press **1** Split, **2** person 1, **3** person 2, **0** Skip, or **L** to come back to it later (or use the Split / person / Skip buttons on the row in the ledger). Under the card, **Where it went** breaks the trip's spending down by category, from the statement's Category column (skipped rows don't count). If you've sorted the same merchant before, the card reminds you what you picked (it never picks for you). The **Ledger** next to it shows every row. Change any of them there, or tick several to assign in bulk (shift-click selects a range; ↑/↓ and the same number keys work on ledger rows).
4. **Add expense** for cash withdrawals, cash purchases, pre-trip purchases, or a card total you don't want to import.
5. Transactions that post late: click the card's pill under **Sources** and choose **Import more**. Rows already imported are skipped.
6. **Save** writes a `.json` trip file you can open again from the **⋯** menu (New trip, Open…, Save as… live there). A draft is also kept in the browser. **Export CSV** gives every row with its effect on the balance.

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

## Sharing a trip

On the website (not a copy opened from your computer), **Sign in** with Google, then pick **Put online to share** from the **⋯** menu. The trip moves into your online trips and the Share dialog opens: add your travel partner's Google account email. They sign in and find the trip under **⋯ → Open…** (or you send them the link). On an online trip the blue button becomes **Share**.

- Both of you see each other's sorting within a second or two. Edits are merged row by row, so sorting different rows at the same time never overwrites anything; only if you both change the very same row at the same moment does the later one win.
- While you're both sorting, one of you works from the oldest charge forward and the other from the newest backward, so your Sort cards never show the same row. Your partner's avatar sits in the top bar (click it to jump to the row they have open), and their name tags the row in the ledger.
- Edits made offline are kept on your device and sent when you're back online.
- Only the owner can share the trip with more people or delete it. **Save** still writes a file, as a backup.
- An online trip's rows (merchants, amounts and statement details) are stored in this app's Firebase project, readable only by the people the trip is shared with.

### Firebase setup (for your own copy)

The app uses the Firebase project configured at the top of `cloud.js`: Google sign-in (with your site's domain under Authentication → Settings → Authorized domains) and a Firestore database with these rules:

```
rules_version = '2';
service cloud.firestore {
  match /databases/{database}/documents {
    function signedIn() { return request.auth != null && request.auth.token.email_verified == true; }
    function me() { return request.auth.token.email.lower(); }
    function trip(id) { return get(/databases/$(database)/documents/trips/$(id)).data; }

    match /trips/{tripId} {
      allow read:   if signedIn() && me() in resource.data.members;
      allow create: if signedIn() && request.resource.data.owner == me()
                    && request.resource.data.members == [me()];
      allow update: if signedIn() && me() in resource.data.members
                    && request.resource.data.owner == resource.data.owner
                    && (me() == resource.data.owner
                        || request.resource.data.members == resource.data.members);
      allow delete: if signedIn() && me() == resource.data.owner;

      match /presence/{email} {
        allow read:  if signedIn() && me() in trip(tripId).members;
        allow write: if signedIn() && email == me() && me() in trip(tripId).members;
      }
    }
  }
}
```


SABZI LEDGER — SETUP GUIDE
===========================

What's in this folder
----------------------
- index.html            -> the app itself (this is what goes on Netlify)
- sabzi-ledger-sheet.xlsx -> a starter spreadsheet with three tabs:
                             "Purchases" (every item you log),
                             "Monthly Summary" (quantity and amount
                             per vegetable, month by month), and
                             "Price Comparison" (price/kg per
                             vegetable, side by side across dates)
- apps-script.js        -> the bridge code your Google Sheet needs
- README.txt            -> this file

Important: Netlify only hosts the app (index.html). Your Google Sheet
lives inside your own Google account — nothing about it is stored on
Netlify or inside this package. The two are connected by a URL you'll
set up in Part 2 below.

Do the parts in this order: Sheet first, then app.


PART 1 — Set up your Google Sheet
----------------------------------
1. Go to drive.google.com -> New -> File upload -> choose
   sabzi-ledger-sheet.xlsx from this folder.
2. Double-click the uploaded file in Drive, then click
   "Open with Google Sheets" at the top. This creates a real,
   private Google Sheet in your account.
3. Delete the two example rows (Potato / Onion) and the TOTAL row
   once you're happy with the format — keep the header row as is.
4. Open the "Monthly Summary" tab. Each vegetable gets its own row
   (column A), and every month from August 2026 through December
   2028 gets its own group of 2 columns: Total Quantity (kg) and
   Total Amount (₹). List your vegetables in column A — use the
   exact same spelling as in the app's "Manage vegetable list" —
   and every month's numbers fill in and update automatically as
   purchases come in on the Purchases tab. To track dates beyond
   December 2028, copy the last month's 2 columns to the right and
   edit the hidden date boundaries in rows 1-2.
5. Open the "Price Comparison" tab. Here, each row is a date
   (column A) and each column is a vegetable (row 3 headers) —
   showing that item's price/kg on that date, so you can compare
   prices day to day at a glance. Type a real date into column A
   each day you shop (use the date picker, or match the date on
   that day's Purchases rows), and list vegetable names across
   row 3 the same way as elsewhere. Add more date rows or item
   columns any time by extending the pattern.
6. In the Sheet, go to Extensions -> Apps Script.
7. Delete any placeholder code, then open apps-script.js from this
   folder and paste its entire contents into the editor.
8. Click Deploy -> New deployment.
9. Click the gear icon next to "Select type" and choose "Web app."
10. Set:
     Execute as:        Me
     Who has access:    Anyone
11. Click Deploy. Google will ask you to authorize the script —
    click Advanced -> Go to project (unsafe) -> Allow. This warning
    is normal for a script you wrote and own yourself.
12. Copy the Web app URL Google gives you. Save it somewhere safe —
    you'll paste it into the app in Part 3.

Your Sheet stays private the whole time. Nobody can view it unless
you deliberately share it — the "Anyone" setting above only allows
the app to send new rows in; it does not let anyone read the Sheet.


PART 2 — Host the app on Netlify
----------------------------------
Option A — quick, one-off link:
1. Go to app.netlify.com/drop
2. Drag index.html from this folder onto that page.
3. Netlify gives you an instant live URL like
   https://random-name-123.netlify.app — that's your app.

Option B — permanent site with a name you choose:
1. Create a free account at netlify.com (email or GitHub).
2. Sites -> Add new site -> Deploy manually -> drag in index.html.
3. Once deployed, go to Site configuration -> Change site name to
   pick something memorable, e.g. my-sabzi-ledger, giving you
   https://my-sabzi-ledger.netlify.app
4. Open that link on your phone, then use your browser's
   "Add to Home Screen" option so it behaves like an app icon.


PART 3 — Connect the app to your Sheet
-----------------------------------------
1. Open your live Netlify link.
2. Tap the gear icon (top right).
3. Paste the Web app URL from Part 1, step 12, into
   "Apps Script Web App URL."
4. Tap "Save connection."

That's it. Add your vegetables under "Manage vegetable list," then
start logging purchases — each time you tap "Save purchase to
Google Sheet," a new row (or rows) appears in your Sheet with
today's date.


MOVING TO A NEW DEVICE
------------------------
The app remembers your vegetable list and Sheet connection on
whichever device/browser you're using — it does not carry over
automatically to a new phone or browser.

To move it: on your old device, tap the gear icon -> "Get my setup
code" -> Copy code. On the new device, open the same Netlify link ->
gear icon -> "Import a setup code" -> paste it in -> Import setup.

Treat that code like a password — it contains your Sheet's Web app
URL — so share it only privately (not in a public chat or post).


TWO PEOPLE, TWO SEPARATE SHEETS
----------------------------------
If more than one person will use this, each person should repeat
Part 1 with their own Google account to get their own Sheet and
their own Web app URL, then use that URL on their own device in
Part 3. Since the app's settings are per-device, each person's
purchases will land only in their own Sheet automatically.


IF SOMETHING GOES WRONG
--------------------------
- "Could not reach the sheet" message: double-check the Web app URL
  was copied in full, and that deployment access is set to "Anyone"
  (not "Anyone with Google account").
- Edited apps-script.js after deploying: you must go to
  Deploy -> Manage deployments -> Edit (pencil) -> New version ->
  Deploy for the change to actually take effect.

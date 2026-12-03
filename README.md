# Invitation card maker

A single-file wedding invitation card maker. Open `index.html` in a web browser (works offline on phones and computers), type a guest's name and how many people the card admits, then save the card as a PDF or picture, or share it.

- The card is the picture in `cards/Mark.jpg`, embedded in `index.html` so the page works offline. The guest name is written between "...WITH GREAT PLEASURE INVITE" and the divider line, and the number on the "______ person(s)" blank. To change the card, replace the embedded `CARD_JPG` picture and adjust `NAME` / `ADMIT` (picture pixels) in the script.
- "Make cards from an Excel guest list" reads an Excel (.xlsx) or CSV file with a Name column and an Admits column (first sheet; headings like "Guest name", "Persons" or "Pax" also work, and without headings column A is the name and B the admits). Tap a guest to preview their card, choose PDF or Picture (JPG), then save: as PDF, every card in one PDF (one page per guest) or a ZIP with a PDF for each guest; as Picture, a ZIP with a JPG for each guest. The file is read in the browser with no extra library; the file itself is never uploaded, but when the shared database is set up its names and admits are (see "Not sent yet" below). A name that appears more than once (ignoring capitals and extra spaces) gets one card; the list marks repeats "same as no. X, skipped", names them in the summary, and points out when their admits differ. Guests already sent a card from this device are marked "sent before". PDF pages use a 1,240-pixel copy of the card (about 0.2 MB per card); saved pictures keep the full 1,600 pixels. A one-PDF save of more than 100 guests asks first. Old .xls files must be saved as .xlsx first. `sample-guest-list.xlsx` has 15 invented guests for testing, including a repeated name with different admits, a row with no admits, a very long name and a name starting with `=`.
- "Use my own design" lets someone choose a picture (JPG or PNG) of a finished card and drag a "Guest name" box and an "Admits" box onto its blank spaces, with a choice of font and colour. Cards are then saved in the picture's own shape. The picture never leaves the device; it is shrunk to at most 2480 pixels on the longer side and kept in the browser's IndexedDB with the box positions, so it is still there next time. "Back to the standard card" removes it.
- Activity is counted with GoatCounter (https://eventcards.goatcounter.com): page visits, cards saved or shared (the action only; no guest names).
- jsPDF 2.5.1 and the Alex Brush and Belleza fonts are embedded, so no network access is needed.

## Record of invited guests

Every card saved or sent (one at a time or from a guest list) is added to a record kept in that browser: one line per guest with the name, admits, first and last date sent, times sent, how it was sent, and who sent it (from the "Your name" field, which each device remembers). The "Invited so far" counter at the top shows how many guests are in the record and how many people they admit in total; tap it, or open "Invited guests record", to see it and "Download record (CSV)" to save it as a file for Excel, or for Google Sheets with File > Import. The CSV's last column, **Device**, is the id of the browser that made it; when a newer CSV from the same device is merged, only its new sends are added to "Times sent", and rows from the merging device itself are skipped.

The record stays on the device that made the cards, so download it now and then; clearing the browser's data erases it. When several people make cards without the shared database (`DB_URL` empty), each sends their CSV file to one person, who uses "Add a record from another device" to combine them: guests in more than one file become one line, and a file that was already added is skipped. With the shared database every phone uploads its own cards, so that button is hidden for normal users (see below).

Anyone can download the record, but only the admin can clear it: open the page with `#admin` at the end of its address (for example `index.html#admin`), open the record, choose "Clear this record (admin)" and enter the admin passphrase. The Google Sheet checks the passphrase, so clearing needs the shared database and an internet connection; the page itself holds no PIN, passphrase or hash. Anyone can still clear their own browser's data, which is why the Google Sheet is the record that counts.

## Shared database (Google Sheet)

Every card saved, sent or shared can also be stored in one Google Sheet, so the cards made on every phone and computer are in a single place. The Sheet has these tabs (the last two are for the gate; see "Gate check-in" below):

- **Sends**: one row for every card, from every device: ID, time sent, guest name, admits, how it was sent, who sent it, device, times, and when the database received it.
- **Guests**: one row per guest whose card was sent, rebuilt after every upload: first and last sent, times sent, how it was sent last, and who sent it. It has the same columns as the CSV record, except Device, plus **Checked in** (people let in at the gate) and **Over-admitted** (for example "4 of 2") at the end.
- **Not sent yet**: every name from an Excel guest list that was opened on the page but has no card sent yet. All names in a list are uploaded as soon as the file is opened (How = "Loaded, not sent"); they don't count as invited. Opening the same list again on the same device doesn't add them twice.
- **Deleted**: each guest the admin deleted from the page, and when. An older card for that guest still waiting on someone's phone is not added back.
- **Tokens**: one row per gate pass (the code in a card's QR): the pass, the guest, when it was issued, and when it was cancelled (Revoked at).
- **Check-ins**: one row for each group let in at a gate: time, guest, pass, number of people, gate and phone. Rows are only ever added.

New columns are only ever added at the end of a tab, and an older tab gets its missing headings by itself the next time the script uses it.

Set it up once:

1. Make a new Google Sheet (for example "Wedding invitations database").
2. In the Sheet choose **Extensions > Apps Script**, delete what is there, paste in all of `database/Code.gs`, and save.
3. Choose **Deploy > New deployment**, pick **Web app** as the type, set **Execute as: Me** and **Who has access: Anyone**, then **Deploy**. Allow the permissions Google asks for.
4. Copy the **Web app URL** (it ends in `/exec`) into `var DB_URL = '';` in `index.html`, then commit and push so the GitHub Pages site gets it.
5. Reload the Sheet and choose **Invitations (admin) > Set admin passphrase**. Use at least 16 characters (four unrelated words work well). It is stored only as a salted hash in the script's Script Properties, never in `Code.gs`, on GitHub or in the page. Until it is set, admin actions on the page are switched off. Script Properties are not copied with a Sheet, so set it in every copy.

How it works:

- After each card is saved or sent, the page uploads it. Cards made offline wait in that browser's queue and are uploaded when it is back online. Each card has its own ID, so a retry never adds it twice.
- The first time a browser connects, the guests already in its local record are uploaded too.
- The "Invited so far · all devices" counter then shows totals from the database. The "Invited guests record" panel says whether this device's cards have all been uploaded.
- The page can only add rows and read the two totals; guest names are sent back only to the admin, after the Sheet accepts the admin passphrase. Clearing a device's record (admin) does not touch the database. To remove guests, open the page with `#admin`, tick them in "Invited guests record" and choose "Delete selected guests" (admin passphrase, checked by the Sheet): they are removed from that browser and from the Sheet. Or delete rows in **Sends** yourself, then choose **Invitations (admin) > Update guest list** in the Sheet (only Sheet editors see that menu, so it asks for no passphrase).
- To delete any guest, whichever phone sent the card: open the page with `#admin`, open "Invited guests record", tap "Show every guest in the Google Sheet (admin)" and enter the admin passphrase. Every guest in the Sheet is listed (guests from opened lists show "not sent yet"); tick the ones to remove and choose "Delete selected guests". The passphrase is kept in memory until you leave `#admin` or reload, so you are not asked again. Each deleted name is written to the **Deleted** tab, so an older card for that guest still waiting on someone's phone does not bring them back; a new card sent later does. Other phones keep the name in their own local list, which no longer affects the totals.
- If you change `Code.gs` later, use **Deploy > Manage deployments > Edit > New version** so the URL stays the same.
- If a phone is lost before its cards were uploaded, ask its owner for any CSV they downloaded, open the page with `#admin` and add it with "Add the record of a phone that never went online (admin)". Its guests are added to that browser's record and uploaded to the Sheet (How = "Merged record"); adding the same file again adds no rows.
- Anyone who finds the web app URL in the page source could add junk rows. The script limits this: names with links are dropped, unknown How values are stored as `Other`, and at most 2,000 new rows are taken in 10 minutes. To remove junk, turn on a filter in **Sends** (**Data > Create a filter**), filter the **Device** or **How** column, delete those rows, then choose **Invitations (admin) > Update guest list**. A wrong admin passphrase costs 2 seconds; there is no lockout, so nobody can lock the admin out.

## Gate check-in (QR codes)

This is being tried in `test.html` (with a test copy of the Sheet) and is not in `index.html` yet. The test page is online at https://jewelmulungi.github.io/invitation-card-maker/test.html, so it can be tried on real phones; its QR codes open the test page, it keeps its own data in the browser, it isn't counted in GoatCounter and asks search engines not to list it. Put only the test Sheet's web app URL in its `DB_URL`. Cards made before it have no QR code; at the gate those guests are found by name.

**What the QR code is.** The card itself does not change. Every card saved, sent or shared comes with an **entry pass**: a page of the same size with a large QR code, the guest's name and the admits. In a PDF it is page 2, so printing on both sides puts it on the back of the card; saved pictures come as two files, the card and "... - entry pass.jpg". The QR code holds the page's address with `#g=` and the guest's pass: 12 random letters and numbers. Each guest has one pass: sending the same guest a card again, from the same phone, gives the same code. The pass is not secret writing; it works because it can't be guessed and the gate accepts only passes that are in the Google Sheet. The real risk is copies (photocopies and screenshots), so the gate counts people: once a card's admits are used up, every further scan of it shows "Already used". A guest who scans their own pass with their phone camera sees only "This is your invitation pass. Please show it at the entrance." With "Use my own design", the pass takes the shape of your picture. To print: choose two-sided printing and print one test card first, to check the back comes out the right way up (if not, switch between flip on long edge and flip on short edge); if a printer can't print on both sides, print page 2 on its own and give it with the card. Guests who get the card on WhatsApp show the pass on their phone.

**Setting the gate code.** In the Sheet choose **Invitations (admin) > Set gate code**. Use at least 8 characters; it is asked twice and stored only as a salted hash in Script Properties, like the admin passphrase (which also works as a gate code). Give it only to the ushers. Script Properties are not copied with a Sheet, so set it in every copy.

**Preparing the gate phones (the day before).**

1. On each usher's phone, open the page with `#gate` at the end of its address (for example `.../invitation-card-maker/#gate`). Use Chrome on Android or Safari on iPhone. The camera needs the page's web address (https); from a downloaded file it may not start, but finding guests by name still works.
2. Type a gate name (for example "Main gate"; the phone remembers it) and the gate code, then tap **Download guest list**.
3. Tap **Scan a card**, allow the camera, and scan one test card to check it works.
4. Leave the page open. The guest list is kept on the phone, so the gate works without internet. If the page was closed, open it again with internet if you can, type the gate code and tap **Carry on**.

**Using the gate.**

- Tap **Scan a card** and hold the QR code on the back of the card (or on the guest's phone) in front of the camera, or type part of a name in **Find a guest by name** and tap the guest.
- **Green**: the guest can enter. It shows "Admits N, M already in". Tap **Admit 1**, **Admit 2**, ... for the number of people actually there; the rest can come later.
- **Amber**: "Already used: M of N admitted at 14:32, Main gate". Usually a copy of the card. **Admit anyway** asks first and is marked in the Sheet as **Over-admitted**.
- **Red**: a card that is not on the list (for example made after the list was downloaded: find them by name, or ask the organiser), or "This card was cancelled. Ask the organiser."
- The top shows "People in: X of Y invited" and "Last updated 14:32 · 3 waiting to upload". Check-ins made without internet wait on the phone and upload by themselves every 30 seconds when there is signal; the list is downloaded again every minute, so other gates' check-ins appear. If two gates without internet let in the same card, the Sheet shows it in **Over-admitted** (for example "4 of 2").
- If the gate code is changed during the event, the phone asks for the new one; nothing waiting is lost.

**Reissuing a card.** If a card was lost or shared too widely: open the page with `#admin`, open "Invited guests record" (or "Show every guest in the Google Sheet"), tick the guests and choose **Reissue card for selected guests (admin)**. Their old card, and every copy of it, shows red at the gate. Then make and send them a new card; it gets a new QR code. If another phone later sends that guest a card with the old code, that phone is told to make the card again.

**After the last guest: End event.** On each gate phone tap **End event**. It uploads anything waiting and then deletes the guest list and the check-ins from the phone. Without internet, it refuses while check-ins are still waiting; try again with signal.

**Event report.** Open the page with `#admin`, open "Invited guests record" and tap **Event report, Excel (admin)** or **Event report, PDF (admin)**; it asks for the admin passphrase. The Excel file has three sheets: **Summary** (guests and people invited, people who came, guests who came with all or some of their people, who did not come, over-admitted cards, people by gate and by hour), **Guests** (each guest's admits, people in, status, first and last arrival, gates, who sent the card) and **Check-ins** (every group let in, with time and gate). The PDF has the summary and the guest list, ready to print. Times are in the phone's time zone. It can be downloaded at any time, also during the event; it needs internet and the updated `Code.gs` (Deploy > Manage deployments > Edit > New version).

**After the wedding.** Choose **Invitations (admin) > Set gate code** again and set a new code nobody knows, so the old one no longer opens the guest list. The **Check-ins** tab stays as the record of who came.

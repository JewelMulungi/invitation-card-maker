# Invitation card maker

A single-file wedding invitation card maker. Open `index.html` in a web browser (works offline on phones and computers), type a guest's name and how many people the card admits, then save the card as a PDF or picture, or share it.

- The card is the picture in `cards/Mark.jpg`, embedded in `index.html` so the page works offline. The guest name is written between "...WITH GREAT PLEASURE INVITE" and the divider line, and the number on the "______ person(s)" blank. To change the card, replace the embedded `CARD_JPG` picture and adjust `NAME` / `ADMIT` (picture pixels) in the script.
- "Make cards from an Excel guest list" reads an Excel (.xlsx) or CSV file with a Name column and an Admits column (first sheet; headings like "Guest name", "Persons" or "Pax" also work, and without headings column A is the name and B the admits). Tap a guest to preview their card, choose PDF or Picture (JPG), then save: as PDF, every card in one PDF (one page per guest) or a ZIP with a PDF for each guest; as Picture, a ZIP with a JPG for each guest. The file is read in the browser with no extra library and is never uploaded. Old .xls files must be saved as .xlsx first.
- "Use my own design" lets someone choose a picture (JPG or PNG) of a finished card and drag a "Guest name" box and an "Admits" box onto its blank spaces, with a choice of font and colour. Cards are then saved in the picture's own shape. The picture never leaves the device; it is shrunk to at most 2480 pixels on the longer side and kept in the browser's IndexedDB with the box positions, so it is still there next time. "Back to the standard card" removes it.
- Activity is counted with GoatCounter (https://eventcards.goatcounter.com): page visits, cards saved or shared (the action only; no guest names).
- jsPDF 2.5.1 and the Alex Brush and Belleza fonts are embedded, so no network access is needed.

## Record of invited guests

Every card saved or sent (one at a time or from a guest list) is added to a record kept in that browser: one line per guest with the name, admits, first and last date sent, times sent, how it was sent, and who sent it (from the "Your name" field, which each device remembers). The "Invited so far" counter at the top shows how many guests are in the record and how many people they admit in total; tap it, or open "Invited guests record", to see it and "Download record (CSV)" to save it as a file for Excel, or for Google Sheets with File > Import.

The record stays on the device that made the cards, so download it now and then; clearing the browser's data erases it. When several people make cards without the shared database (`DB_URL` empty), each sends their CSV file to one person, who uses "Add a record from another device" to combine them: guests in more than one file become one line, and a file that was already added is skipped. With the shared database every phone uploads its own cards, so that button is hidden for normal users (see below).

Anyone can download the record, but only the admin can clear it: open the page with `#admin` at the end of its address (for example `index.html#admin`), open the record, choose "Clear this record (admin)" and enter the admin passphrase. The Google Sheet checks the passphrase, so clearing needs the shared database and an internet connection; the page itself holds no PIN, passphrase or hash. Anyone can still clear their own browser's data, which is why the Google Sheet is the record that counts.

## Shared database (Google Sheet)

Every card saved, sent or shared can also be stored in one Google Sheet, so the cards made on every phone and computer are in a single place. The Sheet has two tabs:

- **Sends**: one row for every card, from every device: ID, time sent, guest name, admits, how it was sent, who sent it, device, times, and when the database received it.
- **Guests**: one row per guest whose card was sent, rebuilt after every upload: first and last sent, times sent, how it was sent last, and who sent it. It has the same columns as the CSV record.
- **Not sent yet**: every name from an Excel guest list that was opened on the page but has no card sent yet. All names in a list are uploaded as soon as the file is opened (How = "Loaded, not sent"); they don't count as invited. Opening the same list again on the same device doesn't add them twice.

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
- The page can only add rows and read the two totals. Guest names are never sent back to the page. Clearing a device's record (admin) does not touch the database. To remove guests, open the page with `#admin`, tick them in "Invited guests record" and choose "Delete selected guests" (admin passphrase, checked by the Sheet): they are removed from that browser and from the Sheet. Or delete rows in **Sends** yourself, then choose **Invitations (admin) > Update guest list** in the Sheet (only Sheet editors see that menu, so it asks for no passphrase).
- To delete any guest, whichever phone sent the card: open the page with `#admin`, open "Invited guests record", tap "Show every guest in the Google Sheet (admin)" and enter the admin passphrase. Every guest in the Sheet is listed (guests from opened lists show "not sent yet"); tick the ones to remove and choose "Delete selected guests". The passphrase is kept in memory until you leave `#admin` or reload, so you are not asked again. Each deleted name is written to the **Deleted** tab, so an older card for that guest still waiting on someone's phone does not bring them back; a new card sent later does. Other phones keep the name in their own local list, which no longer affects the totals.
- If you change `Code.gs` later, use **Deploy > Manage deployments > Edit > New version** so the URL stays the same.
- If a phone is lost before its cards were uploaded, ask its owner for any CSV they downloaded, open the page with `#admin` and add it with "Add the record of a phone that never went online (admin)". Its guests are added to that browser's record and uploaded to the Sheet (How = "Merged record"); adding the same file again adds no rows.
- Anyone who finds the web app URL in the page source could add junk rows. The script limits this: names with links are dropped, unknown How values are stored as `Other`, and at most 2,000 new rows are taken in 10 minutes. To remove junk, turn on a filter in **Sends** (**Data > Create a filter**), filter the **Device** or **How** column, delete those rows, then choose **Invitations (admin) > Update guest list**. A wrong admin passphrase costs 2 seconds; there is no lockout, so nobody can lock the admin out.

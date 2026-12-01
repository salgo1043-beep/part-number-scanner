# Part Number Scanner

Scan a spare-part label on the phone (photo OCR, barcode or scanner gun); the Google Sheet open on the laptop jumps to the cell holding that part number. Part numbers need no fixed format: every word read from the label is matched against the real values in the sheet (exact, then look-alike O/0 I/1 S/5 B/8, then partial).

Files: Code.gs (server), Scanner.html (phone web app), Sidebar.html (laptop panel).

## Install in the Google Sheet
1. Open the Google Sheet that has the part list (on the laptop).
2. Extensions > Apps Script.
3. Replace everything in `Code.gs` with this folder's `Code.gs`.
4. Click **+ > HTML**, name it `Scanner` and paste `Scanner.html`. Do the same for `Sidebar` with `Sidebar.html` (names are case-sensitive, no .html).
5. Save. Click **Deploy > New deployment**, choose the gear icon > **Web app**:
   - Execute as: **Me**
   - Who has access: **Anyone** (so the phone works without signing in; this avoids the Google error on phones with several Google accounts)
   - Deploy, then **Authorize access** (Advanced > Go to project > Allow).
6. Reload the sheet. A new menu appears: **Part Scanner > Open scanner panel**.
7. In the panel's Settings, set a **Phone PIN** (e.g. 4-6 digits) and Save. The phone asks for it once and remembers it.
   Settings, the cursor move and the laptop search only work for editors of the sheet, never from the phone link.

## Mobile notes
- Works on Android (Chrome) and iPhone (Safari). Open the link from the QR code; you can add it to the home screen (Share > Add to Home Screen).
- **Scan label (photo)** opens the phone camera directly and works on every phone. It reads barcodes (Android: built-in detector; iPhone: barcode library) and printed text.
- The first photo scan downloads the text reader (about 10 MB), so do it once on Wi-Fi. After that it is fast.
- **Live barcode** needs camera permission inside Google's page. If the phone blocks it, the button hides itself; use the photo scan.
- A Bluetooth scanner gun paired with the phone types into the box and presses Enter.

## Daily use
1. Laptop: open the sheet, then **Part Scanner > Open scanner panel**. Keep the panel open; it shows "Listening for scans".
2. Phone: scan the QR code shown in the panel (or open the web-app link), signed in to the same Google account.
3. Scan the part any of these ways:
   - **Scan label (photo)**: reads barcodes and printed text (OCR).
   - **Live barcode**: continuous camera scanning, where the phone allows it.
   - **Type / scanner gun**: type the number, or use a Bluetooth barcode gun (it types and presses Enter).
4. The laptop sheet moves to the matching cell within about 2 seconds.

## How matching works (part numbers have no fixed format)
- Every word read from the label (and words joined together, e.g. "86511 F2000") is checked against the real values in the sheet. The value that actually exists in the sheet wins, so label noise (MRP, qty, dates) is ignored.
- Exact match first; then look-alike match (O/0, I/L/1, S/5, B/8, Z/2, G/6); then partial match for typed numbers.
- One exact hit opens on the laptop at once. If there are several, the phone lists them; tap the right one.
- Not found is logged too.
- Every scan is logged in a **Scan Log** sheet (time, text, matched value, sheet, cell, match type, source).

## Settings (in the laptop panel)
- **Search in sheet**: limit the search to one sheet. Faster, and avoids matches in other tabs.
- **Part number column(s)**: e.g. `B`, or `B,D`. Leave blank to search all columns.
- **Fill the scanned row green**: marks found parts (useful for physical stock verification). It overwrites that row's fill colour, so use it on a working copy.

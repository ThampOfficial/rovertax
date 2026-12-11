# rovertax — ภาษี Pet Care

Google Apps Script web app (Thai UI) for preparing pet-care business tax write-offs (CRA T2125) from the **Van BIz** Google Sheet.

## What it does
- Reads `Jobs`, `Animals Lover` (Location) and `PetCareLog` from Van BIz
- Real driving distance (Google Maps) from your home address → round trip per visit
  - Drop-in: 1 round trip per day (editable, "2 รอบ/วัน" button)
  - Walking: 1 round trip per session
  - Boarding: 2 round trips (pick-up + drop-off), each can be switched off
  - 🔑 Key return / 🤝 Meet & Greet: +1 round trip each
  - Misc. and Free/Referral rows are skipped
- Add missing addresses (written back to Animals Lover) or type km manually
- Expenses with receipt photo upload (Drive folder `VanBiz Tax Receipts`)
- Odometer start/end per year → business-use %
- T2125 summary (Chart A + lines 8521 / 8811 / 8871 / 9220 / 9281) and printable mileage logbook
- Multiple tax years

Sheet ID, home address and PIN are **not in this code** — they are entered on first launch and kept in the script's Script Properties. The app asks for a PIN (5 wrong tries = locked 10 min, session lasts 6 h).

App data is stored in new tabs: `TaxTrips`, `TaxExpenses`, `TaxOdometer`, `TaxDistanceCache`. `Jobs` is never modified.

## Files
- `apps-script/` — the Apps Script project (`Code.gs`, `Index.html`, `appsscript.json`)
- `index.html` — GitHub Pages launcher that opens the deployed Apps Script web app

## Setup
1. script.google.com → **New project** (standalone, separate from the VanBiz script)
2. Paste `apps-script/Code.gs`, add an HTML file named `Index` and paste `apps-script/Index.html`
3. Project Settings → show `appsscript.json` → paste it
4. Deploy → New deployment → Web app → Execute as **Me**, Access **Only myself**
5. Authorize (Sheets, Drive, Maps), open the `/exec` link, fill in sheet link + home address + PIN
6. Put the `/exec` link in `index.html` for the GitHub Pages launcher

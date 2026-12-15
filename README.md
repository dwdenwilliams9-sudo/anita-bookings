# Anita van der Lingen Physiotherapy – booking app

Installable calendar app: bookings, paid / not paid, VAT invoices, statements, client list and an Excel database download.

Live at `https://dwdenwilliams9-sudo.github.io/anita-bookings/`. Open it and choose *Install app* or *Add to Home screen*.

**No client records or banking details belong in this repository.** They are loaded inside the app (Data Input), encrypted on the device with the practice's access code (PBKDF2, AES-256-GCM), and can be shared between devices through a separate *private* repository, also encrypted.

- `core.js` – data model, rates and public holidays, storage and sync
- `files.js` – Excel import and export, invoice and statement files
- `app.js`, `app.css` – screens
- `vendor/` – ExcelJS 4.4.0 (MIT), jsPDF 2.5.2 (MIT), Carlito font (SIL OFL)

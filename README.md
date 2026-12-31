# Anita van der Lingen Physiotherapy – booking app

Installable calendar app: bookings, paid / not paid, VAT invoices, statements, client list and an Excel database download.

Live at `https://dwdenwilliams9-sudo.github.io/anita-bookings/`. Open it and choose *Install app* or *Add to Home screen*.

**No client records or banking details belong in this repository.** They are loaded inside the app (Data Input) and encrypted on the device with AES-256-GCM. Each person's access code unlocks the records key (PBKDF2, 400,000 rounds); no code is stored. Devices share records through a separate *private* repository, also encrypted.

- Profiles with three levels of rights, one-time setup codes and code resets (Users tab)
- A physio cannot be booked twice for the same time
- Audit trail of every booking and change, also in the Excel download

- `core.js` – data model, rates and public holidays, storage and sync
- `files.js` – Excel import and export, invoice and statement files
- `app.js`, `app.css` – screens
- `how-to.html` – shows `how-to-video.mp4` and `user-guide.pdf` with a Full screen button, linked on the opening screen; made-up clients only
- `vendor/` – ExcelJS 4.4.0 (MIT), jsPDF 2.5.2 (MIT), Carlito font (SIL OFL)

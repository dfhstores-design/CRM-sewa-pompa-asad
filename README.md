# CRM Pompa Asad

Aplikasi follow-up pelanggan sewa pompa beton (concrete pump) untuk Asad dan tim PIC (Fathan, Abi).

- **Frontend** (root repo): PWA statis `index.html` + `manifest.webmanifest` + `sw.js`, di-deploy ke Vercel.
  Desain sesederhana mungkin: tombol besar "Mulai Follow-up", antrean satu pelanggan sekali jalan,
  kirim WhatsApp dengan template bergilir, catat hasil dengan tombol besar.
- **Backend** (`backend/`): Google Apps Script Web App (`Code.gs`), database Google Sheets
  "MASTER DATA ASAD V2". Login dropdown + password (hash+salt), sesi idle 4 jam,
  peran Admin (super admin) / Asad (admin) / PIC, log aktivitas lengkap, ekspor CSV laporan+log.
- **Template WA**: 80 template, 16 kategori, semua ditutup opsi berhenti (STOP), pesan pertama tanpa harga.
  Sumber template: `backend/templates.json`, salinan hidupnya di tab TEMPLATE_WA Sheet V2.

Catatan operasional dan log kerja ada di Drive folder "CRM penyewaan pompa beton".

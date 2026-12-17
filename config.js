// Satu-satunya file yang perlu diubah setelah deploy Google Apps Script (backend/Code.gs).
window.CONFIG = {
  API_URL: 'https://script.google.com/macros/s/AKfycby2wD2Z0IlNXrDAsJHMVXKbk662h-4MJVDYP4cGXig3TSWj4-wI_i5j0uDooLbJvZJB/exec',   // Tempel URL Web App berakhiran /exec di sini
  JUDUL: 'RAPIH1900',
  SUBJUDUL: 'Rekap Aktivitas Pemeliharaan dan Inspeksi Harian',
  KOTA: 'Pangkal Pinang',
  TEMPLATE: 'template.xlsx',                              // file Excel acuan hasil unduhan
  LOGO_APP: 'logo.png',                                   // logo aplikasi (ikon tab + samping judul)
  LOGO: ['logobps.png']                                   // logo BPS (klik = masuk admin)
};

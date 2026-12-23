PPAI MAINTENANCE FRONTEND

Folder ini mengandungi:
- index.html       Dashboard Maintenance
- pembayaran.html Rekod Pembayaran
- bil.html         Senarai Bil
- penyata.html     Penyata Akaun Penduduk
- kredit.html      Resident Credit
- laporan.html     Jana Laporan PDF
- assets/          CSS dan JavaScript bersama

PASANGAN KE GITHUB
1. Upload keseluruhan folder `maintenance` ke root repository GitHub Pages.
2. Dalam dashboard PPAI sedia ada, tukar pautan kad Maintenance:
   href="maintenance.html"
   kepada:
   href="maintenance/index.html"
3. Pastikan fail logo/banner berada pada laluan yang dirujuk, atau ubah src dalam shell().
4. Token login menggunakan sessionStorage `PPAI_SESSION_TOKEN`.

PENTING - API BACKEND
Frontend ini telah disediakan dengan permintaan task berikut:
- getBillingDashboard
- previewPaymentAllocation
- recordResidentPayment
- getMonthlyBilling
- getResidentStatement
- getResidentCreditLedger
- overallArrearsReport

Nama task ini perlu dipetakan dalam doGet/API router Apps Script kepada service function sebenar.
Fail HTML ini tidak mengubah atau menjana backend. Sebelum digunakan untuk kutipan sebenar,
uji setiap endpoint dan semak bentuk response. Jangan gunakan semula saveBulkPayments /
savePartialPayment untuk ledger Billing baharu.

FUNGSI JANA
laporan.html mempunyai butang JANA PDF dan menghasilkan tab cetakan A4. Laporan keseluruhan
memerlukan task overallArrearsReport memulangkan rows; laporan satu unit menggunakan
getResidentStatement.

# tools/update_data.py — update data harian dari Cash Management Report

1. Drive: "<ENT> Cash Management Report" -> download_file_content, exportMimeType
   application/vnd.oasis.opendocument.spreadsheet (xlsx sering ditolak "File too large") -> `soffice --headless --convert-to xlsx`.
2. Dari root repo: `python3 -I tools/update_data.py <ent>.xlsx index.html`  (entitas dari tools/config.json)
   - exit 0 = ditulis (atau "TIDAK ADA PERUBAHAN").
   - exit 2 = ANOMALI, index.html tidak diubah, JANGAN push. Laporkan ke user.
     Anomali: baris omzet/saldo/cash turun >10%, tanggal aktual mundur, saldo/omzet tanggal lama berubah (revisi historis).
     Bila user mengonfirmasi revisi memang benar -> ulangi dengan `--allow-revisi`.
3. Validasi: jumlah `<script` tidak berubah, `<iframe` tidak bertambah, node --check tiap script inline,
   render tanpa error/NaN/Invalid Date.
4. Commit hanya index.html, `git -c push.negotiate=true push origin HEAD:main`.

Diganti: omzet, budget omzet, saldo, cash projection, arus kas rinci (link_cash_flow26), schedule (data_schedule1),
P&L (data_lr), neraca/LPK (data_lpk), CP, stempel "Diperbarui".
TIDAK disentuh: AR/piutang, AP/hutang, SO, Inventory (sumber upload manual).
data_schedule1 kosong/#ERROR! -> schedule lama dipertahankan (bukan gagal).
Angka dibaca sebagai nilai numerik sel (bukan teks), jadi koma desimal tidak lagi menggeser angka.

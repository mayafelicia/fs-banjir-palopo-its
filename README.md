# Feasibility Study Penanggulangan Banjir Kota Palopo

Web interaktif hasil desain bangunan pengendali banjir di DAS Latuppa, Battang dan Boting. Halaman statis (HTML, CSS, JavaScript) yang menghitung ulang rumus Excel desain langsung di peramban.

## Cara membuka
* Di komputer: klik dua kali `index.html` (Chrome atau Edge). Peta latar butuh internet; hitungan dan animasi tetap jalan tanpa internet.
* Di internet: GitHub Pages, Settings > Pages > Deploy from a branch > `main` / root.

## Isi
* `data/wb.js`: rumus Excel desain bangunan, dihitung ulang oleh `js/engine.js` dan dicek sama dengan LibreOffice.
* `data/wbr.js`: rumus Excel desain akhir (floodway, bendungan, kolam retensi, dinding mangrove muara, reduksi debit, kalkulator).
* `data/wbp.js`: rumus Excel analisis pelengkap (kalibrasi, gempa, tanah, sedimen, keruntuhan bendungan).
* `data/peta.js`: letak bangunan dari berkas KMZ rencana.
* `js/cfd.js`: model CFD 2D (fungsi arus dan vortisitas).
* `js/struktur.js`: daftar bangunan dan alamat sel Excel yang dibaca.
* `js/app.js`: peta, penampang beranimasi, CFD, FEM, kalkulator, penggeser dan tombol Kembali ke desain.
* `js/bahasa.js`: terjemahan bahasa Inggris.

## Memperbarui data setelah Excel diubah
* Excel desain: `python3 skrip/ekspor_excel.py <berkas.xlsx>` menghasilkan `data/wb.js`.
* Excel desain akhir: `python3 skrip/ekspor_revisi.py <berkas.xlsx>` menghasilkan `data/wbr.js`.
* Excel analisis pelengkap: `python3 skrip/ekspor_pelengkap.py <berkas.xlsx>` menghasilkan `data/wbp.js`.

## Pustaka
Leaflet 1.9.4 (BSD 2 klausul). Citra satelit Esri World Imagery, peta jalan OpenStreetMap.

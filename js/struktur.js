// Daftar bangunan dan alamat sel di Excel desain yang dibaca web.
// Semua angka desain dihitung ulang dari rumus Excel (lihat engine.js), bukan diketik ulang.
window.JENIS = {
  bendung: {
    pendek: 'puncak tembok pangkal',
    judul: 'Bendung irigasi',
    apa: 'Bendung adalah tembok rendah melintang sungai. Air naik sedikit di belakangnya sehingga bisa dialirkan ke saluran irigasi lewat pintu pengambilan. Saat banjir, air melimpas di atas mercu (puncak bendung) lalu jatuh ke kolam peredam di hilir agar tenaganya habis dan dasar sungai tidak tergerus.',
    tepi: 'Tembok pangkal (dinding tepi kiri dan kanan bendung)',
    tepiApa: 'Tembok pangkal menahan air banjir agar tidak melimpas ke tebing. Kalau muka air di hulu lebih tinggi dari puncaknya, air meluap ke samping.',
    gambar: 'Potongan memanjang: air mengalir dari kiri (hulu) ke kanan (hilir).',
    lapisan: [['air', 'w', 'base'], ['beton', 's', 'g'], ['tanah', 'g', null]],
    warnaBeton: 'beton'
  },
  sabo: {
    pendek: 'puncak sayap sabo',
    judul: 'Sabo dam',
    apa: 'Sabo dam menahan batu dan pasir yang terbawa banjir dari gunung. Endapan tertahan di belakang tubuh sabo sehingga tidak menimbun sungai dan permukiman di hilir. Air tetap lewat di atas pelimpah (bagian tengah yang lebih rendah), lalu jatuh ke lantai dan sub dam di hilir.',
    tepi: 'Sayap sabo (bagian kiri dan kanan pelimpah)',
    tepiApa: 'Sayap sabo lebih tinggi dari pelimpah. Kalau muka air banjir melewati puncak sayap, air dan batu meluap ke tebing dan bisa menggerus pangkal sabo.',
    gambar: 'Potongan memanjang: banjir bercampur batu datang dari kiri (hulu).',
    lapisan: [['air', 'w', 'base'], ['endapan', 'e', 's'], ['batu', 's', 'g'], ['tanah', 'g', null]]
  },
  checkdam: {
    pendek: 'puncak sayap checkdam',
    judul: 'Checkdam dan sumur resapan',
    apa: 'Checkdam adalah bendung kecil dari pasangan batu di anak sungai. Fungsinya memperlambat aliran dan menangkap sedimen. Di dekatnya dibuat sumur resapan 2 × 2 × 2 m agar air hujan meresap ke tanah sebagai cadangan air (konservasi).',
    tepi: 'Sayap checkdam',
    tepiApa: 'Kalau air banjir lebih tinggi dari puncak sayap, air meluap ke tebing.',
    gambar: 'Potongan memanjang checkdam tipe standar (dipakai untuk semua titik checkdam).',
    lapisan: [['air', 'w', 'base'], ['endapan', 'e', 's'], ['batu', 's', 'g'], ['tanah', 'g', null]]
  },
  bendungan: {
    pendek: 'puncak bendungan',
    judul: 'Bendungan beton',
    apa: 'Bendungan menampung air banjir sementara di waduk lalu melepasnya pelan pelan lewat lubang dasar, sehingga banjir di kota berkurang. Kalau air sangat tinggi, kelebihannya dibuang lewat pelimpah. Saat kemarau, air yang tertampung bisa dipakai.',
    tepi: 'Puncak bendungan',
    tepiApa: 'Puncak bendungan tidak boleh dilimpasi air. Jarak dari muka air tertinggi ke puncak disebut jagaan dan minimal 1,5 m.',
    gambar: 'Potongan melintang bendungan: waduk di kiri, sungai hilir di kanan.',
    lapisan: [['air', 'w', 'base'], ['beton', 's', 'g'], ['drain', 'd', 'g'], ['tanah', 'g', null]]
  },
  bendunganKering: {
    pendek: 'puncak bendungan',
    judul: 'Bendungan kering urugan',
    apa: 'Bendungan kering adalah tubuh timbunan tanah yang biasanya kosong. Saat banjir, air tertahan sementara di belakangnya dan keluar pelan pelan lewat lubang dasar, sehingga puncak banjir di hilir berkurang. Kalau air sangat tinggi, kelebihannya dibuang lewat pelimpah samping.',
    tepi: 'Puncak bendungan',
    tepiApa: 'Puncak timbunan tidak boleh dilimpasi air karena tanah urugan bisa tergerus dan jebol. Jarak dari muka air tertinggi ke puncak disebut jagaan.',
    gambar: 'Potongan melintang bendungan kering: genangan banjir di kiri, sungai hilir di kanan.',
    lapisan: [['air', 'w', 'base'], ['urug', 's', 'g'], ['beton', 'k', 'g'], ['lempung', 'p', 'g'], ['tanah', 'g', null]]
  },
  bendunganUrugan: {
    pendek: 'puncak bendungan',
    judul: 'Bendungan urugan batu zonal',
    apa: 'Bendungan urugan batu zonal adalah timbunan batu besar dengan inti tanah kedap air di tengahnya. Inti menahan rembesan, filter pasir kerikil di sisi hilir inti mencegah butir tanah terbawa air, dan riprap melindungi lereng hulu dari gelombang. Waduk menampung air baku untuk musim kemarau sekaligus meredam banjir. Kelebihan air dibuang lewat pelimpah ogee beton di tumpuan samping, bukan lewat tubuh timbunan.',
    tepi: 'Puncak bendungan',
    tepiApa: 'Puncak timbunan tidak boleh dilimpasi air karena batu dan inti tanah bisa tergerus lalu jebol. Jarak dari muka air tertinggi (banjir PMF) ke puncak disebut jagaan dan minimal 1,5 m.',
    gambar: 'Potongan melintang bendungan urugan: waduk di kiri, sungai hilir di kanan. Pelimpah dan terowongan lubang ada di tumpuan samping; pilih Bagian yang dilihat: Bendungan dan pelimpah untuk melihat banjir mengalir lewat pelimpah.',
    lapisan: [['air', 'w', 'r'], ['cangkang', 's', 'g'], ['riprap', 'r', 's'], ['filter', 'f', 'g'], ['inti', 'c', 'g'], ['filter', 'b', 'g'], ['selimut', 'k', 'g'], ['tanah', 'g', null]]
  },
  bendungGerak: {
    pendek: 'puncak tanggul genangan',
    judul: 'Bendung gerak',
    apa: 'Bendung gerak adalah bendung dengan pintu baja yang bisa dinaikkan dan diturunkan. Saat debit kecil, pintu ditutup sebagian agar air hulu tetap pada muka air normal. Saat banjir besar, pintu diangkat penuh supaya banjir lewat tanpa terhalang.',
    tepi: 'Puncak tanggul genangan (kiri dan kanan alur hulu)',
    tepiApa: 'Tanggul genangan menahan air di hulu pintu. Kalau muka air hulu melewati puncaknya, air meluap ke lahan sekitar.',
    gambar: 'Potongan memanjang: air mengalir dari kiri (hulu) lewat bawah pintu ke kanan (hilir).',
    lapisan: [['air', 'w', 'base'], ['beton', 's', 'g'], ['tanah', 'g', null]]
  },
  kolam: {
    pendek: 'puncak tanggul kolam',
    judul: 'Kolam retensi',
    apa: 'Kolam retensi adalah cekungan besar yang menampung sebagian air banjir sementara waktu. Puncak banjir yang mengalir ke kota jadi lebih kecil. Setelah banjir lewat, air keluar lagi ke sungai.',
    tepi: 'Puncak tanggul kolam',
    tepiApa: 'Kalau muka air kolam lebih tinggi dari puncak tanggul, air meluap ke lahan sekitar.',
    gambar: 'Potongan melintang kolam (skematik).',
    lapisan: [['air', 'w', 'g'], ['tanah', 'g', null]]
  },
  kolamBd: {
    pendek: 'puncak tanggul keliling',
    judul: 'Kolam retensi',
    apa: 'Kolam retensi Bd adalah kolam di dalam alur sungai Battang, tepat di hulu bendung Bd, di dalam garis batas kolam rencana. Dasarnya digali sampai dasar sungai di Bd, dan tanggul keliling dibuat di tepi yang tanahnya lebih rendah dari puncak tanggul. Banjir mengalir lewat kolam lalu keluar di atas mercu bendung Bd, sehingga sebagian kecil air tertahan sementara.',
    tepi: 'Puncak tanggul keliling',
    tepiApa: 'Kalau muka air kolam lebih tinggi dari puncak tanggul keliling, air meluap ke lahan sekitar.',
    gambar: 'Potongan melintang kolam Bd (skematik, ukuran dari Excel desain lembar 02 langkah 13). Sungai mengalir tegak lurus bidang gambar, lewat kolam, lalu keluar di atas mercu bendung Bd di hilir.',
    lapisan: [['air', 'w', 'g'], ['tanah', 'g', null]]
  },
  floodway: {
    judul: 'Floodway (pipa banjir ke laut)',
    apa: 'Floodway mengalihkan sebagian air banjir Latuppa langsung ke laut lewat pipa beton RCP D 2,5 m yang ditanam di bawah permukiman. Air masuk lewat pelimpah samping tanpa pintu saat muka sungai melewati mercu inlet, lalu mengalir penuh bertekanan sampai pantai. Di sana, tinggi jatuhnya dipakai PLTMH sebelum air keluar ke laut. Tidak ada pintu klep dan pompa.',
    tepi: null,
    gambar: 'Potongan memanjang floodway dari inlet di tebing Latuppa (kiri) sampai PLTMH di pantai (kanan). Skala tegak dibesarkan.',
    lapisan: [['urug', 't', 'a'], ['beton', 'a', 'w'], ['air', 'w', 's'], ['beton', 's', 'g'], ['tanah', 'g', null]]
  },
  mangrove: {
    pendek: 'muka dinding',
    judul: 'Dinding mangrove muara',
    apa: 'Dua jalur mangrove selebar 50 m mengapit saluran keluar sungai dari garis pantai sampai tepi laut sabuk mangrove. Dinding ini tidak mengurangi debit banjir. Kegunaannya mengarahkan arus sungai lurus ke laut, menjaga muara tetap terbuka (tidak tertutup gosong pasir) dan melindungi alur dari gelombang.',
    tepi: null,
    gambar: 'Tampak atas muara: arus sungai keluar di antara dua dinding mangrove lalu menyebar di laut. Ukuran dari Excel desain akhir lembar 04.',
    lapisan: []
  },
  tanggul: {
    pendek: 'puncak tanggul',
    judul: 'Normalisasi dan tanggul',
    apa: 'Normalisasi berarti alur sungai dilebarkan dan diperdalam agar muat lebih banyak air. Tanggul adalah timbunan tanah di tepi sungai setinggi jalan agar air tidak meluap ke permukiman.',
    tepi: 'Tambahan tinggi tanggul di atas jalan',
    tepiApa: 'Geser untuk menaikkan atau menurunkan tanggul. Kalau muka air banjir melewati puncak tanggul, air meluap ke permukiman.',
    gambar: 'Potongan melintang sungai setelah normalisasi, dengan tanggul di kedua sisi.',
    lapisan: [['air', 'w', 'g'], ['urug', 't', 'g'], ['tanah', 'g', null]]
  }
};

// kartu DASHBOARD: baris pemilih, baris ukuran, angka utama, status, blok gambar di 90_BANTU_GAMBAR
window.KARTU = {
  bendung:   { sel: 18,  ukuran: [20, 21, 22],          angka: [24, 29], status: 30,  blok: 4,    lembar: '02_BENDUNG' },
  sabo:      { sel: 34,  ukuran: [36, 37, 38, 39],      angka: [41, 46], status: 47,  blok: 258,  lembar: '03_SABO' },
  checkdam:  { sel: null, ukuran: [53, 54, 55, 56],     angka: [58, 62], status: 63,  blok: 514,  lembar: '04_CHECKDAM' },
  bendungan: { sel: 67,  ukuran: [69, 70, 71, 72],      angka: [74, 80], status: 81,  blok: 770,  lembar: '05_BENDUNGAN_LATUPPA' },
  bendunganKering: { sel: 93, ukuran: [], angka: [0, 0], status: 0, lembar: '06_BENDUNGAN_KERING' },
  bendungGerak: { sel: 112, ukuran: [], angka: [0, 0], status: 0, lembar: '07_BENDUNG_GERAK' },
  bendunganUrugan: { sel: 0, ukuran: [], angka: [0, 0], status: 0, lembar: '25_BENDUNGAN_50M' }, // baris kartu 10 dicari dari judulnya saat web dibuka
  kolamBd:   { sel: null, ukuran: [], angka: [0, 0], status: 0, lembar: '02_BENDUNG' }, // kolam Bd: ukuran dan deret dari 02 langkah 13 (bukan 08)
  kolam:     { sel: 120, ukuran: [122, 123, 124],       angka: [126, 130], status: 131, blok: 1534, lembar: '08_KOLAM' },
  floodway:  { sel: 136, ukuran: [138, 139, 140, 141],  angka: [143, 149], status: 150, blok: 1786, lembar: '09_FLOODWAY' },
  tanggul:   { sel: 154, ukuran: [156, 157, 158],       angka: [160, 164], status: 165, blok: 2046, lembar: '10_TANGGUL' }
};

// qKode: kode baris debit di kolom A 01_DATA (kolom N..S = Q2, Q25, Q50, Q100, Q1000, PMF); nomor baris dicari saat web dibuka. hid: kolom hidrograf 01_DATA (0 = A).
window.BANGUNAN = [
  { id: 'La', cfd: 0, das: 'Latuppa', jenis: 'bendung', nama: 'Bendung La', pilih: 'La', kol: 'C', qKode: 'La', qDesain: 'Q100', peta: 'Bendung La', hid: 1, cek: ['02_BENDUNG', 'La:'],
    tepiZ: (b) => b.A('02_BENDUNG', 'C40') - b.A('02_BENDUNG', 'C8') },
  { id: 'Lb', cfd: 1, das: 'Latuppa', jenis: 'bendung', nama: 'Bendung Lb', pilih: 'Lb', kol: 'D', qKode: 'Lb', qDesain: 'Q100', peta: 'Bendung Lb', hid: 1, cek: ['02_BENDUNG', 'Lb:'],
    tepiZ: (b) => b.A('02_BENDUNG', 'D40') - b.A('02_BENDUNG', 'D8') },
  { id: 'L2', cfd: 5, das: 'Latuppa', jenis: 'sabo', nama: 'Sabo dam L2', pilih: 'L2', kol: 'C', qKode: 'SL2', qDesain: 'Q100', peta: 'Sabo L2', hid: 1, cek: ['03_SABO', 'L2:'],
    tepiZ: (b) => b.A('03_SABO', 'C44') + b.A('03_SABO', 'C39') },
  { id: 'L3', cfd: 6, das: 'Latuppa', jenis: 'sabo', nama: 'Sabo dam L3', pilih: 'L3', kol: 'D', qKode: 'SL3', qDesain: 'Q100', peta: 'Sabo L3', hid: 1, cek: ['03_SABO', 'L3:'],
    tepiZ: (b) => b.A('03_SABO', 'D44') + b.A('03_SABO', 'D39') },
  { id: 'CD', cfd: 12, das: 'Latuppa', jenis: 'checkdam', nama: 'Checkdam dan sumur resapan (15 titik di Latuppa)', pilih: null, kol: 'C', qKode: 'CD', qDesain: 'Q100', peta: /^CD-L\d+/, hid: 1,
    cek: ['04_CHECKDAM', ''], tepiZ: (b) => b.A('04_CHECKDAM', 'C20') + b.A('04_CHECKDAM', 'C19') },
  { id: 'BDL10', seriR: 'H10', cfd: 13, das: 'Latuppa', jenis: 'bendungan', nama: 'Bendung pengendali banjir Latuppa H 10 m', judul: 'Bendung pengendali banjir beton', apa: 'Bendung pengendali banjir beton setinggi 10 m di alur utama Latuppa. Saat banjir, air tertahan sebentar di belakang bendung lalu keluar lewat pelimpah, dan lubang tanpa pintu mengalirkan air baku. Tampungannya kecil sehingga penurunan banjir di kota juga kecil.', pilih: 'H 10 m', kol: 'C', peta: /^(Bendungan|Bendung pengendali banjir) Latuppa H10/, genangan: 'Bendung pengendali banjir Latuppa H10: genangan Q25',
    cek: ['05_BENDUNGAN_LATUPPA', ['Bendungan Latuppa H 10 m:', 'Bendung pengendali banjir Latuppa H 10 m:']], seri: { Q25: [16, 17, 19], Q1000: [26, 27, 29] },
    tepiZ: (b) => b.A('05_BENDUNGAN_LATUPPA', 'C8') },
  { id: 'BDL21', seriR: 'L21', cfd: 14, das: 'Latuppa', jenis: 'bendungan', nama: 'Bendungan Latuppa H 21 m', pilih: 'H 21 m', kol: 'D', peta: 'Bendungan Latuppa L21', genangan: 'Bendungan Latuppa L21: genangan Q25',
    cek: ['05_BENDUNGAN_LATUPPA', 'Bendungan Latuppa H 21 m:'], seri: { Q25: [36, 37, 39], Q1000: [46, 47, 49] },
    tepiZ: (b) => b.A('05_BENDUNGAN_LATUPPA', 'D8') },
  { id: 'K1', das: 'Latuppa', jenis: 'kolam', nama: 'Kolam retensi 1 Latuppa (dalam sungai)', pilih: 'Kolam 1', kol: 'C', peta: 'Kolam 1 Latuppa', cek: ['08_KOLAM', 'Kolam 1:'],
    // deret waktu Excel 08 Tabel K1 (Q2, Q25, Q50, Q100, Q1000; merujuk hitungan tiap 1 menit)
    seriRK: 'K1', // Excel revisi DATA_PENELUSURAN (outlet mercu tetap, 6G); bila tidak ada, deret Excel 08
    seriJudul: { lembar: '08_KOLAM', I: 'debit masuk Kolam 1', H: 'kedalaman Kolam 1', O: 'debit keluar Kolam 1' }, tepiZ: (b) => b.A('08_KOLAM', 'C13') },
  { id: 'K2', das: 'Latuppa', jenis: 'kolam', nama: 'Kolam retensi 2 Latoppo (pinggir sungai)', pilih: 'Kolam 2 Latoppo', kol: 'D', peta: 'Kolam 2 Latoppo', cek: ['08_KOLAM', 'Kolam 2 Latoppo:'],
    tepiZ: (b) => b.A('08_KOLAM', 'D13'), maStatis: (b) => b.A('08_KOLAM', 'D11') + b.A('08_KOLAM', 'D33'),
    // deret waktu Excel 08 langkah G (tabel G2, tiap 15 menit, judul kolom + kala ulang)
    seriRK: 'K2', // Excel revisi DATA_PENELUSURAN (keluar lewat mercu tetap, 6G); bila tidak ada, deret Excel 08
    seriJudul: { lembar: '08_KOLAM', I: 'masuk pelimpah samping', H: 'muka air Kolam 2', O: 'keluar pipa', Q: 'debit sungai Titik 1' } },
  // floodway: satu pipa RCP D 2,5 m bertekanan, tanpa pintu klep dan pompa, PLTMH di outlet
  { id: 'FW', fwR: true, cfd: 20, das: 'Latuppa', jenis: 'floodway', nama: 'Floodway pipa RCP D 2,5 m dan PLTMH', pilih: 'RCP D 2,5 m', kol: 'C', peta: /^Floodway Latuppa|^Inlet floodway|^Outlet floodway/, cek: ['09_FLOODWAY', 'Floodway RCP D 2,5 m:'] },
  { id: 'TL', das: 'Latuppa', jenis: 'tanggul', nama: 'Normalisasi dan tanggul Latuppa hilir', pilih: 'Latuppa', kol: 'C', qKode: 'K1', peta: /^Tanggul setinggi jalan (Latuppa|Mawa|Ratona)/, hid: 7,
    cek: ['10_TANGGUL', 'Latuppa hilir:'] },
  // dinding mangrove saluran keluar muara (Excel desain akhir lembar 04, satu kolom per muara): tidak mereduksi debit, mengarahkan arus dan menjaga muara terbuka
  { id: 'MG', das: 'Latuppa', jenis: 'mangrove', kolMg: 'Latuppa', nama: 'Dinding mangrove muara Latuppa', peta: /^(Dinding mangrove (kiri|kanan) muara Latuppa|Saluran keluar muara Latuppa)/, cek: ['04_DINDING_MANGROVE', 'Latuppa'] },
  // ---------- DAS Battang ----------
  { id: 'Ba', cfd: 2, das: 'Battang', jenis: 'bendung', nama: 'Bendung Ba', pilih: 'Ba', kol: 'E', qKode: 'Ba', qDesain: 'Q100', peta: 'Bendung Ba', hid: 4, cek: ['02_BENDUNG', 'Ba:'],
    tepiZ: (b) => b.A('02_BENDUNG', 'E40') - b.A('02_BENDUNG', 'E8') },
  { id: 'Bb', cfd: 3, das: 'Battang', jenis: 'bendung', nama: 'Bendung Bb', pilih: 'Bb', kol: 'F', qKode: 'Bb', qDesain: 'Q100', peta: 'Bendung Bb', hid: 4, cek: ['02_BENDUNG', 'Bb:'],
    tepiZ: (b) => b.A('02_BENDUNG', 'F40') - b.A('02_BENDUNG', 'F8') },
  { id: 'Bc', cfd: 4, das: 'Battang', jenis: 'bendung', nama: 'Bendung Bc', pilih: 'Bc', kol: 'G', qKode: 'Bc', qDesain: 'Q100', peta: 'Bendung Bc', hid: 4, cek: ['02_BENDUNG', 'Bc:'],
    tepiZ: (b) => b.A('02_BENDUNG', 'G40') - b.A('02_BENDUNG', 'G8') },
  { id: 'Bd', das: 'Battang', jenis: 'bendung', nama: 'Bendung dan kolam retensi Bd', pilih: 'Bd', kol: 'H', qKode: 'Bd', qDesain: 'Q100', peta: /^(Bendung Bd Battang|Kolam Bd:)/, bagian: 'KBd', hid: 4, cek: ['02_BENDUNG', 'Bd:'],
    tepiZ: (b) => b.A('02_BENDUNG', 'H40') - b.A('02_BENDUNG', 'H8') },
  ...['B1', 'B2', 'B3', 'B4', 'B5'].map((n, i) => ({ id: n, cfd: 7 + i, das: 'Battang', jenis: 'sabo', nama: 'Sabo dam ' + n, pilih: n, kol: 'EFGHI'[i], qKode: 'SB' + (i + 1), qDesain: 'Q100', peta: 'Sabo ' + n, hid: 4, cek: ['03_SABO', n + ':'],
    tepiZ: (b) => b.A('03_SABO', 'EFGHI'[i] + '44') + b.A('03_SABO', 'EFGHI'[i] + '39') })),
  { id: 'CDB', cfd: 12, das: 'Battang', jenis: 'checkdam', nama: 'Checkdam dan sumur resapan (37 titik di Battang)', pilih: null, kol: 'C', qKode: 'CD', qDesain: 'Q100', peta: /^CD-B\d+/, hid: 4,
    cek: ['04_CHECKDAM', ''], tepiZ: (b) => b.A('04_CHECKDAM', 'C20') + b.A('04_CHECKDAM', 'C19') },
  { id: 'BK10', cfd: 15, das: 'Battang', jenis: 'bendungan', tipe: 'bendunganKering', nama: 'Bendungan kering Battang H 10 m', pilih: 'H 10 m', kol: 'C', peta: 'Bendungan kering Battang H10', genangan: 'Bendungan kering Battang H10: genangan Q25',
    cek: ['06_BENDUNGAN_KERING', 'Bendungan kering H 10 m:'], seri: { Q25: [16, 17, 19], Q1000: [26, 27, 29] },
    tepiZ: (b) => b.A('06_BENDUNGAN_KERING', 'C8') },
  { id: 'BK11', cfd: 16, das: 'Battang', jenis: 'bendungan', tipe: 'bendunganKering', nama: 'Bendungan kering Battang H 11 m', pilih: 'H 11 m', kol: 'D', peta: 'Bendungan kering Battang BK11', genangan: 'Bendungan kering Battang BK11: genangan Q25',
    cek: ['06_BENDUNGAN_KERING', 'Bendungan kering H 11 m:'], seri: { Q25: [36, 37, 39], Q1000: [46, 47, 49] },
    tepiZ: (b) => b.A('06_BENDUNGAN_KERING', 'D8') },
  // bendungan urugan batu zonal (lembar 25; tinggi H 54 m dan 52 m dari Excel revisi 03): P1 kolom C, Battang kolom D; deret penelusuran Modified Puls tiap 5 menit (I, h, O)
  { id: 'P1', seriR: 'P1', das: 'Battang', jenis: 'bendungan', tipe: 'bendunganUrugan', nama: 'Bendungan P1 cabang barat Battang H 54 m', pilih: 'P1', kol: 'C', kepala25: 'Bendungan P1 cabang barat', kode25: 'P1',
    peta: /^Bendungan P1( cabang barat Battang|: )/, cek: ['25_BENDUNGAN_50M', ['Bendungan P1 H 50:', 'Mercu pelimpah P1 ', 'Bishop P1:']], seriKol: { Q25: ['AM', 'AN', 'AP'], Q100: ['AW', 'AX', 'AZ'], Q1000: ['BG', 'BH', 'BJ'], PMF: ['BQ', 'BR', 'BT'] },
    tepiZ: (b) => b.A('25_BENDUNGAN_50M', 'C11') },
  { id: 'BA50', seriR: 'B021', das: 'Battang', jenis: 'bendungan', tipe: 'bendunganUrugan', nama: 'Bendungan Battang H 52 m', pilih: '182.021', kol: 'D', kepala25: 'Bendungan Battang 182.021', kode25: '182.021',
    peta: /^Bendungan (Battang|urugan Battang) ?(\(H 52|H 52|:)/, cek: ['25_BENDUNGAN_50M', ['Bendungan 182.021 H 50:', 'Mercu pelimpah 182.021 ', 'Bishop 182.021:']], seriKol: { Q25: ['CA', 'CB', 'CD'], Q100: ['CK', 'CL', 'CN'], Q1000: ['CU', 'CV', 'CX'], PMF: ['DE', 'DF', 'DH'] },
    tepiZ: (b) => b.A('25_BENDUNGAN_50M', 'D11') },
  { id: 'BGU', cfd: 17, das: 'Battang', jenis: 'bendung', tipe: 'bendungGerak', nama: 'Bendung gerak Battang hulu', pilih: 'BG hulu', kol: 'C', qKode: 'BG', qDesain: 'Q100', peta: 'Bendung gerak Battang (hulu)', genangan: 'Genangan bendung gerak BG-B1 hulu', hid: 9,
    cek: ['07_BENDUNG_GERAK', 'BG hulu:'], tepiZ: (b) => b.A('07_BENDUNG_GERAK', 'C15') - b.A('07_BENDUNG_GERAK', 'C7') },
  { id: 'BGD', cfd: 18, das: 'Battang', jenis: 'bendung', tipe: 'bendungGerak', nama: 'Bendung gerak Battang hilir', pilih: 'BG hilir', kol: 'D', qKode: 'BG', qDesain: 'Q100', peta: 'Bendung gerak Battang (hilir)', genangan: 'Genangan bendung gerak BG-B2 hilir', hid: 9,
    cek: ['07_BENDUNG_GERAK', 'BG hilir:'], tepiZ: (b) => b.A('07_BENDUNG_GERAK', 'D15') - b.A('07_BENDUNG_GERAK', 'D7') },
  { id: 'KB', das: 'Battang', jenis: 'kolam', nama: 'Kolam retensi Battang (dalam sungai)', pilih: 'Kolam Battang', kol: 'E', peta: 'Kolam Battang (dalam sungai', cek: ['08_KOLAM', 'Kolam Battang:'],
    seriJudul: { lembar: '08_KOLAM', I: 'debit masuk Kolam Battang', H: 'kedalaman Kolam Battang', O: 'debit keluar Kolam Battang' }, tepiZ: (b) => b.A('08_KOLAM', 'E13') },
  // kolam retensi Bd di hulu bendung Bd (Excel desain 02 langkah 13, kolom H): ukuran, penelusuran Modified Puls tiap 5 menit (kolom Z ke kanan), tanggul keliling
  { id: 'KBd', das: 'Battang', jenis: 'kolam', tipe: 'kolamBd', kolamBd: true, nama: 'Bendung dan kolam retensi Bd', sembunyi: true, induk: 'Bd', pilih: null, kol: 'H', peta: /^Kolam Bd:/, cek: ['02_BENDUNG', 'Bd: kolam'] },
  { id: 'TB', das: 'Battang', jenis: 'tanggul', nama: 'Normalisasi dan tanggul Battang hilir', pilih: 'Battang', kol: 'D', qKode: 'KB', peta: /^Tanggul setinggi jalan Battang/, hid: 9,
    cek: ['10_TANGGUL', 'Battang hilir:'] },
  { id: 'MGB', das: 'Battang', jenis: 'mangrove', kolMg: 'Battang', nama: 'Dinding mangrove muara Battang', peta: /^(Dinding mangrove (kiri|kanan) muara Battang|Saluran keluar muara Battang)/, cek: ['04_DINDING_MANGROVE', 'Battang'] },
  // ---------- DAS Boting ----------
  { id: 'CDT', cfd: 12, das: 'Boting', jenis: 'checkdam', nama: 'Checkdam dan sumur resapan (5 titik di Boting)', pilih: null, kol: 'C', qKode: 'CD', qDesain: 'Q100', peta: /^CD-T\d+/, hid: 9,
    cek: ['04_CHECKDAM', ''], tepiZ: (b) => b.A('04_CHECKDAM', 'C20') + b.A('04_CHECKDAM', 'C19') },
  { id: 'TT', das: 'Boting', jenis: 'tanggul', nama: 'Normalisasi dan tanggul Boting hilir', pilih: 'Boting', kol: 'E', qKode: 'BT', peta: /^Tanggul setinggi jalan Botung/, hid: 9,
    cek: ['10_TANGGUL', 'Boting hilir:'] },
  { id: 'MGT', das: 'Boting', jenis: 'mangrove', kolMg: 'Boting', nama: 'Dinding mangrove muara Boting', peta: /^(Dinding mangrove (kiri|kanan) muara Boting|Saluran keluar muara Boting)/, cek: ['04_DINDING_MANGROVE', 'Boting'] }
];
// bendungan kering Battang 182.101 (H 10 dan H 11 m) dan bendung gerak hulu tidak dipakai lagi (Excel revisi, paket Battang: 182.021, P1, Bd, checkdam, bendung gerak hilir)
window.BANGUNAN_BATAL = window.BANGUNAN.filter((b) => ['BK10', 'BK11', 'BGU'].includes(b.id));
window.BANGUNAN = window.BANGUNAN.filter((b) => !window.BANGUNAN_BATAL.includes(b));

window.KALA = [
  { k: 'Q2', kol: 13, teks: 'Banjir 2 tahunan', ket: 'banjir yang rata rata terjadi sekali dalam 2 tahun' },
  { k: 'Q25', kol: 14, teks: 'Banjir 25 tahunan', ket: 'rata rata sekali dalam 25 tahun' },
  { k: 'Q50', kol: 15, teks: 'Banjir 50 tahunan', ket: 'rata rata sekali dalam 50 tahun' },
  { k: 'Q100', kol: 16, teks: 'Banjir 100 tahunan', ket: 'rata rata sekali dalam 100 tahun' },
  { k: 'Q1000', kol: 17, teks: 'Banjir 1000 tahunan', ket: 'banjir sangat besar untuk cek keamanan' }
];

// ---------- Lembar 17_ANALISIS_TAMBAHAN: blok langkah dan kolom yang dipakai tiap bangunan ----------
// judul = baris LANGKAH, kepala = baris judul kolom, baris = [awal, akhir], bacaan = baris saran/bacaan
window.LANGKAH17 = {
  1: { judul: 6, kepala: 7, baris: [8, 46], bacaan: [47] },
  2: { judul: 49, kepala: 50, baris: [51, 66], bacaan: [67] },
  3: { judul: 69, kepala: 70, baris: [71, 76], bacaan: [77], semua: ['C', 'D', 'E', 'F', 'G'], satuan: 'H' },
  4: { judul: 79, kepala: 80, baris: [81, 101], bacaan: [102] },
  5: { judul: 104, kepala: 105, baris: [106, 124], bacaan: [125] },
  6: { judul: 127, kepala: 128, baris: [129, 144], bacaan: [145] },
  7: { judul: 147, kepala: 148, baris: [149, 160], bacaan: [161] },
  8: { judul: 163, kepala: 164, baris: [165, 176], bacaan: [178], tabel: true }
};
// bangunan -> daftar [langkah, kolom]
window.TAMBAHAN = {
  La: [[5, 'C']], Lb: [[5, 'D']], L2: [[5, 'H']], L3: [[5, 'I']],
  CD: [[7, 'C']],
  BDL10: [[1, 'C'], [2, 'C']], BDL21: [[1, 'D'], [2, 'D'], [6, 'C']],
  K1: [[3, null], [4, 'C']], K2: [[4, 'C']],
  // lembar 17 langkah 8 masih menulis pintu klep dan pompa floodway lama: tidak ditampilkan sampai Excel diperbarui
  FW: [[8, /floodway/i]],
  TL: [[4, 'C']],
  Ba: [[5, 'E']], Bb: [[5, 'F']], Bc: [[5, 'G']], B1: [[5, 'J']], B2: [[5, 'K']], B3: [[5, 'L']], B4: [[5, 'M']], B5: [[5, 'N']],
  CDB: [[7, 'D']], CDT: [[7, 'E']], BK11: [[6, 'D']],
  BGU: [[5, 'O'], [8, /bendung gerak/i]], BGD: [[5, 'P'], [8, /bendung gerak/i]],
  KB: [[4, 'D']], TB: [[4, 'D']], TT: [[4, 'E']]
};

// cek tambahan dari lembar lain di 14_RINGKASAN_CEK (lembar, awalan uraian): SF kering (15), FEM air + batu (23), drainase (19), neraca air (12), Bishop (13), detail kolam (18)
(function () {
  const sf = (p) => ['15_SF_KERING', p + ':'], fem = (p) => ['23_FEM_AIR_BATU', p + ':'];
  const C = {
    La: [sf('Bendung La'), ['12_NERACA_AIR', 'Keandalan neraca air Bendung La:']], Lb: [sf('Bendung Lb'), ['12_NERACA_AIR', 'Keandalan neraca air Bendung Lb:']],
    Ba: [sf('Bendung Ba'), ['12_NERACA_AIR', 'Keandalan neraca air Bendung Ba:']], Bb: [sf('Bendung Bb'), fem('Bendung Bb'), ['12_NERACA_AIR', 'Keandalan neraca air Bendung Bb:']],
    Bc: [sf('Bendung Bc'), ['12_NERACA_AIR', 'Keandalan neraca air Bendung Bc:']], Bd: [sf('Bendung Bd')],
    L2: [sf('Sabo L2'), fem('Sabo L2')], L3: [sf('Sabo L3')], B1: [sf('Sabo B1')], B2: [sf('Sabo B2')], B3: [sf('Sabo B3')], B4: [sf('Sabo B4')], B5: [sf('Sabo B5')],
    CD: [sf('Checkdam tipe'), fem('Checkdam tipe')], CDB: [sf('Checkdam tipe'), fem('Checkdam tipe')], CDT: [sf('Checkdam tipe'), fem('Checkdam tipe')],
    BDL10: [sf('Latuppa H 10 m'), ['19_DRAINASE_TIRAI', ['Bendungan Latuppa H 10 m:', 'Bendung pengendali banjir Latuppa H 10 m:']]],
    BDL21: [sf('Latuppa H 21 m'), fem('Latuppa H 21 m'), ['19_DRAINASE_TIRAI', 'Bendungan Latuppa H 21 m:'], ['12_NERACA_AIR', 'Keandalan neraca air Bendungan L21:']],
    BK10: [['19_DRAINASE_TIRAI', 'Bendungan kering Battang H 10 m:']],
    BK11: [['19_DRAINASE_TIRAI', 'Bendungan kering Battang H 11 m:'], sf('BK11 lereng hulu'), sf('BK11 lereng hilir'), ['13_BISHOP', ['Bishop BK11 hilir tunak:', 'Bishop BK11 hilir gempa OBE:', 'Bishop BK11 hulu surut cepat:']]],
    BGU: [sf('Bendung gerak BG hulu'), ['12_NERACA_AIR', 'Keandalan neraca air BG hulu:']], BGD: [sf('Bendung gerak BG hilir')],
    K1: [['18_DETAIL_KOLAM', ['Kolam 1 Latuppa bangunan kolam:', 'Kolam 1 Latuppa:']], sf('Kolam 1 bendung keluar'), fem('Kolam 1 bendung keluar'), sf('Lereng Kolam 1'), ['13_BISHOP', 'Bishop Lereng Kolam 1 surut:']],
    K2: [['18_DETAIL_KOLAM', ['Kolam 2 Latoppo bangunan kolam:', 'Kolam 2 Latoppo:']], sf('Kolam 2 Latoppo pelimpah')],
    KB: [['18_DETAIL_KOLAM', ['Kolam Battang bangunan kolam:', 'Kolam Battang:']], sf('Kolam Battang bendung')],
    TL: [sf('Tebing Latuppa N+T'), ['13_BISHOP', 'Bishop Tebing Latuppa N+T surut:']],
    MG: [['24_MANGROVE', 'Mangrove Battang sampai Latuppa:']], MGB: [['24_MANGROVE', 'Mangrove Battang sampai Latuppa:']]
  };
  for (const b of window.BANGUNAN) b.cekLain = C[b.id] || [];
})();
